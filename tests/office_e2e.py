"""
End-to-end checks in real Chromium (Playwright), run against the built image so that nginx and its
Content-Security-Policy are part of the test.

  docker compose up -d --build
  python3 tests/office_e2e.py http://127.0.0.1:8088/

Checks: the hub loads; hostile files are refused; Word, Excel and PowerPoint files open and save
back with their content; new documents can be typed in and saved on a desktop and on a phone;
saving and autosave write back to the same file, also while a download is being made; every format
in the download menus arrives, on a desktop and on a phone; charts can be inserted; each editor
exports PDF; nothing is requested from another site, nothing is blocked by the
security policy and no document content is left in browser storage. When LibreOffice is
installed, every saved file is also opened by it as an independent validity check.
"""
import base64
import io
import os
import re
import shutil
import subprocess
import sys
import tempfile
import time
import zipfile

from playwright.sync_api import sync_playwright

BASE = sys.argv[1] if len(sys.argv) > 1 else 'http://127.0.0.1:8088/'
HERE = os.path.dirname(os.path.abspath(__file__))
FIXTURES = os.path.join(HERE, 'fixtures')
OUT = os.path.join(HERE, 'out')
os.makedirs(OUT, exist_ok=True)

NEW = {'docx': 'New document', 'xlsx': 'New workbook', 'pptx': 'New presentation'}
DESKTOP = {'viewport': {'width': 1400, 'height': 900}}
TEXT_PARTS = r'(word/document|xl/sharedStrings|xl/worksheets/sheet1|ppt/slides/slide1)\.xml'

# Files the app must refuse, with a piece of the message it must show.
HOSTILE = {
    'macro.docx': 'macros',
    'xxe.docx': 'unsafe XML',
    'late_doctype.docx': 'unsafe XML',
    'remote_template.docx': 'links to external content',
    'mismatch.docx': 'contains a Excel workbook',
    'fake.xlsx': 'not a valid',
    'bomb.xlsx': 'zip bomb',
    'protected.xlsx': 'password-protected',
    'evil.xlsm': 'Macro-enabled Excel',
    'vba.pptx': 'macros',
    'xxe.pptx': 'unsafe XML',
    'ole_link.pptx': 'links to external content',
    'macro.pptm': 'Macro-enabled PowerPoint',
    'mismatch_pptx.docx': 'contains a PowerPoint presentation',
    'legacy.ppt': 'Old PowerPoint',
}

# Files that must open and save again, with text and package parts that have to survive.
ROUNDTRIP = {
    'sample.docx': ('Agora of Athens', []),
    'rich.docx': ('Rich document', [r'word/media/']),
    'features_word.docx': ('The Agora was the heart of Athens', []),
    'unknown_fonts.docx': ('Segoe Script', []),
    'sample.xlsx': ('Olive oil', []),
    'chart.xlsx': ('Figs', [r'xl/charts/chart\d*\.xml', r'xl/drawings/']),
    'sparkline.xlsx': ('Olive oil', []),
    'features_links_notes.xlsx': ('Example site', [r'xl/comments']),
    'sample.pptx': ('Agora of Athens', [r'ppt/charts/', r'ppt/media/', r'ppt/notesSlides/']),
    'features_charts.pptx': ('Sales', [r'ppt/charts/']),
    'features_tables.pptx': ('Head A', []),
    'features_animations.pptx': ('Animated', []),
}

DROP = """([name, data]) => {
  const bytes = Uint8Array.from(atob(data), (c) => c.charCodeAt(0));
  const transfer = new DataTransfer();
  transfer.items.add(new File([bytes], name));
  window.dispatchEvent(new DragEvent('dragenter', { dataTransfer: transfer, bubbles: true }));
  window.dispatchEvent(new DragEvent('drop', { dataTransfer: transfer, bubbles: true, cancelable: true }));
}"""

# A stand-in for the File System Access API (Chrome and Edge), which needs a real dialog otherwise.
# Saving writes back to the opened file, and that is what autosave does every five minutes.
FAKE_FILES = """([name, data]) => {
  window.__writes = [];
  const bytes = Uint8Array.from(atob(data), (c) => c.charCodeAt(0));
  const handle = {
    kind: 'file',
    name,
    getFile: async () => new File([bytes], name),
    queryPermission: async () => 'granted',
    requestPermission: async () => 'granted',
    createWritable: async () => {
      const chunks = [];
      return {
        write: async (blob) => chunks.push(new Uint8Array(await blob.arrayBuffer())),
        close: async () => {
          let text = '';
          for (const chunk of chunks) for (const byte of chunk) text += String.fromCharCode(byte);
          window.__writes.push(btoa(text));
        },
        abort: async () => {},
      };
    },
  };
  window.showOpenFilePicker = async () => [handle];
  window.showSaveFilePicker = async () => handle;
}"""
# Holds back the app's autosave timers so the test can fire them. (Playwright's fake clock cannot be
# used: it reaches into the editor frames too, and the editors do not run on it.)
HOLD_AUTOSAVE = """
if (window === window.top) {
  const set = window.setTimeout.bind(window);
  const clear = window.clearTimeout.bind(window);
  const held = new Map();
  let next = 1e9;
  window.setTimeout = (fn, ms, ...args) => {
    if (ms !== 300000 && ms !== 15000) return set(fn, ms, ...args);
    held.set(++next, { fn, ms });
    return next;
  };
  window.clearTimeout = (id) => {
    if (!held.delete(id)) clear(id);
  };
  window.__fire = (ms) => {
    for (const [id, timer] of [...held]) {
      if (timer.ms === ms) {
        held.delete(id);
        timer.fn();
        return true;
      }
    }
    return false;
  };
}
"""
CELL_IS_OPEN = "() => !!document.querySelector('.office-host iframe').contentWindow.Asc.editor.asc_getCellEditMode()"
FIRE_AUTOSAVE = 'window.__fire(300000)'
FIRE_RETRY = 'window.__fire(15000)'

# "Download as PDF" through the editor itself; answers with the first bytes of the file.
EXPORT_PDF = """() => new Promise((done) => {
  const frame = document.querySelector('.office-host iframe').contentWindow;
  const converter = frame.AscCommon.x2t;
  const download = converter.downloadFile;
  const timer = setTimeout(() => done('timeout'), 60000);
  converter.downloadFile = (data, name) => {
    clearTimeout(timer);
    converter.downloadFile = download;
    done(name + ' ' + String.fromCharCode(...new Uint8Array(data).slice(0, 5)));
  };
  frame.Asc.editor.asc_DownloadAs(new frame.Asc.asc_CDownloadOptions(frame.Asc.c_oAscFileType.PDF));
})"""

# Pictures must be in an exported PDF as pictures (printing makes the same PDF).
DOWNLOAD_PDF = """() => {
  const frame = document.querySelector('.office-host iframe').contentWindow;
  frame.Asc.editor.asc_DownloadAs(new frame.Asc.asc_CDownloadOptions(frame.Asc.c_oAscFileType.PDF));
}"""
PDF_PICTURES = ('rich.docx', 'sample.pptx')

# File > Download as: the format codes each editor offers. Some ask a question first.
OFFERED = {
    'docx': ('65', '513', '521', '67', '68', '69'),
    'xlsx': ('257', '513', '521', '259', '260'),
    'pptx': ('129', '513', '521', '131'),
}
CONFIRM = re.compile(r'^\s*(OK|Ok|Download|Save & Download)\s*$')

# "Download as" and, before the converter is done, the five-minute autosave comes due.
DOWNLOAD_AND_AUTOSAVE = """(type) => {
  const frame = document.querySelector('.office-host iframe').contentWindow;
  frame.__downloads = [];
  const click = frame.HTMLAnchorElement.prototype.click;
  frame.HTMLAnchorElement.prototype.click = function () {
    if (this.download) frame.__downloads.push(this.download);
    return click.call(this);
  };
  const options = new frame.Asc.asc_CDownloadOptions(frame.Asc.c_oAscFileType[type]);
  if (type === 'CSV') options.asc_setAdvancedOptions(new frame.Asc.asc_CTextOptions(46, 4));
  frame.Asc.editor.asc_DownloadAs(options);
  window.__fire(300000);
}"""
DOWNLOADS = "() => document.querySelector('.office-host iframe').contentWindow.__downloads"
CSV_WITH = """([delimiter, char]) => {
  const frame = document.querySelector('.office-host iframe').contentWindow;
  const options = new frame.Asc.asc_CDownloadOptions(frame.Asc.c_oAscFileType.CSV);
  options.asc_setAdvancedOptions(new frame.Asc.asc_CTextOptions(46, delimiter, char));
  frame.Asc.editor.asc_DownloadAs(options);
}"""

STORAGE = """async () => ({
  local: Object.entries(localStorage).map(([k, v]) => k + '=' + v).join('\\n'),
  session: JSON.stringify(sessionStorage),
  databases: (await indexedDB.databases()).map((d) => d.name),
  caches: await caches.keys(),
  workers: (await navigator.serviceWorker.getRegistrations()).length,
  cookies: document.cookie,
})"""

failures = []


def check(condition, message):
    print(('PASS ' if condition else 'FAIL ') + message, flush=True)
    if not condition:
        failures.append(message)


def parts_of(path):
    with zipfile.ZipFile(path) as package:
        names = package.namelist()
        text = ''.join(
            re.sub(r'<[^>]+>', '', package.read(n).decode()) for n in names if re.match(TEXT_PARTS, n)
        )
    return text, names


def libreoffice_opens(path):
    if not shutil.which('soffice'):
        return True
    with tempfile.TemporaryDirectory() as work:
        profile = 'file://' + os.path.join(work, 'profile')
        subprocess.run(
            ['soffice', f'-env:UserInstallation={profile}', '--headless', '--convert-to', 'pdf', '--outdir', work, path],
            capture_output=True, timeout=180, check=False,
        )
        return any(n.endswith('.pdf') for n in os.listdir(work))


class Session:
    """One browser context that records everything that should not happen."""

    def __init__(self, browser, options, writes_files=False):
        self.context = browser.new_context(accept_downloads=True, **options)
        # Without the File System Access API the app downloads copies (Firefox and Safari).
        if not writes_files:
            self.context.add_init_script('delete window.showOpenFilePicker; delete window.showSaveFilePicker;')
        self.context.add_init_script(
            "document.addEventListener('securitypolicyviolation', (e) => "
            "console.error('CSP-VIOLATION ' + e.violatedDirective + ' ' + e.blockedURI));"
        )
        if writes_files:
            self.context.add_init_script(HOLD_AUTOSAVE)
        self.page = self.context.new_page()
        self.errors, self.outside, self.refused = [], [], []
        self.page.on('console', lambda m: m.type == 'error' and self.errors.append(m.text[:300]))
        self.page.on('pageerror', lambda e: self.errors.append('pageerror ' + str(e)[:300]))
        self.page.on('request', self._request)
        self.page.on('response', lambda r: r.status >= 400 and self.refused.append(f'{r.status} {r.url}'))
        self.page.goto(BASE, wait_until='networkidle')

    def _request(self, request):
        if not request.url.startswith((BASE, 'data:', 'blob:')):
            self.outside.append(request.url)

    def wait_for_editor(self):
        self.page.wait_for_selector('.office-host iframe', timeout=30000)
        self.page.wait_for_selector('.loading--overlay, .editor-failure', state='detached', timeout=90000)
        time.sleep(1.5)

    def open_file(self, name):
        with open(os.path.join(FIXTURES, name), 'rb') as handle:
            data = base64.b64encode(handle.read()).decode()
        self.page.evaluate(DROP, [name, data])

    def save(self, filename):
        with self.page.expect_download(timeout=60000) as download:
            self.page.get_by_role('button', name='Save', exact=True).click()
        path = os.path.join(OUT, filename)
        download.value.save_as(path)
        time.sleep(1)
        return path

    def status(self):
        return self.page.locator('.hdr__pill-text').text_content()

    def close(self, label):
        stored = self.page.evaluate(STORAGE)
        check(
            not stored['databases'] and not stored['caches'] and not stored['workers'] and not stored['cookies']
            and 'ZetaTest' not in stored['local'] + stored['session'],
            f'{label}: no document content, database, cache, service worker or cookie is stored',
        )
        # The editors register an "unload" handler, which the permissions policy turns down.
        errors = [e for e in self.errors if 'unload is not allowed' not in e]
        check(not errors, f'{label}: no console errors or blocked content {errors[:4]}')
        check(not self.outside, f'{label}: nothing is requested from another site {self.outside[:4]}')
        check(not self.refused, f'{label}: no request is refused {self.refused[:4]}')
        self.context.close()


def written(session, count):
    """The text of the file after the app has written to it `count` times."""
    for _ in range(150):
        if session.page.evaluate('window.__writes.length') >= count:
            break
        session.page.wait_for_timeout(200)
    writes = session.page.evaluate('window.__writes')
    if len(writes) != count:
        return f'{len(writes)} writes'
    return parts_of(io.BytesIO(base64.b64decode(writes[-1])))[0]


def autosave(browser, kind):
    label = f'autosave {kind}'
    session = Session(browser, DESKTOP, writes_files=True)
    page = session.page
    try:
        name = 'sample.' + kind
        with open(os.path.join(FIXTURES, name), 'rb') as handle:
            data = base64.b64encode(handle.read()).decode()
        page.evaluate(FAKE_FILES, [name, data])
        page.get_by_role('button', name=f'Open .{kind}').click()
        session.wait_for_editor()
        check(page.evaluate(FIRE_AUTOSAVE), f'{label}: the five-minute timer is running')
        page.wait_for_timeout(500)
        check(page.evaluate('window.__writes.length') == 0, f'{label}: nothing is written when nothing changed')
        if kind == 'pptx':
            page.mouse.click(695, 445)  # the title of the first slide
            time.sleep(0.5)
            page.keyboard.press('End')
            page.keyboard.type('ZetaTest', delay=40)
            time.sleep(2)
        else:
            type_text(session, kind, False, 'ZetaTest')
        page.evaluate(FIRE_AUTOSAVE)
        check('ZetaTest' in written(session, 1), f'{label}: the change is written back to the file')
        check(session.status() == 'All changes saved', f'{label}: the unsaved mark clears')
        if kind == 'pptx':
            page.keyboard.type(' Gamma', delay=40)  # still in the title
            time.sleep(2)
        else:
            type_text(session, kind, False, ' Gamma')
        page.get_by_role('button', name='Save', exact=True).click()
        check('Gamma' in written(session, 2), f'{label}: Save writes to the same file')
        if kind == 'xlsx':
            page.keyboard.type('Delta')
            page.keyboard.press('Enter')
            page.keyboard.type('half typed', delay=40)
            page.evaluate(FIRE_AUTOSAVE)
            page.wait_for_timeout(1500)
            check(page.evaluate(CELL_IS_OPEN) and page.evaluate('window.__writes.length') == 2,
                  f'{label}: a cell being typed in is not cut off')
            page.keyboard.press('Enter')
            page.wait_for_timeout(500)
            check(page.evaluate(FIRE_RETRY), f'{label}: it tries again shortly')
            text = written(session, 3)
            check('Delta' in text and 'half typed' in text, f'{label}: it is saved shortly after')
    except Exception as error:
        check(False, f'{label}: {str(error).splitlines()[0]}')
    session.close(label)


def insert_chart(session):
    """Insert > Chart, first type. Documents and slides open a small sheet for the chart's data."""
    editor = session.page.frame_locator('.office-host iframe').first
    editor.locator('a[data-tab="ins"]').click()
    time.sleep(1)
    editor.locator('#tlbtn-insertchart button, #tlbtn-insertchart, #slot-btn-insertchart button').first.click()
    time.sleep(1.5)
    editor.locator(
        '.menu-chartsstyle .item, #id-toolbar-menu-insertchart .item, '
        '.dropdown-menu.menu-charts-groups .item, [id^="chart"] .item'
    ).first.click()
    time.sleep(5)


def type_text(session, kind, phone, word, at_end=False):
    page = session.page
    if not phone:
        if kind == 'docx':
            page.mouse.click(700, 420)
        elif kind == 'pptx':
            box = page.locator('.office-host').bounding_box()
            page.mouse.click(box['x'] + box['width'] * 0.55, box['y'] + box['height'] * 0.42)
            time.sleep(0.5)
        if at_end and kind != 'xlsx':
            page.keyboard.press('End')
        page.keyboard.type(word, delay=40)
        if kind == 'xlsx':
            page.keyboard.press('Enter')
    elif kind == 'docx':
        page.touchscreen.tap(126, 170)
        time.sleep(1.2)
        if at_end:
            page.keyboard.press('End')
        page.keyboard.type(word, delay=40)
    elif kind == 'xlsx':
        page.touchscreen.tap(186, 260)
        time.sleep(1.2)
        page.touchscreen.tap(220, 120)  # the formula bar
        time.sleep(1.5)
        page.keyboard.type(word, delay=60)
        page.keyboard.press('Enter')
    else:
        page.touchscreen.tap(216, 420)
        time.sleep(1.2)
        page.touchscreen.tap(216, 420)
        time.sleep(1.2)
        if at_end:
            page.keyboard.press('End')
        page.keyboard.type(word, delay=60)
    time.sleep(2)


def is_a(path, ext):
    """Whether the downloaded file really is of the type its name says."""
    with open(path, 'rb') as handle:
        head = handle.read(8)
    if ext == 'pdf':
        return head.startswith(b'%PDF-')
    if ext == 'rtf':
        return head.startswith(b'{\\rtf')
    if ext in ('txt', 'csv'):
        return len(head) > 3 and not head.startswith((b'PK', b'%PDF'))
    with zipfile.ZipFile(path) as package:
        if ext in ('odt', 'ods', 'odp'):
            return b'opendocument' in package.read('mimetype')
        return '[Content_Types].xml' in package.namelist()


def keep(download):
    name = download.value.suggested_filename
    path = os.path.join(OUT, 'download-' + name)
    download.value.save_as(path)
    return name, is_a(path, name.rsplit('.', 1)[-1])


def download_menu(browser, kind):
    """Every format in File > Download as arrives, and the editor is free again afterwards."""
    label = f'download {kind}'
    session = Session(browser, DESKTOP)
    page = session.page
    try:
        session.open_file('sample.' + kind)
        session.wait_for_editor()
        editor = page.frame_locator('.office-host iframe').first
        for code in OFFERED[kind]:
            editor.locator('a[data-tab="file"]').click()
            time.sleep(1)
            editor.locator('#fm-btn-download a, #fm-btn-download').first.click()
            time.sleep(1)
            with page.expect_download(timeout=60000) as download:
                editor.locator(f'.format-item [format="{code}"]').click()
                for _ in range(3):
                    time.sleep(1.5)
                    answer = editor.locator('.asc-window:visible button').filter(has_text=CONFIRM)
                    if answer.count():
                        answer.first.click()
            name, good = keep(download)
            check(good, f'{label}: {name} (format {code})')
            time.sleep(1.5)
            busy = editor.locator('text=/Downloading/').filter(visible=True).count()
            check(not busy, f'{label}: the editor is free after format {code}')
    except Exception as error:
        check(False, f'{label}: {str(error).splitlines()[0]}')
    session.close(label)


def phone_download(browser, kind, choice):
    """The phone interface's own menu (More > Download, More > Print) hands over a file."""
    label = f'phone {kind} {choice}'
    session = Session(browser, dict(PHONE))
    page = session.page
    try:
        session.open_file('sample.' + kind)
        session.wait_for_editor()
        editor = page.frame_locator('.office-host iframe').first
        editor.locator('#btn-settings').click()
        time.sleep(2)
        menu = 'Print' if choice == 'Print' else 'Download'
        with page.expect_download(timeout=60000) as download:
            editor.locator('li:visible').filter(has_text=re.compile(rf'^\s*{menu}\s*$')).last.click()
            time.sleep(2)
            if choice != 'Print':
                editor.locator('li:visible').filter(has_text=re.compile(rf'^\s*{choice}\s*$')).first.click()
            for _ in range(3):
                time.sleep(2)
                answer = editor.locator('.dialog-button:visible, a.list-button:visible').filter(has_text=CONFIRM)
                if answer.count():
                    answer.first.click()
        name, good = keep(download)
        check(good, f'{label}: {name}')
    except Exception as error:
        check(False, f'{label}: {str(error).splitlines()[0]}')
    session.close(label)


def csv_separator(browser):
    """The separator chosen in the CSV dialog is the one in the file (Greek Excel wants ";")."""
    session = Session(browser, DESKTOP)
    try:
        session.open_file('sample.xlsx')
        session.wait_for_editor()
        for delimiter, char, expected in ((2, None, b';'), (1, None, b'\t'), (None, '|', b'|')):
            with session.page.expect_download(timeout=60000) as download:
                session.page.evaluate(CSV_WITH, [delimiter, char])
            path = os.path.join(OUT, 'separator.csv')
            download.value.save_as(path)
            with open(path, 'rb') as handle:
                first = handle.readline()
            check(expected.join([b'Goods', b'Amphorae', b'Price']) in first, f'CSV with {expected!r} between cells')
            time.sleep(1)
    except Exception as error:
        check(False, f'CSV separator: {str(error).splitlines()[0]}')
    session.close('CSV separator')


def save_during_download(browser, kind, code):
    """A save that comes due while a download is being converted must still write the document."""
    label = f'autosave during a {code} download of a {kind}'
    session = Session(browser, DESKTOP, writes_files=True)
    page = session.page
    try:
        name = 'sample.' + kind
        with open(os.path.join(FIXTURES, name), 'rb') as handle:
            data = base64.b64encode(handle.read()).decode()
        page.evaluate(FAKE_FILES, [name, data])
        page.get_by_role('button', name=f'Open .{kind}').click()
        session.wait_for_editor()
        if kind == 'pptx':
            page.mouse.click(695, 445)
            time.sleep(0.5)
            page.keyboard.press('End')
            page.keyboard.type('ZetaTest', delay=40)
            time.sleep(2)
        else:
            type_text(session, kind, False, 'ZetaTest')
        page.evaluate(DOWNLOAD_AND_AUTOSAVE, code)
        check('ZetaTest' in written(session, 1), f'{label}: the file still holds the document')
        time.sleep(3)
        check(any(n.lower().endswith('.' + code.lower()) for n in page.evaluate(DOWNLOADS)),
              f'{label}: the download arrives too')
    except Exception as error:
        check(False, f'{label}: {str(error).splitlines()[0]}')
    session.close(label)


with sync_playwright() as playwright:
    browser = playwright.chromium.launch()
    PHONE = playwright.devices['Pixel 7']

    print('--- hub and file checks')
    session = Session(browser, DESKTOP)
    page = session.page
    check(page.get_by_role('heading', name='Enter the Greek Office').is_visible(), 'the hub renders')
    check(page.evaluate('crossOriginIsolated') is True, 'the page is cross-origin isolated')
    check(page.get_by_role('link', name='Source code').is_visible(), 'the hub links to the source code (AGPL)')
    check(page.request.get(BASE + 'LICENSE').status == 200, 'the licence is served')
    page.screenshot(path=os.path.join(OUT, 'hub.png'), full_page=True)
    for name, expected in HOSTILE.items():
        session.open_file(name)
        try:
            page.locator('.toast--error', has_text=expected).first.wait_for(timeout=10000)
            check(True, f'refuses {name}')
        except Exception:
            check(False, f'refuses {name} ({page.locator(".toast").all_inner_texts()})')
    check(page.locator('.office-host').count() == 0, 'no editor opened for a refused file')
    session.close('hub')

    print('--- open and save existing files')
    for name, (text, parts) in ROUNDTRIP.items():
        session = Session(browser, DESKTOP)
        try:
            session.open_file(name)
            session.wait_for_editor()
            check(session.status() == 'No changes', f'{name}: opening does not mark it unsaved')
            saved = session.save('roundtrip-' + name)
            body, names = parts_of(saved)
            check(text in body, f'{name}: the text survives')
            for part in parts:
                check(any(re.match(part, n) for n in names), f'{name}: {part} survives')
            check(libreoffice_opens(saved), f'{name}: LibreOffice opens the saved file')
        except Exception as error:
            check(False, f'{name}: {str(error).splitlines()[0]}')
        session.close(name)

    print('--- pictures in exported PDFs')
    for name in PDF_PICTURES:
        session = Session(browser, DESKTOP)
        try:
            session.open_file(name)
            session.wait_for_editor()
            with session.page.expect_download(timeout=90000) as download:
                session.page.evaluate(DOWNLOAD_PDF)
            path = os.path.join(OUT, name + '.pdf')
            download.value.save_as(path)
            with open(path, 'rb') as handle:
                pdf = handle.read()
            check(re.search(rb'/Subtype\s*/Image', pdf) is not None, f'{name}: the picture is in the PDF')
        except Exception as error:
            check(False, f'{name}: {str(error).splitlines()[0]}')
        session.close(name + ' as PDF')

    print('--- saving back to the file')
    for kind in NEW:
        autosave(browser, kind)

    print('--- saving while a download is converting')
    for kind, code in (('docx', 'PDF'), ('xlsx', 'CSV'), ('pptx', 'PDF')):
        save_during_download(browser, kind, code)

    print('--- downloads from the editor menus')
    csv_separator(browser)
    for kind in NEW:
        download_menu(browser, kind)
    for kind, choice in (('docx', 'PDF'), ('docx', 'TXT'), ('xlsx', 'CSV'), ('pptx', 'PDF'), ('docx', 'Print')):
        phone_download(browser, kind, choice)

    for device in ('desktop', 'phone'):
        for kind in NEW:
            label = f'{device} {kind}'
            print('---', label)
            options = dict(playwright.devices['Pixel 7']) if device == 'phone' else DESKTOP
            session = Session(browser, options)
            try:
                session.page.get_by_role('button', name=NEW[kind]).click()
                session.wait_for_editor()
                session.page.screenshot(path=os.path.join(OUT, f'{device}-{kind}-open.png'))
                type_text(session, kind, device == 'phone', 'ZetaTest Ζήτω')
                check(session.status() == 'Unsaved changes', f'{label}: typing marks it unsaved')
                first = session.save(f'{device}-{kind}-1.{kind}')
                body, _ = parts_of(first)
                check('ZetaTest' in body and 'Ζήτω' in body, f'{label}: the typed text is in the saved file')
                check(session.status() == 'All changes saved', f'{label}: saving clears the unsaved mark')
                session.page.screenshot(path=os.path.join(OUT, f'{device}-{kind}-typed.png'))
                type_text(session, kind, device == 'phone', ' Beta', at_end=True)
                second = session.save(f'{device}-{kind}-2.{kind}')
                check('Beta' in parts_of(second)[0], f'{label}: a second save works')
                check(libreoffice_opens(second), f'{label}: LibreOffice opens the saved file')
                if device == 'desktop':
                    insert_chart(session)
                    session.page.screenshot(path=os.path.join(OUT, f'{device}-{kind}-chart.png'))
                    charted = session.save(f'{device}-{kind}-chart.{kind}')
                    check(any(re.search(r'charts/chart\d*\.xml$', n) for n in parts_of(charted)[1]),
                          f'{label}: an inserted chart is in the saved file')
                    check(libreoffice_opens(charted), f'{label}: LibreOffice opens the file with the chart')
                    result = session.page.evaluate(EXPORT_PDF)
                    check(result.endswith('%PDF-'), f'{label}: exports PDF ({result})')
                session.page.screenshot(path=os.path.join(OUT, f'{device}-{kind}-end.png'))
            except Exception as error:
                session.page.screenshot(path=os.path.join(OUT, f'{device}-{kind}-failed.png'))
                check(False, f'{label}: {str(error).splitlines()[0]}')
            session.close(label)

    browser.close()

print(f'\n{len(failures)} failure(s)')
for failure in failures:
    print('  ' + failure)
sys.exit(1 if failures else 0)
