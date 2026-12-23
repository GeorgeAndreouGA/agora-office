"""
PDF to Word (Papyros) in real Chromium, against the running image. A PDF dropped on the hub, or picked with "PDF to Word",
opens in Papyros as a new Word document; each one is saved and the .docx read back with the
standard library, so what is checked is what Word will open, not just what the editor shows.

  python3 tests/make_pdf_fixtures.py
  python3 tests/pdf_import_e2e.py http://127.0.0.1:8088/

Set CHROME to a Chrome or Chromium binary to use it instead of Playwright's own browser.

Checks:
  report      headings at three levels, bold and italic words, numbered and bulleted lists that
              are real Word lists, the picture in its place, a paragraph joined over a page break,
              label/value rows kept as tabs, running header and page numbers left out, the PDF's
              title kept; no text boxes or positioned frames. The notice says what happened.
  columns     (the "PDF to Word" button) the left column is read before the right one, each
              paragraph whole
  round trip  rich.docx -> Download as PDF -> PDF to Word keeps the headings, lists, Greek, the
              table text and the picture
  refused     scanned, password-protected, damaged and non-PDF files get a clear message and
              nothing opens
  and no console errors or CSP violations along the way.
"""
import base64, os, re, sys, time, zipfile
import xml.etree.ElementTree as ET
from playwright.sync_api import sync_playwright

BASE = sys.argv[1] if len(sys.argv) > 1 else 'http://127.0.0.1:8088/'
HERE = os.path.dirname(os.path.abspath(__file__))
FIX = os.path.join(HERE, 'fixtures')
OUT = os.path.join(HERE, 'out')
os.makedirs(OUT, exist_ok=True)
DROP_JS = open(os.path.join(HERE, 'office_e2e.py')).read().split('DROP = """')[1].split('"""')[0]
W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
failures = []


def check(cond, msg):
    print(('PASS ' if cond else 'FAIL ') + msg)
    if not cond:
        failures.append(msg)


def on(el, tag, attr='val'):
    """A w:b / w:i style toggle: present and not switched off."""
    x = el.find(W + tag) if el is not None else None
    return x is not None and x.get(W + attr) not in ('0', 'false', 'off')


def read_docx(path):
    z = zipfile.ZipFile(path)
    z.testzip()
    xml = z.read('word/document.xml').decode()
    formats = {}
    if 'word/numbering.xml' in z.namelist():
        numbering = ET.fromstring(z.read('word/numbering.xml'))
        abstract = {
            a.get(W + 'abstractNumId'): {l.get(W + 'ilvl'): l.find(W + 'numFmt').get(W + 'val') for l in a.findall(W + 'lvl')}
            for a in numbering.findall(W + 'abstractNum')
        }
        for n in numbering.findall(W + 'num'):
            formats[n.get(W + 'numId')] = abstract.get(n.find(W + 'abstractNumId').get(W + 'val'), {})
    # The editor gives styles numbers for ids when it saves; Word knows built-in styles by name.
    names = {
        st.get(W + 'styleId'): st.find(W + 'name').get(W + 'val').replace(' ', '')
        for st in ET.fromstring(z.read('word/styles.xml')).iter(W + 'style')
        if st.find(W + 'name') is not None
    }
    paras = []
    for p in ET.fromstring(xml).iter(W + 'p'):
        ppr = p.find(W + 'pPr')
        style = ppr.find(W + 'pStyle') if ppr is not None else None
        numpr = ppr.find(W + 'numPr') if ppr is not None else None
        lst = None
        if numpr is not None and numpr.find(W + 'numId') is not None:
            num_id = numpr.find(W + 'numId').get(W + 'val')
            ilvl = numpr.find(W + 'ilvl').get(W + 'val') if numpr.find(W + 'ilvl') is not None else '0'
            lst = (num_id, formats.get(num_id, {}).get(ilvl))
        runs = []
        for r in p.iter(W + 'r'):
            t = ''.join('\t' if c.tag == W + 'tab' else (c.text or '') for c in r if c.tag in (W + 't', W + 'tab'))
            rpr = r.find(W + 'rPr')
            runs.append((t, on(rpr, 'b'), on(rpr, 'i')))
        paras.append({
            'style': names.get(style.get(W + 'val'), style.get(W + 'val')) if style is not None else '',
            'list': lst,
            'text': ''.join(r[0] for r in runs),
            'runs': runs,
            'picture': p.find('.//' + W + 'drawing') is not None,
        })
    return z, xml, paras


def new_page(browser):
    # Without the File System Access API, Save is a download the test can read back.
    ctx = browser.new_context(accept_downloads=True, viewport={'width': 1440, 'height': 900})
    ctx.add_init_script("delete window.showOpenFilePicker; delete window.showSaveFilePicker;")
    ctx.add_init_script("document.addEventListener('securitypolicyviolation', e => console.error('CSP-VIOLATION ' + e.violatedDirective + ' ' + e.blockedURI));")
    page = ctx.new_page()
    page.errors = []
    page.on('console', lambda m: (m.type == 'error') and page.errors.append(m.text))
    page.on('pageerror', lambda e: page.errors.append(str(e)))
    return ctx, page


def drop_bytes(page, name, data):
    page.goto(BASE, wait_until='networkidle')
    page.evaluate(DROP_JS, [name, base64.b64encode(data).decode()])


def drop(page, path):
    drop_bytes(page, os.path.basename(path), open(path, 'rb').read())


def editor_ready(page):
    page.wait_for_selector('.office-host iframe', timeout=60000)
    page.wait_for_selector('.loading--overlay, .editor-failure', state='detached', timeout=90000)
    page.wait_for_timeout(1500)


def opened(page):
    """Wait for the converted document; return the notice shown above it."""
    page.locator('.editor-notice').wait_for(timeout=60000)
    editor_ready(page)
    return page.locator('.editor-notice').inner_text()


def save(page, out_name):
    with page.expect_download(timeout=20000) as dl:
        page.get_by_role('button', name='Save', exact=True).click()
    path = os.path.join(OUT, out_name)
    dl.value.save_as(path)
    return dl.value.suggested_filename, path


def refused(page, name, data, words):
    page.locator('.toast').evaluate_all('ts => ts.forEach(t => t.remove())')
    drop_bytes(page, name, data)
    toast = page.locator('.toast', has_text=words)
    try:
        toast.wait_for(timeout=30000)
        text = toast.first.inner_text()
    except Exception:
        text = ' | '.join(page.locator('.toast').all_inner_texts()) or '(no message)'
    check(words in text, f'{name}: refused with a clear message ({text.strip()[:110]})')
    check(page.locator('.office-host').count() == 0, f'{name}: nothing opens')


def report(browser):
    ctx, page = new_page(browser)
    started = time.time()
    drop(page, os.path.join(FIX, 'pdf_report.pdf'))
    notice = opened(page)
    print(f'     converted in {time.time() - started:.1f}s')
    check('Converted from pdf_report.pdf' in notice and 'exact page layout is not kept' in notice, 'the notice says the PDF was converted')
    check('Running headers, footers and page numbers were left out' in notice, 'the notice says headers and page numbers were left out')
    name, path = save(page, 'pdf_report.docx')
    check(name == 'pdf_report.docx', f'Save writes a new Word file named after the PDF ({name})')
    z, xml, paras = read_docx(path)
    texts = [p['text'] for p in paras]

    heads = [(p['style'], p['text']) for p in paras if p['style'].lower().startswith('heading')]
    check(heads == [('Heading1', 'Annual Harbour Survey'), ('Heading2', 'Findings'), ('Heading2', 'Methods'), ('Heading3', 'Sampling')],
          f'headings at three levels {heads}')

    styles = ET.fromstring(z.read('word/styles.xml'))
    h1 = next((st for st in styles.iter(W + 'style')
               if st.find(W + 'name') is not None and st.find(W + 'name').get(W + 'val').lower() == 'heading 1'), None)
    check(h1 is not None and on(h1.find(W + 'rPr'), 'b'), 'headings set in a bold face stay bold')

    intro = next((p for p in paras if 'charted nine wrecks' in p['text']), None)
    check(intro is not None and any(t.strip() == 'nine' and b for t, b, _ in intro['runs']), 'a bold word stays bold')
    check(intro is not None and any(t.strip() == 'plain words' and i for t, _, i in intro['runs']), 'italic words stay italic')
    check(intro is not None and not any(b for t, b, _ in intro['runs'] if 'wrecks' in t), 'plain text stays plain')

    numbered = [p for p in paras if p['list'] and p['list'][1] == 'decimal']
    check([p['text'] for p in numbered] == [
        'Nine wrecks were charted in the outer harbour.',
        'The channel has silted up near the pier head, where the depth at low water is now a full metre less than the chart shows.',
        'Two moorings need new chains.',
    ], f'a numbered Word list, the wrapped item whole and the typed numbers gone {[p["text"][:30] for p in numbered]}')
    check(len({p['list'][0] for p in numbered}) == 1, 'the numbered items are one list')
    bullets = [p for p in paras if p['list'] and p['list'][1] == 'bullet']
    check([p['text'] for p in bullets] == ['Survey boats: Kestrel and Tern', 'Divers: four, working in two teams', 'Weather days lost: three'],
          f'a bulleted Word list {[p["text"] for p in bullets]}')

    pic = next((i for i, p in enumerate(paras) if p['picture']), None)
    after = next((i for i, t in enumerate(texts) if t.startswith('The picture above shows')), None)
    check(pic is not None and after is not None and pic < after and paras.index(bullets[-1]) < pic if bullets else False,
          'the picture sits between the list and its caption')
    check(any(n.startswith('word/media/') for n in z.namelist()), 'the picture is stored in the file')

    long_para = [t for t in texts if t.startswith('The survey boats left the inner basin')]
    check(len(long_para) == 1 and long_para[0].endswith('the dredging plan that closes the report.'),
          'a paragraph that ran over a page break is one paragraph')
    check(not any('Northwind' in t or re.search(r'Page \d of 3', t) for t in texts), 'running header and page numbers left out')
    check('Pier head\t6.5 m' in texts and 'Ferry ramp\t4.2 m' in texts, 'label/value rows keep a tab between the columns')
    body = [p['text'] for p in paras if p['text'].strip() and not p['list'] and not p['style'].lower().startswith('heading')]
    broken = [t for t in body if not re.search(r'[.:]$', t) and '\t' not in t]
    check(not broken, f'no paragraph is broken off mid-sentence {broken[:3]}')
    check('txbxContent' not in xml and 'framePr' not in xml and 'wp:anchor' not in xml and '<wp:anchor' not in xml,
          'ordinary flowing text: no text boxes, frames or floating shapes')
    core = z.read('docProps/core.xml').decode() if 'docProps/core.xml' in z.namelist() else ''
    check('Annual Harbour Survey' in core, "the PDF's title is the document title")

    # The saved file opens again like any Word file.
    drop(page, path)
    editor_ready(page)
    check(page.locator('.editor-notice').count() == 0, 'the saved file reopens as a normal Word file')
    errs = [e for e in page.errors if 'unload is not allowed' not in e]
    check(not errs, f'no console errors or CSP violations {errs[:3]}')
    ctx.close()


def columns(browser):
    ctx, page = new_page(browser)
    page.goto(BASE, wait_until='networkidle')
    with page.expect_file_chooser() as fc:
        page.get_by_role('button', name='PDF to Word').click()
    fc.value.set_files(os.path.join(FIX, 'pdf_columns.pdf'))
    notice = opened(page)
    check('Converted from pdf_columns.pdf' in notice, 'the "PDF to Word" button converts the chosen PDF')
    _, path = save(page, 'pdf_columns.docx')
    _, _, paras = read_docx(path)
    texts = [p['text'] for p in paras if p['text'].strip()]
    check(texts == [
        'Notes from the Lighthouse',
        'The left column begins here. The keeper writes down the weather at dawn and at dusk, and the ships that pass the point '
        'during the day, in a book that has been kept since the light was built.',
        'The second note on the left says that the lamp was cleaned on Tuesday, and that the new lens arrived from the mainland on '
        'the morning ferry.',
        'The right column begins here. Gulls nested on the gallery again this spring, so the painting of the rail has been put off '
        'until the chicks have flown.',
        'The last note on the right asks for a new rope for the bell, because the old one frayed through in the storm at the end '
        'of the winter.',
    ], f'two columns read left then right, each paragraph whole {[t[:28] for t in texts]}')
    errs = [e for e in page.errors if 'unload is not allowed' not in e]
    check(not errs, f'no console errors {errs[:3]}')
    ctx.close()


def round_trip(browser):
    ctx, page = new_page(browser)
    drop(page, os.path.join(FIX, 'rich.docx'))
    editor_ready(page)
    with page.expect_download(timeout=120000) as dl:
        page.evaluate("""() => {
          const frame = document.querySelector('.office-host iframe').contentWindow;
          frame.Asc.editor.asc_DownloadAs(new frame.Asc.asc_CDownloadOptions(frame.Asc.c_oAscFileType.PDF));
        }""")
    pdf = os.path.join(OUT, 'rich-roundtrip.pdf')
    dl.value.save_as(pdf)
    drop(page, pdf)
    opened(page)
    _, path = save(page, 'rich-roundtrip.docx')
    _, xml, paras = read_docx(path)
    texts = [p['text'] for p in paras]
    whole = '\n'.join(texts)
    first = next((p for p in paras if p['text'].strip()), None)
    check(first is not None and first['style'] == 'Heading1' and first['text'] == 'Rich document', 'the title is a heading')
    mixed = next((p for p in paras if p['text'].startswith('Mixed formatting')), None)
    check(mixed is not None and any(t.strip() == 'bold' and b for t, b, _ in mixed['runs']), 'bold survives the round trip')
    check(mixed is not None and any(t.strip() == 'italic' and i for t, _, i in mixed['runs']), 'italic survives the round trip')
    check('Ἀθῆναι' in whole and 'ἀγορά' in whole, 'polytonic Greek survives')
    just = [t for t in texts if t.startswith('Justified text.')]
    check(len(just) == 1 and just[0].count('The agora was the centre') == 4, 'the justified paragraph is one paragraph')
    bl = [p['text'] for p in paras if p['list'] and p['list'][1] == 'bullet']
    nm = [p['text'] for p in paras if p['list'] and p['list'][1] == 'decimal']
    check(bl == ['First bullet', 'Second bullet'], f'bullets are a Word list {bl}')
    check(nm == ['First step', 'Second step'], f'numbered steps are a Word list {nm}')
    check(all(c in whole for c in ('R1C1', 'R2C3', 'R3C3')), 'table text is kept')
    check(any(p['picture'] for p in paras), 'the picture is kept')
    check('Second page text.' in texts, 'the second page is kept')
    check('txbxContent' not in xml, 'no text boxes')
    errs = [e for e in page.errors if 'unload is not allowed' not in e]
    check(not errs, f'no console errors {errs[:3]}')
    ctx.close()


def refusals(browser):
    ctx, page = new_page(browser)
    refused(page, 'pdf_scan.pdf', open(os.path.join(FIX, 'pdf_scan.pdf'), 'rb').read(), 'scanned pages')
    refused(page, 'pdf_locked.pdf', open(os.path.join(FIX, 'pdf_locked.pdf'), 'rb').read(), 'password-protected')
    refused(page, 'damaged.pdf', b'%PDF-1.7\n' + b'this is not really a PDF\n' * 40, 'damaged')
    refused(page, 'notes.pdf', b'Just some notes, not a PDF at all.\n', 'not a valid PDF')
    errs = [e for e in page.errors if 'CSP' in e]
    check(not errs, f'no CSP violations {errs[:3]}')
    ctx.close()


with sync_playwright() as p:
    browser = p.chromium.launch(args=['--no-sandbox'], executable_path=os.environ.get('CHROME') or None)
    for section in (report, columns, round_trip, refusals):
        print(f'--- {section.__name__}')
        try:
            section(browser)
        except Exception as e:  # one broken section should not hide the others
            check(False, f'{section.__name__}: {type(e).__name__}: {str(e).splitlines()[0][:200]}')
    browser.close()

print()
print('ALL PASSED' if not failures else f'{len(failures)} FAILED:\n  - ' + '\n  - '.join(failures))
sys.exit(1 if failures else 0)
