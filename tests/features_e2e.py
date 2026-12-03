"""
Office feature parity checks in real Chrome (Playwright), one section per feature area.
Run with the app served at BASE (same as tests/e2e.py), after tests/make_feature_fixtures.py:

  python3 tests/make_feature_fixtures.py
  python3 tests/features_e2e.py http://127.0.0.1:8090/something/ [section ...]

Sections: excel-data (sort, filter, find & replace). With no section names, all run.
Each saved file is re-read with openpyxl / python-docx / python-pptx, so what is checked is what
Office will open, not just what the editor shows.
"""
import base64, os, sys, zipfile, re
from playwright.sync_api import sync_playwright

BASE = sys.argv[1] if len(sys.argv) > 1 else 'http://127.0.0.1:8090/something/'
ONLY = set(sys.argv[2:])
HERE = os.path.dirname(os.path.abspath(__file__))
FIX = os.path.join(HERE, 'fixtures')
OUT = os.path.join(HERE, 'out')
os.makedirs(OUT, exist_ok=True)

failures = []


def check(cond, msg):
    print(('PASS ' if cond else 'FAIL ') + msg)
    if not cond:
        failures.append(msg)


def wanted(name):
    return not ONLY or name in ONLY


DROP_JS = """
async ([name, b64]) => {
  const bin = Uint8Array.from(atob(b64), c => c.charCodeAt(0));
  const file = new File([bin], name);
  const dt = new DataTransfer();
  dt.items.add(file);
  window.dispatchEvent(new DragEvent('dragenter', { dataTransfer: dt, bubbles: true }));
  window.dispatchEvent(new DragEvent('drop', { dataTransfer: dt, bubbles: true, cancelable: true }));
}
"""


def new_page(browser):
    # The download fallback (no File System Access) makes every Save a download we can read back.
    ctx = browser.new_context(accept_downloads=True, viewport={'width': 1440, 'height': 900})
    ctx.add_init_script("delete window.showOpenFilePicker; delete window.showSaveFilePicker;")
    page = ctx.new_page()
    page.errors = []
    page.on('console', lambda m: (m.type == 'error') and page.errors.append(m.text))
    page.on('pageerror', lambda e: page.errors.append(str(e)))
    return ctx, page


def open_fixture(page, name):
    page.goto(BASE, wait_until='networkidle')
    data = base64.b64encode(open(os.path.join(FIX, name), 'rb').read()).decode()
    page.evaluate(DROP_JS, [name, data])


def save(page, out_name):
    with page.expect_download(timeout=20000) as dl:
        page.get_by_role('button', name='Save', exact=True).click()
    path = os.path.join(OUT, out_name)
    dl.value.save_as(path)
    zipfile.ZipFile(path).testzip()
    return path


def sheet_xml(path, index):
    """Raw XML of the n-th worksheet part (1-based) of a saved workbook."""
    with zipfile.ZipFile(path) as z:
        return z.read(f'xl/worksheets/sheet{index}.xml').decode()


# ---------- Abakion helpers ----------
COL_W, ROW_H, HEAD_W, HEAD_H = 64, 20, 46, 20


class Grid:
    """Clicks on Univer's main canvas by cell address (default column width and row height)."""

    def __init__(self, page):
        self.page = page
        page.locator('.abakion__grid canvas').first.wait_for(timeout=20000)
        page.wait_for_timeout(2500)
        boxes = [c.bounding_box() for c in page.locator('.abakion__grid canvas').all()]
        self.box = max((b for b in boxes if b), key=lambda b: b['width'] * b['height'])

    def xy(self, col, row, visible_row=None):
        """Centre of a cell; visible_row counts rows on screen when some rows above are hidden."""
        r = visible_row if visible_row is not None else row
        return self.box['x'] + HEAD_W + COL_W * col + COL_W / 2, self.box['y'] + HEAD_H + ROW_H * r + ROW_H / 2

    def click(self, col, row, **kw):
        x, y = self.xy(col, row, **kw)
        self.page.mouse.click(x, y)
        self.page.wait_for_timeout(300)

    def select(self, c1, r1, c2, r2):
        self.click(c1, r1)
        self.page.keyboard.down('Shift')
        x, y = self.xy(c2, r2)
        self.page.mouse.click(x, y)
        self.page.keyboard.up('Shift')
        self.page.wait_for_timeout(300)

    def type_at(self, col, row, text):
        self.click(col, row)
        self.page.keyboard.type(text)
        self.page.keyboard.press('Enter')
        self.page.wait_for_timeout(200)


def ribbon(page, tab):
    page.get_by_text(tab, exact=True).first.click()
    page.wait_for_timeout(300)


def command(page, cmd):
    page.locator(f'[data-u-command="{cmd}"]').first.click()
    page.wait_for_timeout(500)


def sheet_tab(page, name):
    # The sheet bar is the bottom strip; pick the match lowest on the screen.
    els = [(e.bounding_box() or {'y': -1}, e) for e in page.get_by_text(name, exact=True).all()]
    max(els, key=lambda t: t[0]['y'])[1].click()
    page.wait_for_timeout(800)


def excel_data(browser):
    from openpyxl import load_workbook

    # 1. Filters in a file open with their criteria and come back out unchanged.
    ctx, page = new_page(browser)
    open_fixture(page, 'features_filter.xlsx')
    page.locator('.hdr__app', has_text='Abakion').wait_for(timeout=20000)
    grid = Grid(page)
    check(page.locator('.hdr__pill--dirty').count() == 0, 'opening a filtered workbook does not mark it unsaved')
    page.screenshot(path=os.path.join(OUT, 'abakion-filter.png'))
    # Make one real edit outside the filter so the save is a genuine round-trip.
    grid.type_at(5, 0, 'note')
    path = save(page, 'filter-roundtrip.xlsx')
    wb = load_workbook(path)
    ws = wb['Cities']
    af = ws.auto_filter
    check(af.ref == 'A1:C7', f'filter range kept ({af.ref})')
    cols = {fc.colId: fc for fc in af.filterColumn}
    check(sorted(cols) == [0, 1], f'filter columns kept ({sorted(cols)})')
    if 0 in cols:
        vals = sorted(cols[0].filters.filter) if cols[0].filters else []
        check(vals == ['Athens', 'Delphi', 'Sparta'], f'value filter kept ({vals})')
    if 1 in cols:
        cf = cols[1].customFilters.customFilter if cols[1].customFilters else []
        check(len(cf) == 1 and cf[0].operator == 'greaterThan' and str(cf[0].val) == '2', f'custom filter kept ({[(c.operator, c.val) for c in cf]})')
    hidden = {r for r, d in ws.row_dimensions.items() if d.hidden}
    check({4, 5, 6} <= hidden and not ({2, 3, 7} & hidden), f'rows the filter hides are hidden in the file ({sorted(hidden)})')
    check(10 in hidden, 'a row hidden by hand outside the filter stays hidden')
    check(ws['F1'].value == 'note', 'the edit was saved')
    odd = wb['Odd']
    check(odd.auto_filter.ref == 'A1:B2' and not odd.auto_filter.filterColumn,
          f'a criteria column outside its filter is dropped, the filter kept ({odd.auto_filter.ref}, {len(odd.auto_filter.filterColumn)})')
    check('Sort' in wb.sheetnames and wb['Sort'].auto_filter.ref is None, 'a sheet without a filter gets none')

    # 2. Sort a range (Data > Sort > Ascending), then save.
    sheet_tab(page, 'Sort')
    grid.select(0, 1, 1, 4)
    ribbon(page, 'Data')
    command(page, 'sheet.menu.sheets-sort')
    page.get_by_text('Ascending', exact=True).first.click()
    page.wait_for_timeout(800)
    path = save(page, 'sorted.xlsx')
    s = load_workbook(path)['Sort']
    names = [s.cell(r, 1).value for r in range(2, 6)]
    scores = [s.cell(r, 2).value for r in range(2, 6)]
    check(names == ['Alpha', 'Beta', 'Kappa', 'Omega'], f'ascending sort by the first column ({names})')
    check(scores == [10, 40, 30, 20], f'sort moves whole rows ({scores})')
    check(s['A1'].value == 'Name', 'the header row above the selection stays put')

    # Descending on the second column via Custom Sort is UI-heavy; use Descending on column B alone
    # with the row expansion ("Expand Descending") so names follow their scores.
    grid.select(1, 1, 1, 4)
    ribbon(page, 'Data')
    command(page, 'sheet.menu.sheets-sort')
    page.get_by_text('Expand Descending', exact=True).first.click()
    page.wait_for_timeout(800)
    path = save(page, 'sorted-desc.xlsx')
    s = load_workbook(path)['Sort']
    pairs = [(s.cell(r, 1).value, s.cell(r, 2).value) for r in range(2, 6)]
    check(pairs == [('Beta', 40), ('Kappa', 30), ('Omega', 20), ('Alpha', 10)], f'expand-descending sorts rows by the score ({pairs})')

    # 3. Find & Replace (Ctrl+F, then the advanced panel) replaces across the sheet.
    sheet_tab(page, 'Cities')
    grid.click(0, 1)
    page.keyboard.press('Control+f')
    page.wait_for_timeout(800)
    check(page.get_by_text('Advanced Searching & Replace').count() == 1, 'Ctrl+F opens Find')
    page.get_by_text('Advanced Searching & Replace').click()
    page.wait_for_timeout(500)
    page.get_by_placeholder('Find').last.fill('Sparta')
    page.get_by_placeholder('Input Replace String').fill('Pylos')
    # Replace All is enabled once a search has found something.
    page.get_by_role('button', name='Find', exact=True).click()
    page.wait_for_timeout(600)
    page.get_by_role('button', name='Replace All').click()
    page.wait_for_timeout(1200)
    # Replace All asks for confirmation in some versions.
    confirm = page.get_by_role('button', name=re.compile('^(Confirm|OK)$'))
    if confirm.count():
        confirm.first.click()
        page.wait_for_timeout(500)
    page.keyboard.press('Escape')
    path = save(page, 'replaced.xlsx')
    ws = load_workbook(path)['Cities']
    check(ws['A3'].value == 'Pylos', f'Replace All changed the cell ({ws["A3"].value!r})')
    check(ws['A2'].value == 'Athens', 'other cells untouched by Replace All')
    # The filter listed "Sparta"; the city is now "Pylos" and the criteria are left as the user set them.
    check(load_workbook(path)['Cities'].auto_filter.ref == 'A1:C7', 'filter still there after Replace All')

    # 4. Turning the filter off removes it from the file and shows every row again.
    grid.click(0, 0)
    ribbon(page, 'Data')
    command(page, 'sheet.command.smart-toggle-filter')
    path = save(page, 'unfiltered.xlsx')
    ws = load_workbook(path)['Cities']
    hidden = {r for r, d in ws.row_dimensions.items() if d.hidden}
    check(ws.auto_filter.ref is None, f'filter removed ({ws.auto_filter.ref})')
    check(not ({4, 5, 6} & hidden), f'rows the filter hid are shown again ({sorted(hidden)})')
    check(10 in hidden, 'the row hidden by hand is still hidden')
    errs = [e for e in page.errors if 'CSP' not in e]
    check(not errs, f'no console errors in Abakion data tools {errs[:3]}')
    ctx.close()

    # 5. A new filter made in the editor on a new workbook is written to the file.
    ctx, page = new_page(browser)
    page.goto(BASE, wait_until='networkidle')
    page.get_by_text('New workbook').first.click()
    grid = Grid(page)
    for r, (a, b) in enumerate([('Item', 'Price'), ('Olive', '3'), ('Fig', '5'), ('Honey', '9')]):
        grid.type_at(0, r, a)
        grid.type_at(1, r, b)
    grid.select(0, 0, 1, 3)
    ribbon(page, 'Data')
    command(page, 'sheet.command.smart-toggle-filter')
    path = save(page, 'new-filter.xlsx')
    ws = load_workbook(path).active
    check(ws.auto_filter.ref == 'A1:B4', f'a filter added in the editor is saved ({ws.auto_filter.ref})')
    xml = sheet_xml(path, 1)
    check(xml.count('<autoFilter') == 1, 'exactly one autoFilter element is written')
    ctx.close()


with sync_playwright() as p:
    browser = p.chromium.launch(args=['--no-sandbox'])
    if wanted('excel-data'):
        excel_data(browser)
    browser.close()

print()
print(f'{len(failures)} failure(s)')
for f in failures:
    print('  -', f)
sys.exit(1 if failures else 0)
