"""
Office feature parity checks in real Chrome (Playwright), one section per feature area.
Run with the app served at BASE (same as tests/e2e.py), after tests/make_feature_fixtures.py:

  python3 tests/make_feature_fixtures.py
  python3 tests/features_e2e.py http://127.0.0.1:8090/something/ [section ...]

Sections: excel-data (sort, filter, find & replace), excel-rules (conditional formatting and
data validation), excel-links (hyperlinks and notes), word-find (Find & Replace and Word Count in Papyros), pinax-arrange (align, rotate, group), pinax-tables (insert table, rows and columns), pinax-find (Find & Replace in Pinax), pinax-design (backgrounds and transitions), pinax-charts (show, insert and edit charts), pinax-animations (entrance effects and playing them). With no section names, all run.
Each saved file is re-read with openpyxl / python-docx / python-pptx, so what is checked is what
Office will open, not just what the editor shows.
"""
import base64, os, re, shutil, subprocess, sys, zipfile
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


def open_fixture_path(page, path):
    page.goto(BASE, wait_until='networkidle')
    data = base64.b64encode(open(path, 'rb').read()).decode()
    page.evaluate(DROP_JS, [os.path.basename(path), data])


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


def cf_rules(ws):
    """[(sqref, type, operator, formulas, dxf)] of a sheet, in priority order."""
    out = []
    for rng in ws.conditional_formatting:
        for r in rng.rules:
            out.append((r.priority, str(rng.sqref), r.type, r.operator, list(r.formula or []), r.dxf, r))
    out.sort(key=lambda t: t[0])
    return [t[1:] for t in out]


def excel_rules(browser):
    from openpyxl import load_workbook

    ctx, page = new_page(browser)
    open_fixture(page, 'features_cf_dv.xlsx')
    page.locator('.hdr__app', has_text='Abakion').wait_for(timeout=20000)
    grid = Grid(page)
    check(page.locator('.hdr__pill--dirty').count() == 0, 'opening a workbook with rules does not mark it unsaved')
    page.screenshot(path=os.path.join(OUT, 'abakion-rules.png'))

    # 1. Untouched round-trip: every rule comes back with its meaning and look.
    path = save(page, 'rules-roundtrip.xlsx')
    wb = load_workbook(path)
    rules = cf_rules(wb['Rules'])
    kinds = [(sq, t) for sq, t, *_ in rules]
    check(kinds == [('A2:A6', 'cellIs'), ('A2:A6', 'cellIs'), ('B2:B6', 'colorScale'), ('C2:C6', 'dataBar'), ('D2:D6', 'iconSet'),
                    ('E2:E6', 'containsText'), ('F2:F6', 'duplicateValues'), ('G2:G6', 'expression'), ('A2:A6', 'aboveAverage')],
          f'all nine conditional formats kept, in priority order ({kinds})')
    if len(rules) == 9:
        gt, btw, scale, bar, icons, text, dup, expr, std = rules
        check(gt[2] == 'greaterThan' and gt[3] == ['50'] and (gt[4].fill.bgColor.rgb or '').endswith('FFC7CE'), 'greater-than rule keeps its number and fill')
        check(btw[2] == 'between' and btw[3] == ['30', '60'] and btw[4].font.b and (btw[4].font.color.rgb or '').endswith('006100'), 'between rule keeps both bounds and bold green font')
        cs = scale[5].colorScale
        check([c.type for c in cs.cfvo] == ['min', 'percentile', 'max'] and float(cs.cfvo[1].val) == 50, 'colour scale keeps its three stops')
        check([str(c.rgb)[-6:] for c in cs.color] == ['F8696B', 'FFEB84', '63BE7B'], 'colour scale keeps its colours')
        check(str(bar[5].dataBar.color.rgb)[-6:] == '638EC6', 'data bar keeps its colour')
        iset = icons[5].iconSet
        check(iset.iconSet == '3Arrows' and [float(c.val) for c in iset.cfvo] == [0, 33, 67] and all(c.type == 'percent' for c in iset.cfvo), f'icon set keeps its type and thresholds ({iset.iconSet}, {[c.val for c in iset.cfvo]})')
        check(text[5].text == 'apple' and 'SEARCH("apple",E2)' in text[3][0], 'text rule keeps its text and Excel formula')
        check(dup[4].font.i, 'duplicate rule keeps its italic style')
        check(expr[3] == ['MOD(G2,2)=1'] and expr[4].font.strike, 'formula rule keeps its formula and style')
        check(std[5].stdDev == 1 and (std[4].font.color.rgb or '').endswith('9C0006'), 'a rule Abakion cannot edit (std. deviation) is kept verbatim with its style')

    dvs = {str(d.sqref): d for d in wb['Inputs'].data_validations.dataValidation}
    check(len(dvs) == 9, f'all nine validations kept ({sorted(dvs)})')
    lst = dvs.get('A2:A100')
    check(lst is not None and lst.type == 'list' and lst.formula1 == '"Fig,Olive,Grape"' and lst.allow_blank, 'list validation keeps its items')
    check(lst is not None and lst.showErrorMessage and lst.error == 'Pick from the list' and lst.errorTitle == 'Bad fruit', 'list validation keeps its error message')
    check(lst is not None and lst.showInputMessage and lst.prompt == 'Choose one' and lst.promptTitle == 'Fruit', 'list validation keeps its input prompt')
    whole = dvs.get('B2:B100')
    check(whole is not None and whole.type == 'whole' and whole.formula1 == '1' and whole.formula2 == '10' and whole.errorStyle == 'warning', 'whole-number validation keeps range and warning style')
    check(whole is not None and not whole.allow_blank, 'an unset "ignore blank" stays unset')
    check(dvs.get('C2:C100') is not None and dvs['C2:C100'].operator == 'lessThan' and dvs['C2:C100'].formula1 == '1', 'decimal validation kept')
    check(dvs.get('D2:D100') is not None and dvs['D2:D100'].formula1 == '45292', f"date validation keeps its date ({dvs.get('D2:D100') and dvs['D2:D100'].formula1})")
    check(dvs.get('E2:E100') is not None and dvs['E2:E100'].type == 'textLength', 'text-length validation kept')
    ref = dvs.get('F2:F10 F20:F30')
    check(ref is not None and ref.formula1 == '$J$2:$J$4' and ref.showDropDown, 'range list with two areas and a hidden arrow kept')
    check(dvs.get('G2:G10') is not None and dvs['G2:G10'].formula1 == 'ISNUMBER(SEARCH("y",G2))', 'custom-formula validation kept')
    t = dvs.get('H2:H10')
    check(t is not None and t.type == 'time' and t.formula1 == '0.25' and t.formula2 == '0.75', 'time validation (not editable in Abakion) kept verbatim')
    check(dvs.get('B200') is not None and dvs['B200'].formula1 == 'Qty_Min', 'a validation limit that is a name stays a name')

    # 2. A stop-style validation refuses a wrong value; a right one is accepted.
    sheet_tab(page, 'Inputs')
    grid.type_at(4, 2, 'ABC')
    page.wait_for_timeout(800)
    page.screenshot(path=os.path.join(OUT, 'abakion-invalid.png'))
    check(page.get_by_text('Two letters only').count() > 0, 'typing a value the validation forbids shows its error message')
    page.keyboard.press('Escape')
    page.wait_for_timeout(300)
    grid.type_at(4, 3, 'OK')
    path = save(page, 'rules-valid.xlsx')
    ins = load_workbook(path)['Inputs']
    check(ins['E3'].value in (None, ''), f"the refused value is not kept ({ins['E3'].value!r})")
    check(ins['E4'].value == 'OK', f"a valid value is accepted ({ins['E4'].value!r})")
    # Empty cells are not marked invalid (Excel never flags blanks), whatever "ignore blank" says.
    page.screenshot(path=os.path.join(OUT, 'abakion-validation.png'))

    # 3. Add rules in the editor: a data bar (Insert) and a drop-down (Insert > Dropdown).
    sheet_tab(page, 'Rules')
    grid.select(6, 1, 6, 5)
    ribbon(page, 'Insert')
    command(page, 'sheet.command.add-data-bar-conditional-rule')
    page.wait_for_timeout(300)
    menu = page.locator('[role=menu], [class*=dropdown], [class*=popup]').last
    # The data-bar button may open a palette; pick its first choice when it does.
    items = page.locator('[role=menuitem], [class*=menu-item]').all()
    if items:
        items[0].click()
        page.wait_for_timeout(500)
    path = save(page, 'rules-added.xlsx')
    rules = cf_rules(load_workbook(path)['Rules'])
    check(any(sq == 'G2:G6' and t == 'dataBar' for sq, t, *_ in rules), f'a data bar added in the editor is saved ({[(sq, t) for sq, t, *_ in rules]})')
    check(len(rules) == 10, f'existing rules untouched when adding one ({len(rules)})')

    errs = [e for e in page.errors if 'CSP' not in e]
    check(not errs, f'no console errors in Abakion rules {errs[:3]}')
    ctx.close()


def excel_links(browser):
    from openpyxl import load_workbook

    ctx, page = new_page(browser)
    open_fixture(page, 'features_links_notes.xlsx')
    page.locator('.hdr__app', has_text='Abakion').wait_for(timeout=20000)
    grid = Grid(page)
    # The fixture stores its notes where openpyxl puts them, which ExcelJS alone cannot open.
    check(page.get_by_text('could not be opened').count() == 0, 'a workbook with notes at openpyxl part names opens')
    check(page.locator('.hdr__pill--dirty').count() == 0, 'opening links and notes does not mark the workbook unsaved')

    path = save(page, 'links-roundtrip.xlsx')
    ws = load_workbook(path)['Links']
    check(ws['A1'].hyperlink is not None and ws['A1'].hyperlink.target == 'https://example.com/path?q=1&r=2', f"web link kept ({ws['A1'].hyperlink and ws['A1'].hyperlink.target})")
    check(ws['A2'].hyperlink is not None and ws['A2'].hyperlink.target == 'mailto:info@example.com', 'mail link kept')
    check(ws['A3'].hyperlink is not None and ws['A3'].hyperlink.location == "'Other sheet'!B3", f"link to another sheet kept ({ws['A3'].hyperlink and ws['A3'].hyperlink.location})")
    check(ws['A4'].hyperlink is not None and ws['A4'].hyperlink.location == 'SomeName', 'link to a defined name kept')
    check(ws['A3'].value == 'Go to totals', 'linked cell keeps its text')
    check(ws['B1'].comment is not None and 'Checked by the treasurer' in ws['B1'].comment.text, f"note on a filled cell kept ({ws['B1'].comment and ws['B1'].comment.text!r})")
    check(ws['C5'].comment is not None and ws['C5'].comment.text.replace('\r', '') == 'Empty cell with a note\nsecond line', 'note on an empty cell kept, with its line break')
    check(ws['B1'].value == 42, 'a noted cell keeps its value')

    # Add a note (right-click > Add Note) and a link (Ctrl+K) in the editor.
    grid.click(3, 0)
    x, y = grid.xy(3, 0)
    page.mouse.click(x, y, button='right')
    page.wait_for_timeout(500)
    page.get_by_role('button', name='Add Note').click()
    page.wait_for_timeout(600)
    page.keyboard.type('Added in Abakion')
    page.wait_for_timeout(300)
    grid.click(6, 6)
    page.wait_for_timeout(500)
    grid.click(3, 2)
    page.keyboard.press('Control+k')
    page.wait_for_timeout(600)
    page.get_by_placeholder('Enter label').fill('Greek Office')
    page.get_by_placeholder('Enter link').fill('https://example.org/agora')
    page.get_by_role('button', name='Confirm').click()
    page.wait_for_timeout(600)
    # A link that must never be written: javascript:.
    grid.click(3, 3)
    page.keyboard.press('Control+k')
    page.wait_for_timeout(600)
    page.get_by_placeholder('Enter label').fill('Evil')
    page.get_by_placeholder('Enter link').fill('javascript:alert(1)')
    page.get_by_role('button', name='Confirm').click()
    page.wait_for_timeout(600)
    page.keyboard.press('Escape')
    path = save(page, 'links-added.xlsx')
    ws = load_workbook(path)['Links']
    check(ws['D1'].comment is not None and 'Added in Abakion' in ws['D1'].comment.text, f"a note added in the editor is saved ({ws['D1'].comment and ws['D1'].comment.text!r})")
    check(ws['D3'].hyperlink is not None and ws['D3'].hyperlink.target == 'https://example.org/agora' and ws['D3'].value == 'Greek Office', f"a link added with Ctrl+K is saved ({ws['D3'].hyperlink and ws['D3'].hyperlink.target}, {ws['D3'].value!r})")
    check(ws['D4'].hyperlink is None or not str(ws['D4'].hyperlink.target or '').lower().startswith('javascript'), 'a javascript: link is never written to the file')
    check(ws['B1'].comment is not None and ws['A3'].hyperlink is not None, 'existing notes and links survive the edits')

    errs = [e for e in page.errors if 'CSP' not in e]
    check(not errs, f'no console errors with links and notes {errs[:3]}')
    ctx.close()


def word_find(browser):
    """Papyros Find and Replace (Ctrl+H) and Word Count (Ctrl+Shift+G), with their edge cases."""
    from docx import Document
    print('--- Word: Find & Replace, Word Count ---')
    ctx, page = new_page(browser)
    open_fixture(page, 'features_word.docx')
    page.locator('.hdr__app', has_text='Papyros').wait_for(timeout=20000)
    page.wait_for_timeout(3000)
    page.locator('text=heart of Athens').first.click()
    page.wait_for_timeout(300)

    # Word Count first, on the untouched file: 28 words in 5 non-empty paragraphs (table cells count).
    page.keyboard.press('Control+Shift+G')
    wc = page.locator('dialog.confirm[open]', has_text='Word Count')
    wc.wait_for(timeout=10000)
    rows = dict(zip(wc.locator('dt').all_inner_texts(), wc.locator('dd').all_inner_texts()))
    check(rows.get('Words') == '28', f"Word Count counts the words, table cells included ({rows})")
    check(rows.get('Paragraphs') == '5' and rows.get('Pages') == '1', f'Word Count leaves out the empty paragraph and shows one page ({rows})')
    check(rows.get('Characters (no spaces)') == '136' and rows.get('Characters (with spaces)') == '159', f'Word Count counts characters with and without spaces ({rows})')
    page.keyboard.press('Escape')
    page.wait_for_timeout(300)
    check(page.locator('dialog.confirm[open]').count() == 0, 'Escape closes Word Count')
    page.get_by_role('button', name='Word count').click()
    wc.wait_for(timeout=10000)
    check(True, 'the header button opens Word Count too')
    wc.get_by_role('button', name='Close').click()

    panel = page.locator('.find-replace')
    status = page.locator('.find-replace__status')
    find = panel.get_by_label('Find what')
    repl = panel.get_by_label('Replace with')
    page.locator('text=heart of Athens').first.click()
    page.keyboard.press('Control+h')
    panel.wait_for(timeout=5000)
    check(find.evaluate('e => e === document.activeElement'), 'Ctrl+H opens Find and Replace with the cursor in Find what')

    def count(q, case=False, whole=False):
        panel.get_by_label('Match case').set_checked(case)
        panel.get_by_label('Find whole words only').set_checked(whole)
        find.fill(q)
        page.wait_for_timeout(250)
        return status.inner_text().strip()

    check(count('agora') == '5 matches', f"finds every case of the word, inside longer words and in tables ({status.inner_text()!r})")
    check(count('agora', case=True) == '3 matches', f'Match case narrows it ({status.inner_text()!r})')
    check(count('agora', whole=True) == '4 matches', f'Find whole words only skips agoraphobia ({status.inner_text()!r})')
    check(count('agora', case=True, whole=True) == '2 matches', f'both options together ({status.inner_text()!r})')
    check(count('zzzz') == 'No matches', f'a missing word says No matches ({status.inner_text()!r})')
    check(count('5$ (five') == '1 match', f'search text is literal, not a pattern ({status.inner_text()!r})')
    check(count('[brackets]') == '1 match', f'brackets are literal too ({status.inner_text()!r})')
    find.fill('')
    page.wait_for_timeout(200)
    check(panel.get_by_role('button', name='Replace all').is_disabled(), 'with nothing to find, the buttons are off')

    count('agora', whole=True)
    panel.get_by_role('button', name='Find next').click()
    page.wait_for_timeout(200)
    check(status.inner_text().strip() == '1 of 4 matches', f'Find next goes to the first match ({status.inner_text()!r})')
    panel.get_by_role('button', name='Previous').click()
    panel.get_by_role('button', name='Previous').click()
    page.wait_for_timeout(200)
    check(status.inner_text().strip() == '3 of 4 matches', f'Previous wraps around from the first match ({status.inner_text()!r})')
    find.press('Enter')
    page.wait_for_timeout(200)
    check(status.inner_text().strip() == '4 of 4 matches', f'Enter in Find what goes to the next match ({status.inner_text()!r})')
    find.press('Shift+Enter')
    page.wait_for_timeout(200)
    check(status.inner_text().strip() == '3 of 4 matches', f'Shift+Enter goes back ({status.inner_text()!r})')

    # A replacement that contains what is searched for must not loop, and Undo takes it back in one step.
    repl.fill('agora agora')
    panel.get_by_role('button', name='Replace all').click()
    page.wait_for_timeout(500)
    check(status.inner_text().strip() == 'Replaced 4 matches.', f'Replace all reports how many it replaced ({status.inner_text()!r})')
    find.fill('agor')
    find.fill('agora')
    page.wait_for_timeout(300)
    check(status.inner_text().strip() == '8 matches', f'a replacement containing the search text is replaced once ({status.inner_text()!r})')
    check(page.locator('.hdr__pill--dirty').count() == 1, 'Replace all marks the document unsaved')
    page.keyboard.press('Escape')
    page.wait_for_timeout(200)
    check(panel.count() == 0, 'Escape closes Find and Replace')
    page.keyboard.press('Control+z')
    page.wait_for_timeout(500)
    page.get_by_role('button', name='Find & Replace').click()
    panel.wait_for(timeout=5000)
    page.wait_for_timeout(300)
    check(status.inner_text().strip() == '4 matches', f'one Ctrl+Z undoes the whole Replace all ({status.inner_text()!r})')

    # Replace one at a time: the first press selects, the next replaces and moves on.
    count('Stoa', case=True)
    repl.fill('Portico')
    panel.get_by_role('button', name='Replace', exact=True).click()
    page.wait_for_timeout(200)
    check(status.inner_text().strip() == '1 of 1 match', f'Replace first selects the match ({status.inner_text()!r})')
    panel.get_by_role('button', name='Replace', exact=True).click()
    page.wait_for_timeout(300)
    check(status.inner_text().strip() == 'All done.', f'Replace then replaces it and says when none are left ({status.inner_text()!r})')

    # Replace with nothing deletes; then the rest of the word everywhere, not just whole words.
    count(' and [brackets]')
    repl.fill('')
    panel.get_by_role('button', name='Replace all').click()
    page.wait_for_timeout(300)
    count('agora')
    repl.fill('Polis')
    panel.get_by_role('button', name='Replace all').click()
    page.wait_for_timeout(400)
    check(status.inner_text().strip() == 'Replaced 5 matches.', f'Replace all with no options replaces all five ({status.inner_text()!r})')
    panel.get_by_label('Close Find and Replace').click()

    path = save(page, 'word-find.docx')
    d = Document(path)
    text = '\n'.join(p.text for p in d.paragraphs)
    cells = [c.text for c in d.tables[0].rows[0].cells] if d.tables else []
    check('agora' not in text.lower() and text.count('Polis') == 4 and 'Polisphobia' in text, f'the saved file has every replacement ({text[:160]!r})')
    check(cells == ['Polis', 'Portico'], f'replacements inside a table are saved ({cells})')
    check('[brackets]' not in text and 'Price: 5$ (five dollars).' in text, f'replacing with nothing deletes the text ({text[-60:]!r})')

    errs = [e for e in page.errors if 'CSP' not in e]
    check(not errs, f'no console errors in Find and Replace {errs[:3]}')
    ctx.close()


def pinax_arrange(browser):
    """Pinax Align, Distribute, Rotate/Flip and Group/Ungroup, checked in the saved file."""
    from pptx import Presentation
    from pptx.util import Inches
    print('--- PowerPoint: align, rotate, group ---')
    ctx, page = new_page(browser)
    open_fixture(page, 'features_arrange.pptx')
    page.locator('.hdr__app', has_text='Pinax').wait_for(timeout=20000)
    page.locator('.px-canvas .px-slide').wait_for(timeout=20000)
    page.wait_for_timeout(800)
    top = lambda text: page.locator('.px-canvas [data-top]', has_text=text).first
    tb = page.locator('.px-toolbar')

    def menu(label, item):
        tb.get_by_role('button', name=f'{label} ▾').click()
        tb.get_by_role('button', name=item, exact=True).click()
        page.wait_for_timeout(250)

    def select(*texts):
        page.locator('.px-canvas').click(position={'x': 3, 'y': 3})
        for i, t in enumerate(texts):
            top(t).click(modifiers=['Shift'] if i else [])
        page.wait_for_timeout(150)

    def toast_has(text):
        try:
            page.locator('.toast', has_text=text).first.wait_for(timeout=3000)
            return True
        except Exception:
            return False

    check(tb.get_by_role('button', name='Align ▾').is_disabled(), 'Align is off with nothing selected')
    select('Alpha', 'Beta', 'Gamma')
    menu('Align', 'Align top')
    menu('Align', 'Distribute horizontally')

    select('Beta')
    menu('Rotate', 'Rotate right 90°')
    menu('Rotate', 'Flip horizontal')

    select('Cell')
    menu('Rotate', 'Rotate right 90°')
    check(toast_has('cannot be rotated'), 'a table alone cannot be rotated, and Pinax says so')
    select('Cell', 'Alpha')
    page.keyboard.press('Control+g')
    check(toast_has('cannot be grouped'), 'a table cannot be grouped, and Pinax says so')
    select('Alpha')
    page.keyboard.press('Control+g')
    check(toast_has('two or more'), 'one object alone is not grouped')

    before = page.locator('.px-canvas [data-top]').count()
    select('Alpha', 'Gamma')
    page.keyboard.press('Control+g')
    page.wait_for_timeout(300)
    after = page.locator('.px-canvas [data-top]').count()
    check(after == before - 1, f'Ctrl+G makes one object of two ({before} -> {after})')
    page.keyboard.press('ArrowRight')
    page.wait_for_timeout(200)

    # Undo and redo the group.
    page.keyboard.press('Control+z')
    page.keyboard.press('Control+z')
    page.wait_for_timeout(200)
    check(page.locator('.px-canvas [data-top]').count() == before, 'Undo takes the group apart again')
    page.keyboard.press('Control+y')
    page.keyboard.press('Control+y')
    page.wait_for_timeout(200)
    check(page.locator('.px-canvas [data-top]').count() == after, 'Redo groups them again')

    select('Delta')
    menu('Group', 'Ungroup (Ctrl+Shift+G)')
    check(page.locator('.px-canvas [data-top]').count() == after + 1, 'Ungroup splits a group saved by PowerPoint')
    page.wait_for_timeout(300)

    path = save(page, 'arrange.pptx')
    sl = Presentation(path).slides[0]
    by = {sh.name: sh for sh in sl.shapes}
    groups = [sh for sh in sl.shapes if sh.shape_type == 6]
    check(len(groups) == 1 and sorted(c.name for c in groups[0].shapes) == ['Alpha', 'Gamma'], f'the new group holds Alpha and Gamma ({[ [c.name for c in g.shapes] for g in groups]})')
    g = groups[0] if groups else None
    if g is not None:
        kids = {c.name: c for c in g.shapes}
        check(g.left == Inches(1) + 38100 and g.top == Inches(1), f'the group moved as one ({g.left}, {g.top})')
        check(kids['Alpha'].top == kids['Gamma'].top == Inches(1), f'Align top lined them up ({kids["Alpha"].top}, {kids["Gamma"].top})')
        check(kids['Alpha'].left == Inches(1) and kids['Gamma'].left == Inches(8), 'Distribute kept the outermost two in place')
    beta = by.get('Beta')
    check(beta is not None and beta.top == Inches(1) and beta.left == Inches(4), f'Distribute horizontally gave equal gaps ({beta and beta.left})')
    xfrm = beta._element.spPr.find('{http://schemas.openxmlformats.org/drawingml/2006/main}xfrm') if beta is not None else None
    check(xfrm is not None and xfrm.get('rot') == str(270 * 60000) and xfrm.get('flipH') == '1', f'rotate then flip is saved as PowerPoint writes it ({xfrm is not None and dict(xfrm.attrib)})')
    check('Delta' in by and 'Epsilon' in by and by['Delta'].left == Inches(10) and by['Epsilon'].left == Inches(11.5), 'ungrouped shapes stay where they were')
    check('Saved group' not in by, 'the ungrouped group is gone from the file')
    tbl = [sh for sh in sl.shapes if sh.has_table]
    check(len(tbl) == 1 and tbl[0]._element.find('.//{http://schemas.openxmlformats.org/drawingml/2006/main}xfrm') is None, 'the table was not rotated')
    ids = [int(e.get('id')) for e in sl.shapes._spTree.iter('{http://schemas.openxmlformats.org/presentationml/2006/main}cNvPr')]
    check(len(ids) == len(set(ids)), f'every shape has its own id ({sorted(ids)})')

    # The saved file opens again in Pinax with the group in it.
    open_fixture_path(page, path)
    page.locator('.px-canvas .px-slide').wait_for(timeout=20000)
    page.wait_for_timeout(600)
    check(page.locator('.px-canvas .px-group').count() == 1, 'Pinax reopens its own group')
    errs = [e for e in page.errors if 'CSP' not in e]
    check(not errs, f'no console errors while arranging {errs[:3]}')
    ctx.close()
    if shutil.which('soffice'):
        r = subprocess.run(['soffice', '--headless', '--convert-to', 'pdf', '--outdir', OUT, path], capture_output=True, timeout=120)
        check(os.path.exists(path[:-5] + '.pdf'), f'LibreOffice opens the arranged deck ({r.returncode})')


def pinax_tables(browser):
    """Pinax Insert Table and the table Layout tools, with merged cells and unsaved text."""
    from pptx import Presentation
    print('--- PowerPoint: tables ---')
    ctx, page = new_page(browser)
    open_fixture(page, 'features_tables.pptx')
    page.locator('.hdr__app', has_text='Pinax').wait_for(timeout=20000)
    page.locator('.px-canvas .px-slide').wait_for(timeout=20000)
    page.wait_for_timeout(800)
    tb = page.locator('.px-toolbar')
    tables = page.locator('.px-canvas [data-top]:has(td[data-cell])')

    def menu(label, item):
        tb.get_by_role('button', name=f'{label} ▾').click()
        tb.get_by_role('button', name=item, exact=True).click()
        page.wait_for_timeout(300)

    def toast_has(text):
        try:
            page.locator('.toast', has_text=text).first.wait_for(timeout=3000)
            return True
        except Exception:
            return False

    def cell_text(t, r, c):
        return tables.nth(t).locator(f'td[data-cell="{r},{c}"]').inner_text().replace('\u200b', '').strip()

    editor_text = lambda: page.locator('.px-text-editor .ProseMirror').inner_text().strip()

    check(tb.get_by_role('button', name='Layout ▾').is_disabled(), 'table Layout is off until a table is selected')

    # Type into a cell, then insert a row above it: the typed text moves down with its row.
    tables.nth(0).locator('td[data-cell="0,1"]').dblclick()
    page.locator('.px-text-editor .ProseMirror').wait_for(timeout=5000)
    page.keyboard.press('End')
    page.keyboard.type(' typed')
    page.wait_for_timeout(200)
    menu('Layout', 'Insert row above')
    check(editor_text() == 'Head B typed' and cell_text(0, 0, 1) == '' and cell_text(0, 1, 0) == 'Head A', f'a row inserted above keeps unsaved text in its cell, and the cursor stays in it ({editor_text()!r})')
    menu('Layout', 'Insert column right')
    check(cell_text(0, 1, 2) == '' and cell_text(0, 1, 3) == 'Head C' and editor_text() == 'Head B typed', f'a column inserted right of the cursor ({cell_text(0, 1, 3)!r})')
    page.keyboard.press('Escape')
    page.wait_for_timeout(200)
    tables.nth(0).locator('td[data-cell="0,0"]').dblclick()
    page.locator('.px-text-editor .ProseMirror').wait_for(timeout=5000)
    menu('Layout', 'Delete row')
    check(tables.nth(0).locator('tr').count() == 2 and cell_text(0, 0, 1) == 'Head B typed' and editor_text() == 'Head A', f'Delete row removes the row with the cursor, which moves to the row below ({editor_text()!r})')
    page.keyboard.press('Escape')
    page.wait_for_timeout(200)

    # The merged table: delete the first row of a vertical merge; the merge and its text move down.
    page.locator('.px-canvas').click(position={'x': 3, 'y': 3})
    tables.nth(1).locator('td[data-cell="0,0"]').dblclick()
    page.locator('.px-text-editor .ProseMirror').wait_for(timeout=5000)
    menu('Layout', 'Delete row')
    page.keyboard.press('Escape')
    page.wait_for_timeout(200)

    # Without a cursor in a cell, inserting appends and deleting asks for a cell.
    page.locator('.px-canvas').click(position={'x': 3, 'y': 3})
    tables.nth(1).click()
    menu('Layout', 'Insert row below')
    menu('Layout', 'Delete column')
    check(toast_has('Double-click a cell'), 'Delete column without a cell says what to do')

    # Insert > Table: 3 columns by 4 rows, then refuse to delete the last row of a 1x1 table.
    page.locator('.px-canvas').click(position={'x': 3, 'y': 3})
    tb.get_by_role('button', name='Table ▾').click()
    tb.get_by_role('button', name='3 by 4 table').hover()
    check('3 × 4 table' in tb.locator('.px-table-pick__label').inner_text(), 'the size picker shows the size it will insert')
    tb.get_by_role('button', name='3 by 4 table').click()
    page.wait_for_timeout(300)
    check(tables.count() == 3, f'Insert Table adds a table ({tables.count()})')
    check(tables.nth(2).locator('tr').count() == 4 and tables.nth(2).locator('tr').first.locator('td').count() == 3, 'the new table has 4 rows of 3 cells')
    tables.nth(2).locator('td[data-cell="0,0"]').dblclick()
    page.locator('.px-text-editor .ProseMirror').wait_for(timeout=5000)
    page.keyboard.type('New head')
    page.keyboard.press('Escape')
    page.wait_for_timeout(200)
    page.locator('.px-canvas').click(position={'x': 3, 'y': 3})
    tb.get_by_role('button', name='Table ▾').click()
    tb.get_by_role('button', name='1 by 1 table').click()
    page.wait_for_timeout(300)
    tables.nth(3).locator('td[data-cell="0,0"]').dblclick()
    page.locator('.px-text-editor .ProseMirror').wait_for(timeout=5000)
    menu('Layout', 'Delete row')
    check(toast_has('at least one row'), 'the last row of a table is not deleted, and Pinax says so')
    menu('Layout', 'Delete table')
    page.wait_for_timeout(300)
    check(tables.count() == 3, 'Delete table removes the table')

    path = save(page, 'tables.pptx')
    sl = Presentation(path).slides[0]
    tbls = [sh.table for sh in sl.shapes if sh.has_table]
    check(len(tbls) == 3, f'three tables are saved ({len(tbls)})')
    if len(tbls) == 3:
        t0, t1, t2 = tbls
        g0 = [[c.text for c in r.cells] for r in t0.rows]
        check(len(t0.columns) == 4 and len(t0.rows) == 2 and ['Head A', 'Head B typed', '', 'Head C'] in g0, f'the first table has its new column, the typed text, and its rows ({g0})')
        frame0 = [sh for sh in sl.shapes if sh.has_table][0]
        check(abs(frame0.width - sum(c.width for c in t0.columns)) <= 4, f'the table frame grows with its columns ({frame0.width} vs {sum(c.width for c in t0.columns)})')
        g1 = [[c.text for c in r.cells] for r in t1.rows]
        m = t1.cell(0, 0)
        check(not m.is_merge_origin and m.text == 'Merged' and g1[0] == ['Merged', 'r1'], f'deleting the first row of a two-row merge leaves one cell with the text ({g1}, span {m.span_height})')
        check(len(t1.rows) == 3 and g1[-1] == ['', ''], f'Insert row below with no cursor appends a row ({g1})')
        check(len(t2.rows) == 4 and len(t2.columns) == 3 and t2.cell(0, 0).text == 'New head', f'the inserted table is saved with its text ({len(t2.rows)}x{len(t2.columns)})')
        tblPr = t2._tbl.tblPr
        check(tblPr.get('firstRow') == '1' and tblPr.get('bandRow') == '1', 'the inserted table has a header row and banded rows, as in PowerPoint')
    ids = [int(e.get('id')) for e in sl.shapes._spTree.iter('{http://schemas.openxmlformats.org/presentationml/2006/main}cNvPr')]
    check(len(ids) == len(set(ids)), f'every shape has its own id ({sorted(ids)})')
    errs = [e for e in page.errors if 'CSP' not in e]
    check(not errs, f'no console errors with tables {errs[:3]}')
    ctx.close()
    if shutil.which('soffice'):
        r = subprocess.run(['soffice', '--headless', '--convert-to', 'pdf', '--outdir', OUT, path], capture_output=True, timeout=120)
        check(os.path.exists(path[:-5] + '.pdf'), f'LibreOffice opens the deck with edited tables ({r.returncode})')


def pinax_find(browser):
    """Pinax Find and Replace across slides, runs, notes, tables and groups."""
    from pptx import Presentation
    print('--- PowerPoint: Find & Replace ---')
    ctx, page = new_page(browser)
    open_fixture(page, 'features_find.pptx')
    page.locator('.hdr__app', has_text='Pinax').wait_for(timeout=20000)
    page.locator('.px-canvas .px-slide').wait_for(timeout=20000)
    page.wait_for_timeout(800)
    panel = page.locator('.find-replace')
    status = panel.locator('.find-replace__status')
    find = panel.get_by_label('Find what')
    repl = panel.get_by_label('Replace with')

    def count(q, case=False, whole=False):
        panel.get_by_label('Match case').set_checked(case)
        panel.get_by_label('Find whole words only').set_checked(whole)
        find.fill(q)
        page.wait_for_timeout(200)
        return status.inner_text().strip()

    page.keyboard.press('Control+h')
    panel.wait_for(timeout=5000)
    check(find.evaluate('e => e === document.activeElement'), 'Ctrl+H opens Find and Replace in Pinax')
    check(count('agora') == '7 matches', f'finds on every slide, in notes, tables and groups, across runs ({status.inner_text()!r})')
    check(count('agora', case=True) == '5 matches', f'Match case ({status.inner_text()!r})')
    check(count('agora', whole=True) == '6 matches', f'Find whole words only ({status.inner_text()!r})')
    check(count('zzz') == 'No matches', 'a missing word says No matches')
    count('agora', whole=True)
    panel.get_by_role('button', name='Find next').click()
    page.wait_for_timeout(200)
    check(status.inner_text().strip() == '1 of 6 matches · slide 1', f'Find next starts on this slide ({status.inner_text()!r})')
    for _ in range(3):
        panel.get_by_role('button', name='Find next').click()
    page.wait_for_timeout(200)
    st = status.inner_text().strip()
    check(st == '4 of 6 matches · slide 2', f'Find next moves on to the next slide ({st!r})')
    check('px-thumb--current' in (page.locator('.px-thumb').nth(1).get_attribute('class') or ''), 'the slide with the match is shown')
    check(page.locator('.px-canvas .px-sel').count() == 1, 'the object with the match is selected')
    panel.get_by_role('button', name='Previous').click()
    page.wait_for_timeout(200)
    check(status.inner_text().strip() == '3 of 6 matches · slide 1 notes', f'a match in the notes says so ({status.inner_text()!r})')

    repl.fill('Stoa')
    panel.get_by_role('button', name='Replace all').click()
    page.wait_for_timeout(300)
    check(status.inner_text().strip() == 'Replaced 6 matches.', f'Replace all ({status.inner_text()!r})')
    check(count('agora') == '1 match', f'only agoraphobia is left ({status.inner_text()!r})')
    check(page.locator('.hdr__pill--dirty').count() == 1, 'Replace all marks the presentation unsaved')
    page.keyboard.press('Escape')
    page.wait_for_timeout(200)
    check(panel.count() == 0, 'Escape closes Find and Replace')
    page.keyboard.press('Control+z')
    page.wait_for_timeout(300)
    page.keyboard.press('Control+f')
    panel.wait_for(timeout=5000)
    check(count('agora') == '7 matches', f'one Ctrl+Z undoes the whole Replace all ({status.inner_text()!r})')
    page.keyboard.press('Escape')
    page.keyboard.press('Control+y')
    page.wait_for_timeout(300)
    page.get_by_role('button', name='Find & Replace').click()
    panel.wait_for(timeout=5000)
    check(count('agora') == '1 match', f'Ctrl+Y redoes it ({status.inner_text()!r})')

    count('agoraphobia')
    repl.fill('fear')
    panel.get_by_role('button', name='Replace', exact=True).click()
    page.wait_for_timeout(200)
    check(status.inner_text().strip().startswith('1 of 1 match'), f'Replace first goes to the match ({status.inner_text()!r})')
    panel.get_by_role('button', name='Replace', exact=True).click()
    page.wait_for_timeout(300)
    check(status.inner_text().strip() == 'All done.', f'then replaces it ({status.inner_text()!r})')
    panel.get_by_label('Close Find and Replace').click()

    path = save(page, 'find.pptx')
    prs = Presentation(path)
    s1, s2, s3 = prs.slides
    check(s1.shapes.title.text == 'The Stoa', f'the title is replaced ({s1.shapes.title.text!r})')
    runs = s1.placeholders[1].text_frame.paragraphs[0].runs
    check(''.join(r.text for r in runs) == 'The Stoa of Athens' and runs[0].font.bold, f'a match across two runs takes the first run\'s format ({[(r.text, r.font.bold) for r in runs]})')
    check(s1.notes_slide.notes_text_frame.text == 'Mention the Stoa.', f'notes are replaced ({s1.notes_slide.notes_text_frame.text!r})')
    tbl = [sh for sh in s2.shapes if sh.has_table][0].table
    grp = [sh for sh in s2.shapes if sh.shape_type == 6]
    check(tbl.cell(0, 0).text == 'Stoa' and tbl.cell(0, 1).text == 'market', 'table cells are replaced')
    check(len(grp) == 1 and grp[0].shapes[0].text_frame.text == 'Stoa fear', f'text inside a group is replaced and the group kept ({grp and grp[0].shapes[0].text_frame.text!r})')
    check([sh.text_frame.text for sh in s3.shapes if sh.has_text_frame] == ['Stoa'], 'other slides are replaced too')
    errs = [e for e in page.errors if 'CSP' not in e]
    check(not errs, f'no console errors in Find and Replace {errs[:3]}')
    ctx.close()
    if shutil.which('soffice'):
        r = subprocess.run(['soffice', '--headless', '--convert-to', 'pdf', '--outdir', OUT, path], capture_output=True, timeout=120)
        check(os.path.exists(path[:-5] + '.pdf'), f'LibreOffice opens the replaced deck ({r.returncode})')


def pinax_design(browser):
    """Pinax slide backgrounds and transitions, saved as PowerPoint writes them and played in the show."""
    print('--- PowerPoint: backgrounds and transitions ---')
    ctx, page = new_page(browser)
    open_fixture(page, 'features_design.pptx')
    page.locator('.hdr__app', has_text='Pinax').wait_for(timeout=20000)
    page.locator('.px-canvas .px-slide').wait_for(timeout=20000)
    page.wait_for_timeout(800)
    tb = page.locator('.px-toolbar')
    thumbs = page.locator('.px-thumb__btn')

    def slide_bg():
        return page.locator('.px-canvas .px-slide').evaluate('e => getComputedStyle(e).backgroundColor')

    def toast_has(text):
        try:
            page.locator('.toast', has_text=text).first.wait_for(timeout=3000)
            return True
        except Exception:
            return False

    def transition_menu():
        return tb.locator('button[aria-haspopup="menu"]', has_text='Transition:').first

    def pick_transition(label):
        transition_menu().click()
        tb.get_by_role('menuitemradio', name=label, exact=True).click()
        page.wait_for_timeout(200)

    def effect(label):
        tb.get_by_role('button', name='Effect options ▾').click()
        tb.get_by_role('menuitemradio', name=label, exact=True).click()
        page.wait_for_timeout(200)

    tb.get_by_role('button', name='Slide background').click()
    tb.get_by_role('button', name='#C00000').first.click()
    page.wait_for_timeout(200)
    check(slide_bg() == 'rgb(192, 0, 0)', f'a background colour shows on the slide ({slide_bg()})')
    tb.get_by_role('button', name='Background to all').click()
    check(toast_has('Background applied to 3 slides'), 'Background to all says how many slides')
    thumbs.nth(1).click()
    page.wait_for_timeout(300)
    check(slide_bg() == 'rgb(192, 0, 0)', 'other slides get the background')
    tb.get_by_role('button', name='Slide background').click()
    tb.get_by_role('button', name="Layout's").click()
    page.wait_for_timeout(200)
    check(slide_bg() == 'rgb(255, 255, 255)', f"Layout's resets one slide to its layout's background ({slide_bg()})")

    check(tb.get_by_role('button', name='Effect options ▾').is_disabled(), 'Effect options are off without a transition')
    pick_transition('Wipe')
    check('Transition: Wipe' in transition_menu().inner_text(), 'the chosen transition shows on the button')
    thumbs.nth(2).click()
    page.wait_for_timeout(300)
    check('Other (vortex)' in transition_menu().inner_text(), f'a PowerPoint 2010 transition is named and kept ({transition_menu().inner_text()!r})')
    check(tb.get_by_role('button', name='Transition to all').is_disabled(), 'it cannot be copied to other slides')
    thumbs.nth(0).click()
    page.wait_for_timeout(300)
    pick_transition('Push')
    effect('From top')
    effect('Slow')

    # The slideshow plays the transition of the slide it moves to.
    thumbs.nth(1).click()
    page.wait_for_timeout(200)
    page.keyboard.press('Shift+F5')
    page.locator('.px-show').wait_for(timeout=5000)
    page.wait_for_timeout(300)
    page.keyboard.press('ArrowLeft')
    page.wait_for_timeout(100)
    page.keyboard.press('ArrowRight')
    page.wait_for_timeout(150)
    layers = page.locator('.px-show__layer').count()
    kind = page.locator('.px-show__layer[data-transition]').get_attribute('data-transition')
    check(layers == 2 and kind == 'wipe', f'moving forward plays the wipe, with the old slide underneath ({layers}, {kind})')
    page.wait_for_timeout(1200)
    check(page.locator('.px-show__layer').count() == 1, 'the old slide is gone when the transition ends')
    page.keyboard.press('ArrowLeft')
    page.wait_for_timeout(150)
    check(page.locator('.px-show__layer').count() == 1, 'going back shows the slide at once, as PowerPoint does')
    page.keyboard.press('Escape')
    page.wait_for_timeout(300)

    path = save(page, 'design.pptx')
    z = zipfile.ZipFile(path)
    x1, x2, x3 = (z.read(f'ppt/slides/slide{i}.xml').decode() for i in (1, 2, 3))
    check('<p:bg><p:bgPr><a:solidFill><a:srgbClr val="C00000"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>' in x1, 'the background is saved as PowerPoint writes it')
    check('<p:bg>' not in x2 and 'C00000' in x3, "a slide reset to the layout's background has none of its own; the others keep theirs")
    check(re.search(r'<p:transition spd="slow"><p:push dir="d"/></p:transition>', x1) is not None, f'Push from top, slow, is saved ({re.findall(r"<p:transition.*?</p:transition>", x1)})')
    check('<p:wipe dir="l"/>' in x2, 'Wipe from the right is saved')
    check('p14:vortex' in x3 and x3.count('<p:transition') == 2, 'the Vortex transition is kept exactly')
    for x in (x1, x2, x3):
        i_clr, i_tr = x.find('<p:clrMapOvr'), x.find('<p:transition')
        if i_tr >= 0 and i_tr < i_clr:
            check(False, 'the transition comes after the colour mapping')
            break
    else:
        check(True, 'the transition comes after the colour mapping')

    open_fixture_path(page, path)
    page.locator('.px-canvas .px-slide').wait_for(timeout=20000)
    page.wait_for_timeout(600)
    check('Transition: Push' in transition_menu().inner_text() and slide_bg() == 'rgb(192, 0, 0)', 'Pinax reads its own background and transition back')
    errs = [e for e in page.errors if 'CSP' not in e]
    check(not errs, f'no console errors with backgrounds and transitions {errs[:3]}')
    ctx.close()
    if shutil.which('soffice'):
        r = subprocess.run(['soffice', '--headless', '--convert-to', 'pdf', '--outdir', OUT, path], capture_output=True, timeout=120)
        check(os.path.exists(path[:-5] + '.pdf'), f'LibreOffice opens the deck with backgrounds and transitions ({r.returncode})')


def pinax_charts(browser):
    """Charts from PowerPoint shown, edited and inserted, saved with real chart parts and workbooks."""
    print('--- PowerPoint: charts ---')
    from pptx import Presentation
    import io
    import openpyxl
    ctx, page = new_page(browser)
    open_fixture(page, 'features_charts.pptx')
    page.locator('.hdr__app', has_text='Pinax').wait_for(timeout=20000)
    page.locator('.px-canvas .px-slide').wait_for(timeout=20000)
    page.wait_for_timeout(800)
    tb = page.locator('.px-toolbar')
    thumbs = page.locator('.px-thumb__btn')
    canvas = page.locator('.px-canvas')
    dlg = page.locator('dialog.px-chart-editor')

    def parts(name):
        return canvas.locator(f'svg.px-chart [data-part="{name}"]').count()

    def go(i):
        thumbs.nth(i).click()
        page.wait_for_timeout(300)

    # Shown as in the file.
    check(canvas.locator('[data-chart="column"]').count() == 1 and parts('bar') == 6, f'a column chart is drawn with a bar per value ({parts("bar")})')
    check(canvas.locator('svg.px-chart [data-part="title"]').text_content() == 'Sales by region', 'the chart title shows')
    green = canvas.locator('svg.px-chart [data-part="bar"]').nth(1).get_attribute('fill')
    check(green and green.upper() == '#2E8B57', f"a series colour set in the file is used ({green})")
    go(1)
    check(parts('slice') == 3, 'a pie shows a slice per value')
    go(2)
    check(parts('line') == 1 and parts('marker') == 3 and parts('label') == 3, f'a line with an empty cell skips it, with markers and labels ({parts("marker")}, {parts("label")})')
    go(3)
    check(parts('point') == 4, 'a scatter chart shows its points')
    go(4)
    check(canvas.locator('svg.px-chart').count() == 0 and canvas.get_by_text('not editable here').count() == 1, 'a radar chart is kept, marked as not editable')
    canvas.locator('.px-slide [data-top]').last.click()
    page.wait_for_timeout(200)
    check(tb.get_by_role('button', name='Edit data').is_disabled(), 'Edit data is off for a chart Pinax cannot draw')

    # Edit data of a chart from the file: double-click it.
    go(0)
    canvas.locator('[data-chart="column"]').dblclick()
    dlg.wait_for(timeout=3000)
    check(dlg.get_by_label('Kind').is_disabled(), "a chart from the file keeps its kind")
    check(dlg.get_by_label('2023, South').input_value() == '20', 'the editor shows the values')
    dlg.get_by_label('2023, South').fill('22')
    dlg.get_by_role('button', name='Add category').click()
    dlg.get_by_label('Category 4 name').fill('West')
    dlg.get_by_label('2023, West').fill('5')
    dlg.get_by_label('2024, West').fill('1,000')
    dlg.get_by_label('2024, East').fill('abc')
    check('is-bad' in (dlg.get_by_label('2024, East').get_attribute('class') or ''), 'a cell that is not a number is marked')
    dlg.get_by_role('button', name='Apply').click()
    check('not numbers' in dlg.locator('[role=alert]').inner_text(), 'Apply refuses text in a number cell')
    dlg.get_by_label('2024, East').fill('')
    dlg.get_by_role('button', name='Add series').click()
    dlg.get_by_label('Series 3 name').fill('2025')
    dlg.get_by_label('2025, North').fill('-4')
    dlg.get_by_role('button', name='Remove row 2').click()
    dlg.get_by_label('Data labels').check()
    dlg.get_by_role('button', name='Apply').click()
    page.wait_for_timeout(300)
    check(not dlg.is_visible(), 'Apply closes the editor')
    # North, East, West x 3 series, less the emptied East 2024 and the empty East/West of 2025.
    check(parts('bar') == 6 and parts('label') == 6, f'the chart redraws with the new data ({parts("bar")} bars, {parts("label")} labels)')
    page.keyboard.press('Control+z')
    page.wait_for_timeout(300)
    check(parts('bar') == 6 and parts('label') == 0, f'undo brings the old data back ({parts("bar")}, {parts("label")})')
    page.keyboard.press('Control+y')
    page.wait_for_timeout(300)
    check(parts('label') == 6, 'redo applies it again')

    # Cancel leaves the chart alone.
    canvas.locator('[data-chart="column"]').dblclick()
    dlg.wait_for(timeout=3000)
    dlg.get_by_label('Title').fill('Changed')
    page.keyboard.press('Escape')
    page.wait_for_timeout(200)
    check(not dlg.is_visible() and canvas.locator('svg.px-chart [data-part="title"]').text_content() == 'Sales by region', 'Escape cancels the edit')

    # A pie holds one series.
    go(1)
    canvas.locator('[data-chart="pie"]').dblclick()
    dlg.wait_for(timeout=3000)
    check(dlg.get_by_role('button', name='Add series').is_disabled(), 'a pie takes one series')
    check(dlg.locator('[aria-label="Remove series Budget"]').is_disabled(), 'the last series cannot be removed')
    dlg.get_by_label('Title').fill('')
    dlg.get_by_role('button', name='Apply').click()
    page.wait_for_timeout(300)
    check(canvas.locator('svg.px-chart [data-part="title"]').count() == 0, "clearing the title removes it")

    # Insert a new chart, change its kind, and edit it.
    go(2)
    tb.get_by_role('button', name='Chart ▾').click()
    tb.get_by_role('button', name='Column', exact=True).click()
    dlg.wait_for(timeout=3000)
    check(not dlg.get_by_label('Kind').is_disabled(), 'a new chart can change kind')
    dlg.get_by_label('Kind').select_option('bar')
    dlg.get_by_label('Layout').select_option('stacked')
    dlg.get_by_label('Title').fill('Team & budget <2026>')
    dlg.get_by_role('button', name='Apply').click()
    page.wait_for_timeout(300)
    check(canvas.locator('[data-chart="bar"]').count() == 1 and parts('bar') == 12, f'a new stacked bar chart shows the sample data ({parts("bar")})')
    tb.get_by_role('button', name='Chart ▾').click()
    tb.get_by_role('button', name='Line', exact=True).click()
    dlg.wait_for(timeout=3000)
    dlg.get_by_label('Kind').select_option('scatter')
    check(dlg.get_by_label('X value 1').input_value() == '1', 'switching to scatter turns categories into x values')
    dlg.get_by_role('button', name='Cancel').click()
    page.wait_for_timeout(200)
    check(canvas.locator('[data-chart="line"]').count() == 2, 'cancelling a new chart keeps the sample chart')

    path = save(page, 'charts.pptx')
    prs = Presentation(path)
    charts = [[sh.chart for sh in s.shapes if sh.has_chart] for s in prs.slides]
    c = charts[0][0]
    cats = list(c.plots[0].categories)
    vals = [(s.name, list(s.values)) for s in c.plots[0].series]
    check(cats == ['North', 'East', 'West'], f'the edited categories are saved ({cats})')
    check(vals == [('2023', [10.0, 30.0, 5.0]), ('2024', [15.0, None, 1000.0]), ('2025', [-4.0, None, None])], f'the edited values are saved ({vals})')
    check(str(c.plots[0].series[1].format.fill.fore_color.rgb) == '2E8B57', 'the series colour from the file is kept')
    check(c.has_title and c.chart_title.text_frame.text == 'Sales by region', 'the title formatting is kept')
    check(c.plots[0].has_data_labels, 'data labels are saved')
    wb = openpyxl.load_workbook(io.BytesIO(c.part.chart_workbook.xlsx_part.blob))
    rows = list(wb.active.iter_rows(values_only=True))
    check(rows[0] == (None, '2023', '2024', '2025') and rows[3] == ('West', 5, 1000, None), f'the embedded workbook holds the new data ({rows[:4]})')
    pie = charts[1][0]
    check(not pie.has_title, 'the pie title is gone')
    line, bar, line2 = charts[2]
    check(str(bar.chart_type).startswith('BAR_STACKED') and bar.chart_title.text_frame.text == 'Team & budget <2026>', f'the new bar chart is saved ({bar.chart_type})')
    check([list(s.values) for s in bar.plots[0].series][0] == [4.3, 2.5, 3.5, 4.5], 'with its data')
    check(str(line2.chart_type).startswith('LINE'), f'the cancelled new chart is saved as inserted ({line2.chart_type})')
    check(str(charts[4][0].chart_type).startswith('RADAR'), 'the radar chart is kept')
    z = zipfile.ZipFile(path)
    names = z.namelist()
    check('ppt/charts/chart1.xml' not in names and 'ppt/embeddings/Microsoft_Excel_Sheet1.xlsx' not in names, 'the replaced chart part and its workbook are not left behind')
    ct = z.read('[Content_Types].xml').decode()
    check(all(f'/{n}"' in ct for n in names if n.startswith('ppt/charts/chart')), 'every chart part has its content type')

    open_fixture_path(page, path)
    page.locator('.px-canvas .px-slide').wait_for(timeout=20000)
    page.wait_for_timeout(800)
    check(parts('bar') == 6 and parts('label') == 6, 'Pinax reads its own charts back')
    go(2)
    check(canvas.locator('[data-chart]').count() == 3, 'with the inserted ones')
    errs = [e for e in page.errors if 'CSP' not in e]
    check(not errs, f'no console errors with charts {errs[:3]}')
    with page.expect_download(timeout=30000) as dl:
        page.get_by_role('button', name='Download PDF').click()
    pdf = os.path.join(OUT, 'charts_pinax.pdf')
    dl.value.save_as(pdf)
    check(os.path.getsize(pdf) > 5000 and open(pdf, 'rb').read(5) == b'%PDF-', 'the PDF export includes the charts')
    ctx.close()
    if shutil.which('soffice'):
        r = subprocess.run(['soffice', '--headless', '--convert-to', 'pdf', '--outdir', OUT, path], capture_output=True, timeout=120)
        check(os.path.exists(path[:-5] + '.pdf'), f'LibreOffice opens the deck with charts ({r.returncode})')


def pinax_animations(browser):
    """Entrance animations read from PowerPoint, edited, played click by click, and saved."""
    print('--- PowerPoint: animations ---')
    ctx, page = new_page(browser)
    open_fixture(page, 'features_animations.pptx')
    page.locator('.hdr__app', has_text='Pinax').wait_for(timeout=20000)
    page.locator('.px-canvas .px-slide').wait_for(timeout=20000)
    page.wait_for_timeout(800)
    tb = page.locator('.px-toolbar')
    thumbs = page.locator('.px-thumb__btn')
    canvas = page.locator('.px-canvas')

    def badges():
        return canvas.locator('[data-anim-badge]').evaluate_all('es => es.map(e => e.textContent)')

    def pick(text):
        canvas.locator('.px-slide [data-top]', has_text=text).first.click()
        page.wait_for_timeout(150)

    def anim_menu():
        return tb.locator('button[aria-haspopup="menu"]', has_text='Animation:').first

    def options():
        return tb.locator('button[aria-haspopup="menu"]', has_text='Animation options').first

    def choose(menu, label):
        menu.click()
        tb.get_by_role('menuitemradio', name=label, exact=True).click()
        page.wait_for_timeout(200)

    def checked(menu, label):
        menu.click()
        on = tb.get_by_role('menuitemradio', name=label, exact=True).get_attribute('aria-checked') == 'true'
        menu.click()
        return on

    def go(i):
        thumbs.nth(i).click()
        page.wait_for_timeout(300)

    check(badges() == ['1', '1', '2'], f'animation numbers show beside the objects ({badges()})')
    check(anim_menu().is_disabled(), 'the animation menu needs one selected object')
    pick('Alpha')
    check('Animation: Fade' in anim_menu().inner_text(), 'a Fade from PowerPoint is read')
    pick('Beta')
    check('Animation: Fly In' in anim_menu().inner_text() and checked(options(), 'From left') and checked(options(), 'After previous'), 'Fly In from the left, after the previous, is read')
    pick('Gamma')
    check('Animation: Wipe' in anim_menu().inner_text() and checked(options(), 'From top'), 'Wipe from the top is read')

    # The slideshow plays them click by click.
    page.keyboard.press('Escape')
    go(0)
    page.keyboard.press('F5')
    page.locator('.px-show').wait_for(timeout=5000)
    page.wait_for_timeout(300)
    cur = page.locator('.px-show__layer--cur')

    def vis():
        return ''.join(cur.locator('[data-top]').evaluate_all("es => es.map(e => getComputedStyle(e).visibility === 'visible' ? 'v' : 'h')"))

    check(cur.get_attribute('data-steps') == '2' and vis() == 'vhhh', f'animated objects wait for their click ({vis()})')
    page.keyboard.press('ArrowRight')
    page.wait_for_timeout(80)
    running = page.evaluate("document.querySelectorAll('.px-show__layer--cur [data-top]')[2].getAnimations().length")
    check(vis() == 'vvvh' and running == 1, f'a click plays the fade and the fly in after it ({vis()}, {running})')
    page.wait_for_timeout(1300)
    check(page.evaluate("document.getAnimations().length") == 0, 'the effects finish')
    page.keyboard.press('ArrowRight')
    page.wait_for_timeout(80)
    check(vis() == 'vvvv' and cur.get_attribute('data-step') == '2', 'the next click plays the wipe')
    page.keyboard.press('ArrowLeft')
    page.wait_for_timeout(80)
    check(vis() == 'vvvh', 'going back undoes the last click')
    page.keyboard.press('ArrowRight')
    page.keyboard.press('ArrowRight')
    page.wait_for_timeout(300)
    check(page.locator('.px-show__layer--cur').get_attribute('data-step') == '0', 'after the last effect, the next slide comes')
    page.keyboard.press('ArrowLeft')
    page.wait_for_timeout(300)
    check(vis() == 'vvvv', 'going back to a slide shows it fully built')
    page.keyboard.press('Escape')
    page.wait_for_timeout(300)

    # Edit them.
    go(0)
    pick('Gamma')
    choose(anim_menu(), 'Zoom')
    choose(options(), 'With previous')
    check(badges() == ['1', '1', '1'], f'With previous joins the click before ({badges()})')
    choose(options(), 'Slow (2 s)')
    options().click()
    tb.get_by_role('button', name='Move earlier').click()
    page.wait_for_timeout(200)
    pick('Animated')
    choose(anim_menu(), 'Appear')
    check(badges() == ['1', '1', '1', '2'], f'a new effect is added on its own click ({badges()})')
    page.keyboard.press('Control+z')
    page.wait_for_timeout(200)
    check(badges() == ['1', '1', '1'], 'undo removes it')
    page.keyboard.press('Control+y')
    page.wait_for_timeout(200)
    pick('Alpha')
    choose(anim_menu(), 'None')
    check(len(badges()) == 3, f'None removes an effect ({badges()})')
    pick('Gamma')
    choose(options(), 'On click')
    check(badges() == ['1', '1', '2'], f'the numbers follow the new order ({badges()})')

    # A slide with effects Pinax cannot edit keeps them.
    go(1)
    pick('Pulse')
    check(anim_menu().is_disabled() and "can't edit" in (anim_menu().get_attribute('title') or ''), 'animations Pinax cannot edit are locked, with a reason')
    pick('Fades')
    page.keyboard.press('Delete')
    page.wait_for_timeout(200)

    # A slide that starts with an effect plays it as the slide appears.
    go(2)
    pick('One')
    choose(anim_menu(), 'Fly In')
    choose(options(), 'From right')
    choose(options(), 'After previous')
    check(badges() == ['0'], f'an effect that does not wait for a click is number 0 ({badges()})')
    page.keyboard.press('Shift+F5')
    page.locator('.px-show').wait_for(timeout=5000)
    page.wait_for_timeout(100)
    check(page.locator('.px-show__layer--cur').get_attribute('data-step') == '1', 'it plays without a click')
    page.keyboard.press('Escape')
    page.wait_for_timeout(300)

    # Duplicating a slide keeps its animations; deleting an animated object drops its effect.
    thumbs.nth(0).hover()
    page.get_by_role('button', name='Duplicate slide 1').click()
    page.wait_for_timeout(300)
    check(len(badges()) == 3, f'a duplicated slide keeps its animations ({badges()})')
    pick('Beta')
    page.keyboard.press('Delete')
    page.wait_for_timeout(200)
    check(len(badges()) == 2, 'deleting an animated object removes its number')

    path = save(page, 'animations.pptx')
    z = zipfile.ZipFile(path)
    from pptx import Presentation
    prs = Presentation(path)
    # In show order (a duplicate gets a new part name; python-pptx renames parts as it loads, so read the zip).
    rels = dict(re.findall(r'Id="(rId\d+)"[^>]*Target="(slides/[^"]+)"', z.read('ppt/_rels/presentation.xml.rels').decode()))
    rels.update({k: v for v, k in re.findall(r'Target="(slides/[^"]+)"[^>]*Id="(rId\d+)"', z.read('ppt/_rels/presentation.xml.rels').decode())})
    order = re.findall(r'<p:sldId [^>]*r:id="(rId\d+)"', z.read('ppt/presentation.xml').decode())
    x = {i + 1: z.read('ppt/' + rels[r]).decode() for i, r in enumerate(order)}
    ids = [{sh.text_frame.text if sh.has_text_frame else '': str(sh.shape_id) for sh in s.shapes} for s in prs.slides]
    s1 = x[1]
    check('presetID="53"' in s1 and 'presetID="2" presetClass="entr" presetSubtype="8"' in s1, 'Zoom and Fly In are saved with their presets')
    check(f'spid="{ids[0]["Alpha"]}"' not in s1.split('<p:timing')[1], 'a removed effect is gone from the timing')
    check('dur="2000"' in s1, 'the slow speed is saved')
    gamma, beta = s1.find(f'<p:spTgt spid="{ids[0]["Gamma"]}"'), s1.find(f'<p:spTgt spid="{ids[0]["Beta"]}"')
    check(0 < gamma < beta, 'Move earlier changes the order')
    check(s1.count('nodeType="clickEffect"') == 2 and s1.count('nodeType="afterEffect"') == 1, 'how each effect starts is saved')
    s2 = x[2]
    check(f'spid="{ids[0]["Beta"]}"' not in s2.split('<p:timing')[1] and 'presetID="53"' in s2, 'the duplicate keeps its effects, less the one of its deleted object')
    s3 = x[3]
    check('presetClass="emph"' in s3 and 'Fades' not in s3, 'the kept emphasis effect stays; the deleted object is gone')
    kept_ids = {m for m in re.findall(r'<p:cNvPr id="(\d+)"', s3)}
    check(set(re.findall(r'spid="(\d+)"', s3)) <= kept_ids, 'kept timing names only shapes that are still there')
    s4 = x[4]
    check('evt="onBegin"' in s4 and 'presetSubtype="2"' in s4, 'an effect that starts with the slide is saved, from the right')
    for i, xml in x.items():
        if '<p:timing' in xml:
            check(xml.index('<p:timing') > xml.index('<p:clrMapOvr'), f'slide {i}: the timing comes after the colour mapping')
            spids = set(re.findall(r'spid="(\d+)"', xml))
            all_ids = set(re.findall(r'<p:cNvPr id="(\d+)"', xml))
            check(spids <= all_ids, f'slide {i}: every animated shape exists ({spids - all_ids})')

    open_fixture_path(page, path)
    page.locator('.px-canvas .px-slide').wait_for(timeout=20000)
    page.wait_for_timeout(600)
    check(len(badges()) == 3, f'Pinax reads its own animations back ({badges()})')
    pick('Gamma')
    check('Animation: Zoom' in anim_menu().inner_text(), 'with their effects')
    errs = [e for e in page.errors if 'CSP' not in e]
    check(not errs, f'no console errors with animations {errs[:3]}')
    ctx.close()
    if shutil.which('soffice'):
        r = subprocess.run(['soffice', '--headless', '--convert-to', 'pdf', '--outdir', OUT, path], capture_output=True, timeout=120)
        check(os.path.exists(path[:-5] + '.pdf'), f'LibreOffice opens the deck with animations ({r.returncode})')


with sync_playwright() as p:
    browser = p.chromium.launch(args=['--no-sandbox'])
    if wanted('excel-data'):
        excel_data(browser)
    if wanted('excel-rules'):
        excel_rules(browser)
    if wanted('excel-links'):
        excel_links(browser)
    if wanted('word-find'):
        word_find(browser)
    if wanted('pinax-arrange'):
        pinax_arrange(browser)
    if wanted('pinax-tables'):
        pinax_tables(browser)
    if wanted('pinax-find'):
        pinax_find(browser)
    if wanted('pinax-design'):
        pinax_design(browser)
    if wanted('pinax-charts'):
        pinax_charts(browser)
    if wanted('pinax-animations'):
        pinax_animations(browser)
    browser.close()

print()
print(f'{len(failures)} failure(s)')
for f in failures:
    print('  -', f)
sys.exit(1 if failures else 0)
