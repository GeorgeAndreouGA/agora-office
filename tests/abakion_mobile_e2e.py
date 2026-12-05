"""
Abakion (Excel) on phones and tablets.

  python3 tests/abakion_mobile_e2e.py http://127.0.0.1:8090/something/

Runs in Chromium emulating an iPhone 13 (upright and sideways), an iPhone SE, an iPad Pro and a
desktop. Checks: touch devices get Univer's touch workbench (no ribbon, tools button, formula bar
that opens over the keyboard); a finger swipe scrolls the grid and a pinch zooms it instead of
selecting cells; a double tap opens the cell editor and what is typed is saved; Full toolbar /
Touch layout switch the workbench without losing edits or undoing the unsaved state; the compact
header holds the switch in More; nothing scrolls sideways; a desktop with a mouse is unchanged and
is not offered the touch layout, while a narrow desktop window gets it.
Each saved file is re-read with openpyxl.
"""
import base64, os, sys
from playwright.sync_api import sync_playwright

BASE = sys.argv[1] if len(sys.argv) > 1 else 'http://127.0.0.1:8090/something/'
HERE = os.path.dirname(os.path.abspath(__file__))
FIX = os.path.join(HERE, 'fixtures')
OUT = os.path.join(HERE, 'out')
os.makedirs(OUT, exist_ok=True)

failures = []
def check(cond, msg):
    print(('PASS ' if cond else 'FAIL ') + msg)
    if not cond:
        failures.append(msg)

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

TOOLS = '[aria-label="Open sheet tools"]'
EDIT_BTN = 'button[aria-label="Start Editing (Selection into the Editor)"]'
GRID = '.abakion__grid canvas[data-u-comp="render-canvas"]:visible'


def rect(loc):
    return loc.evaluate('e => { const r = e.getBoundingClientRect(); return {x:r.x, y:r.y, w:r.width, h:r.height, r:r.right, b:r.bottom}; }')


def no_sideways_scroll(page):
    return page.evaluate('document.documentElement.scrollWidth <= innerWidth + 1')


def all_values(path):
    from openpyxl import load_workbook
    wb = load_workbook(path)
    return {(ws.title, c.coordinate): c.value for ws in wb.worksheets for row in ws.iter_rows() for c in row if c.value is not None}


with sync_playwright() as p:
    browser = p.chromium.launch(args=['--no-sandbox'])

    def new_page(device=None, **over):
        opts = dict(p.devices[device]) if device else {}
        opts.update(over)
        ctx = browser.new_context(accept_downloads=True, **opts)
        ctx.add_init_script('delete window.showOpenFilePicker; delete window.showSaveFilePicker;')
        page = ctx.new_page()
        page.errors = []
        page.on('console', lambda m: (m.type == 'error') and page.errors.append(m.text))
        page.on('pageerror', lambda e: page.errors.append(str(e)))
        return ctx, page

    def open_fixture(page, name):
        page.goto(BASE, wait_until='networkidle')
        data = base64.b64encode(open(os.path.join(FIX, name), 'rb').read()).decode()
        page.evaluate(DROP_JS, [name, data])
        page.locator(GRID).first.wait_for(timeout=30000)
        page.wait_for_timeout(2500)

    def grid_box(page):
        # The main grid canvas is the largest one.
        boxes = [rect(page.locator(GRID).nth(i)) for i in range(page.locator(GRID).count())]
        return max(boxes, key=lambda b: b['w'] * b['h'])

    def grid_pixels(page):
        b = grid_box(page)
        return page.screenshot(clip={'x': b['x'], 'y': b['y'] + 30, 'width': min(b['w'], 300), 'height': 200})

    def touch(cdp, kind, points):
        cdp.send('Input.dispatchTouchEvent', {'type': kind, 'touchPoints': [{'x': x, 'y': y, 'id': i} for i, (x, y) in enumerate(points)]})

    def swipe(page, cdp, x0, y0, x1, y1, steps=12):
        touch(cdp, 'touchStart', [(x0, y0)])
        for i in range(1, steps + 1):
            touch(cdp, 'touchMove', [(x0 + (x1 - x0) * i / steps, y0 + (y1 - y0) * i / steps)])
            page.wait_for_timeout(16)
        touch(cdp, 'touchEnd', [])
        page.wait_for_timeout(800)

    def pinch(page, cdp, cx, cy, d0, d1, steps=12):
        touch(cdp, 'touchStart', [(cx - d0, cy), (cx + d0, cy)])
        for i in range(1, steps + 1):
            d = d0 + (d1 - d0) * i / steps
            touch(cdp, 'touchMove', [(cx - d, cy), (cx + d, cy)])
            page.wait_for_timeout(16)
        touch(cdp, 'touchEnd', [])
        page.wait_for_timeout(800)

    def save(page, name):
        with page.expect_download(timeout=30000) as dl:
            page.get_by_role('button', name='Save', exact=True).click()
        path = os.path.join(OUT, name)
        dl.value.save_as(path)
        page.wait_for_timeout(300)
        return path

    def more(page):
        page.get_by_role('button', name='More Abakion actions').click()
        page.locator('.hdr__more-panel').wait_for(state='visible', timeout=3000)
        return page.locator('.hdr__more-panel')

    # ---------- a phone ----------
    ctx, page = new_page('iPhone 13')
    open_fixture(page, 'sample.xlsx')
    cdp = ctx.new_cdp_session(page)
    check(page.locator(TOOLS).count() == 1, 'phone: the touch workbench is used (sheet tools button)')
    check(page.get_by_role('tab', name='Formulas').count() == 0 and page.get_by_text('Formulas', exact=True).count() == 0,
          'phone: no desktop ribbon')
    check('hdr--compact' in (page.locator('header.hdr').get_attribute('class') or ''), 'phone: compact editor header')
    check(no_sideways_scroll(page), 'phone: nothing scrolls sideways')
    g = grid_box(page)
    check(g['r'] <= 391 and g['w'] > 300, f"phone: the grid fills the width ({g['w']:.0f}px)")
    tools = rect(page.locator(TOOLS))
    check(tools['w'] >= 44 and tools['h'] >= 44, 'phone: the tools button is finger-sized')

    # A swipe scrolls the grid (the desktop grid would draw a selection instead).
    before = grid_pixels(page)
    swipe(page, cdp, g['x'] + 200, g['y'] + 400, g['x'] + 200, g['y'] + 100)
    check(grid_pixels(page) != before, 'phone: a finger swipe up scrolls the grid')
    swipe(page, cdp, g['x'] + 200, g['y'] + 100, g['x'] + 200, g['y'] + 600)
    swipe(page, cdp, g['x'] + 200, g['y'] + 100, g['x'] + 200, g['y'] + 600)
    check(page.locator('.hdr__pill--dirty').count() == 0, 'phone: scrolling is not an edit')

    # A pinch zooms.
    before = grid_pixels(page)
    pinch(page, cdp, g['x'] + 190, g['y'] + 250, 40, 140)
    check(grid_pixels(page) != before, 'phone: a pinch zooms the grid')
    pinch(page, cdp, g['x'] + 190, g['y'] + 250, 140, 40)
    check(page.locator('.hdr__pill--dirty').count() == 0, 'phone: zooming is not an edit')

    # Double tap an empty cell well below the data, type, confirm.
    x, y = g['x'] + 130, g['y'] + g['h'] - 160
    page.touchscreen.tap(x, y)
    page.wait_for_timeout(120)
    page.touchscreen.tap(x, y)
    page.wait_for_timeout(700)
    active = page.evaluate("document.activeElement && (document.activeElement.isContentEditable || document.activeElement.getAttribute('contenteditable') === 'true')")
    check(active, 'phone: a double tap opens the cell editor (focus in a text field, so the keyboard opens)')
    page.keyboard.type('PHONE-CELL')
    page.keyboard.press('Enter')
    page.wait_for_timeout(800)
    check(page.locator('.hdr__pill--dirty').count() == 1, 'phone: typing in a cell marks the workbook unsaved')
    # A single tap does not open the editor.
    page.touchscreen.tap(x, y - 60)
    page.wait_for_timeout(600)
    check(not page.evaluate("!!document.activeElement && document.activeElement.isContentEditable"), 'phone: a single tap only selects')

    # Save from the compact header.
    path = save(page, 'abakion_phone.xlsx')
    vals = all_values(path)
    check('PHONE-CELL' in vals.values(), f'phone: the saved workbook has the typed cell ({[k for k, v in vals.items() if v == "PHONE-CELL"]})')
    check(vals.get(('Sheet1', 'A1')) is not None or len(vals) > 3, 'phone: the original data is still in the saved file')

    # Switching to the full toolbar keeps edits, and switching back too.
    page.touchscreen.tap(x, y + 40)
    page.wait_for_timeout(120)
    page.touchscreen.tap(x, y + 40)
    page.wait_for_timeout(700)
    page.keyboard.type('BEFORE-SWITCH')
    page.keyboard.press('Enter')
    page.wait_for_timeout(600)
    panel = more(page)
    names = panel.get_by_role('button').all_inner_texts()
    check(any('Full toolbar' in n for n in names) and any('Export CSV' in n for n in names), f'phone: More holds Full toolbar and Export CSV {names}')
    pr = rect(panel)
    check(pr['x'] >= 0 and pr['r'] <= 391, 'phone: the More panel fits the screen')
    panel.get_by_role('button', name='Full toolbar').click()
    page.wait_for_timeout(3000)
    check(page.locator(TOOLS).count() == 0 and page.get_by_text('Formulas', exact=True).count() >= 1, 'switch: Full toolbar shows the desktop ribbon')
    check(page.locator('.hdr__pill--dirty').count() == 1, 'switch: the workbook is still marked unsaved')
    more(page).get_by_role('button', name='Touch layout').click()
    page.wait_for_timeout(3000)
    check(page.locator(TOOLS).count() == 1, 'switch: Touch layout brings the touch workbench back')
    path = save(page, 'abakion_switched.xlsx')
    vals = all_values(path)
    check('BEFORE-SWITCH' in vals.values() and 'PHONE-CELL' in vals.values(), 'switch: edits made before switching are saved')
    page.screenshot(path=os.path.join(OUT, 'abakion_phone.png'))
    errs = [e for e in page.errors if 'CSP-VIOLATION' not in e]
    check(not errs, f'phone: no console errors {errs[:3]}')
    ctx.close()

    # ---------- the narrowest phone ----------
    ctx, page = new_page('iPhone SE')
    open_fixture(page, 'features_cf_dv.xlsx')
    check(page.locator(TOOLS).count() == 1, 'iPhone SE: touch workbench')
    check(no_sideways_scroll(page), 'iPhone SE: nothing scrolls sideways')
    save_btn = rect(page.get_by_role('button', name='Save', exact=True))
    check(save_btn['r'] <= 320, 'iPhone SE: Save stays on screen')
    page.locator(TOOLS).click()
    page.wait_for_timeout(800)
    check(page.get_by_text('Insert', exact=True).first.is_visible(), 'iPhone SE: the sheet tools panel opens')
    ctx.close()

    # ---------- a phone held sideways ----------
    ctx, page = new_page('iPhone 13 landscape')
    open_fixture(page, 'features_filter.xlsx')
    check(page.locator(TOOLS).count() == 1, 'landscape phone: still the touch workbench')
    check(no_sideways_scroll(page), 'landscape phone: nothing scrolls sideways')
    g = grid_box(page)
    check(g['h'] >= 150, f"landscape phone: the grid keeps usable height ({g['h']:.0f}px)")
    ctx.close()

    # ---------- a tablet ----------
    ctx, page = new_page('iPad Pro 11')
    open_fixture(page, 'features_filter.xlsx')
    check(page.locator(TOOLS).count() == 1, 'tablet: touch workbench (no mouse attached)')
    check(page.get_by_role('button', name='Full toolbar').is_visible(), 'tablet: Full toolbar is offered on the header')
    check(no_sideways_scroll(page), 'tablet: nothing scrolls sideways')
    path = save(page, 'abakion_tablet.xlsx')
    check(len(all_values(path)) > 0, 'tablet: Save writes the workbook')
    ctx.close()

    # ---------- desktop is unchanged ----------
    ctx, page = new_page(viewport={'width': 1440, 'height': 900})
    open_fixture(page, 'sample.xlsx')
    check(page.locator(TOOLS).count() == 0, 'desktop: the desktop workbench')
    check(page.get_by_text('Formulas', exact=True).count() >= 1, 'desktop: the ribbon is shown')
    check(page.get_by_role('button', name='Touch layout').count() == 0, 'desktop with a mouse: no Touch layout button')
    check(page.get_by_role('button', name='Export CSV').is_visible(), 'desktop: Export CSV on the header as before')
    ctx.close()

    # ---------- a narrow desktop window ----------
    ctx, page = new_page(viewport={'width': 480, 'height': 800})
    open_fixture(page, 'sample.xlsx')
    check(page.locator(TOOLS).count() == 1, 'narrow window: the touch workbench, the ribbon would not fit')
    check(any('Full toolbar' in n for n in more(page).get_by_role('button').all_inner_texts()), 'narrow window: Full toolbar is offered')
    ctx.close()

    browser.close()

print()
print(f'{len(failures)} failure(s)' if failures else 'ALL ABAKION MOBILE CHECKS PASSED')
sys.exit(1 if failures else 0)
