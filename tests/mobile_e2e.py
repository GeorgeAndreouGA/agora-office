"""
Phones and tablets: the shared mobile layout and Papyros (Word) on a touch screen.

  python3 tests/mobile_e2e.py http://127.0.0.1:8090/something/

Runs in Chromium emulating an iPhone 13 (390x844, touch), the same phone held sideways, an
iPhone SE (the narrowest common phone) and an iPad. Checks: nothing scrolls sideways, the editor
header is one row with a More menu that holds every other action (and closes on Escape, a tap
outside, or after an action), the Word page shrinks to the screen width, a finger can tap into the
page and type, Save works from the phone header, Find and Replace and Word count fit the screen,
text fields are big enough that iOS does not zoom on focus, and resizing to a desktop width
brings the full header back.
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

def drop(page, name):
    data = base64.b64encode(open(os.path.join(FIX, name), 'rb').read()).decode()
    page.evaluate(DROP_JS, [name, data])

def no_sideways_scroll(page):
    return page.evaluate('document.documentElement.scrollWidth <= innerWidth + 1')

def rect(loc):
    return loc.evaluate('e => { const r = e.getBoundingClientRect(); return {x:r.x, y:r.y, w:r.width, h:r.height, r:r.right, b:r.bottom}; }')

def tap_center(page, loc):
    r = rect(loc)
    page.touchscreen.tap(r['x'] + r['w'] / 2, r['y'] + r['h'] / 2)

with sync_playwright() as p:
    browser = p.chromium.launch(args=['--no-sandbox'])

    def new_page(device, disable_fsa=True, **over):
        opts = dict(p.devices[device])
        opts.update(over)
        ctx = browser.new_context(accept_downloads=True, **opts)
        if disable_fsa:
            # Phones have no File System Access API: Save downloads a copy.
            ctx.add_init_script('delete window.showOpenFilePicker; delete window.showSaveFilePicker;')
        page = ctx.new_page()
        page.errors = []
        page.on('console', lambda m: (m.type == 'error') and page.errors.append(m.text))
        page.on('pageerror', lambda e: page.errors.append(str(e)))
        return ctx, page

    def open_new_doc(page):
        page.goto(BASE, wait_until='networkidle')
        page.get_by_role('button', name='New document').click()
        page.locator('.hdr__app', has_text='Papyros').wait_for(timeout=20000)
        page.locator('.docx-page').first.wait_for(timeout=20000)
        page.wait_for_timeout(1500)

    # ---------- viewport and hub ----------
    ctx, page = new_page('iPhone 13')
    page.goto(BASE, wait_until='networkidle')
    meta = page.get_attribute('meta[name=viewport]', 'content')
    check('width=device-width' in meta and 'viewport-fit=cover' in meta, f'viewport meta fits the device and the notch ({meta})')
    check('user-scalable=no' not in meta and 'maximum-scale' not in meta, 'pinch zoom is not disabled (accessibility)')
    check(no_sideways_scroll(page), 'hub: nothing scrolls sideways on a phone')
    cards = page.locator('.card')
    check(cards.count() == 3 and all(rect(cards.nth(i))['r'] <= 391 for i in range(3)), 'hub: the three app cards fit the phone width')
    small = page.evaluate("""() => [...document.querySelectorAll('.hub button')].filter(b => b.offsetParent && b.getBoundingClientRect().height < 44).map(b => b.textContent)""")
    check(not small, f'hub: every button is at least 44px tall on a phone {small}')
    ctx.close()

    # ---------- Papyros on a phone ----------
    ctx, page = new_page('iPhone 13')
    open_new_doc(page)
    hdr = page.locator('header.hdr')
    check('hdr--compact' in (hdr.get_attribute('class') or ''), 'phone: the editor header uses the compact layout')
    check(rect(hdr)['h'] <= 64, f"phone: the header is a single row ({rect(hdr)['h']:.0f}px tall)")
    check(no_sideways_scroll(page), 'phone: nothing scrolls sideways in Papyros')
    check(page.get_by_role('button', name='Save', exact=True).is_visible(), 'phone: Save stays on the header')
    more = page.get_by_role('button', name='More Papyros actions')
    check(more.is_visible() and rect(more)['w'] >= 44 and rect(more)['h'] >= 44, 'phone: a More button, at least 44x44')
    for name in ['Find & Replace', 'Word count', 'Delete page', 'Print', 'Download PDF', 'Save as…']:
        check(not page.get_by_role('button', name=name, exact=True).is_visible(), f'phone: "{name}" is tucked into More')
    check(page.locator('header.hdr .hdr__autosave:visible, header.hdr .hdr__chip-btn:visible').count() == 0, 'phone: the autosave status is tucked into More')
    check(page.get_by_text('No changes').count() == 1, 'phone: the save status is still there for screen readers')

    # The page is shrunk to the screen instead of scrolling sideways.
    pg = page.locator('.docx-page').first
    if pg.count():
        r = rect(pg)
        check(r['x'] >= -1 and r['r'] <= 391, f"phone: the Word page fits the screen width ({r['x']:.0f}..{r['r']:.0f})")
    else:
        check(False, 'phone: found the Word page element')
    check(page.locator('.docx-editor [class*=ruler i]').filter(has=page.locator('*')).count() == 0 or
          not page.locator('.docx-editor [class*=ruler i]').first.is_visible(), 'phone: the rulers are hidden to save space')

    # More menu: opens, focuses its first action, closes on Escape and returns focus.
    tap_center(page, more)
    panel = page.locator('.hdr__more-panel')
    panel.wait_for(state='visible', timeout=3000)
    check(more.get_attribute('aria-expanded') == 'true', 'More: aria-expanded is true when open')
    names = panel.get_by_role('button').all_inner_texts()
    for name in ['¶', 'Find & Replace', 'Word count', 'Delete page', 'Print', 'Download PDF', 'Save as…']:
        check(any(name in n for n in names), f'More holds "{name}"')
    check(panel.locator('.hdr__autosave, .hdr__chip-btn').count() >= 1, 'More shows the autosave status')
    pr = rect(panel)
    check(pr['x'] >= 0 and pr['r'] <= 391 and pr['b'] <= 845, f'More panel fits on screen ({pr})')
    small = panel.evaluate("p => [...p.querySelectorAll('button')].filter(b => b.getBoundingClientRect().height < 44).map(b => b.textContent)")
    check(not small, f'More: every action is at least 44px tall {small}')
    check(page.evaluate("document.activeElement?.closest('.hdr__more-panel') !== null"), 'More: focus moves into the menu')
    page.keyboard.press('Escape')
    page.wait_for_timeout(200)
    check(not panel.is_visible(), 'More: Escape closes it')
    check(page.evaluate("document.activeElement?.classList.contains('hdr__more-btn')"), 'More: focus returns to the More button')

    # A tap outside closes it, and does not leak into the page.
    tap_center(page, more)
    panel.wait_for(state='visible')
    page.touchscreen.tap(200, 600)
    page.wait_for_timeout(200)
    check(not panel.is_visible(), 'More: a tap outside closes it')
    # Tapping More twice toggles.
    tap_center(page, more)
    panel.wait_for(state='visible')
    tap_center(page, more)
    page.wait_for_timeout(200)
    check(not panel.is_visible(), 'More: tapping the button again closes it')

    # An action runs and closes the menu: Find and Replace, which must fit the phone.
    tap_center(page, more)
    tap_center(page, panel.get_by_role('button', name='Find & Replace'))
    fr = page.locator('.find-replace')
    fr.wait_for(timeout=5000)
    check(not panel.is_visible(), 'More: running an action closes the menu')
    r = rect(fr)
    check(r['x'] >= 0 and r['r'] <= 390, f"Find and Replace fits the phone width ({r['x']:.0f}..{r['r']:.0f})")
    fs = fr.get_by_label('Find what').evaluate('e => parseFloat(getComputedStyle(e).fontSize)')
    check(fs >= 16, f'Find what is at least 16px, so iOS does not zoom in on focus ({fs}px)')
    fr.get_by_role('button', name='Close').first.click()
    page.wait_for_timeout(200)

    # Word count from the menu opens a dialog that fits the screen.
    tap_center(page, more)
    tap_center(page, panel.get_by_role('button', name='Word count'))
    wc = page.locator('dialog.confirm[open]')
    wc.wait_for(timeout=10000)
    r = rect(wc)
    check(r['x'] >= 0 and r['r'] <= 390, f"Word count fits the phone width ({r['x']:.0f}..{r['r']:.0f})")
    page.keyboard.press('Escape')
    page.wait_for_timeout(200)

    # A finger taps into the page and types; Save on the phone header writes the file.
    tap_center(page, page.locator('.docx-page-content').first)
    page.wait_for_timeout(300)
    page.keyboard.type('PHONE-TYPED text')
    page.wait_for_timeout(800)
    check(page.locator('.hdr__pill--dirty').count() == 1, 'phone: typing after a tap marks the document unsaved')
    check(page.locator('.hdr--compact .hdr__pill--dirty .hdr__dot').is_visible(), 'phone: the unsaved dot shows on the compact header')
    with page.expect_download(timeout=20000) as dl:
        tap_center(page, page.get_by_role('button', name='Save', exact=True))
    path = os.path.join(OUT, 'mobile_saved.docx')
    dl.value.save_as(path)
    from docx import Document
    text = '\n'.join(par.text for par in Document(path).paragraphs)
    check('PHONE-TYPED text' in text, 'phone: the saved .docx has the typed text')
    page.wait_for_timeout(400)
    check(page.locator('.hdr__pill--dirty').count() == 0, 'phone: the unsaved dot clears after Save')
    page.screenshot(path=os.path.join(OUT, 'mobile_papyros.png'))

    # Growing to a desktop width brings the full header back, and an open menu goes with it.
    tap_center(page, more)
    panel.wait_for(state='visible')
    page.set_viewport_size({'width': 1280, 'height': 800})
    page.wait_for_timeout(500)
    check('hdr--compact' not in (hdr.get_attribute('class') or ''), 'wide: the header leaves the compact layout')
    check(page.locator('.hdr__more').count() == 0, 'wide: no More menu')
    for name in ['Find & Replace', 'Word count', 'Print', 'Download PDF', 'Save as…']:
        check(page.get_by_role('button', name=name, exact=True).is_visible(), f'wide: "{name}" is back on the header')
    page.set_viewport_size({'width': 390, 'height': 844})
    page.wait_for_timeout(500)
    check(page.locator('.hdr__more-panel').is_hidden(), 'back to phone: the More menu starts closed')
    errs = [e for e in page.errors if 'CSP-VIOLATION' not in e]
    check(not [e for e in errs if 'Uncaught' in e or 'TypeError' in e], f'phone: no script errors {errs[:3]}')
    ctx.close()

    # ---------- the narrowest phone, with a long file name ----------
    ctx, page = new_page('iPhone SE')
    page.goto(BASE, wait_until='networkidle')
    drop(page, 'long.docx')
    page.locator('.docx-page').first.wait_for(timeout=20000)
    check(page.locator('.hdr__app').is_hidden(), 'iPhone SE: the app name gives way to the file name')
    page.wait_for_timeout(3000)
    hdr = page.locator('header.hdr')
    check(rect(hdr)['h'] <= 64, f"iPhone SE: the header is still one row ({rect(hdr)['h']:.0f}px)")
    check(no_sideways_scroll(page), 'iPhone SE: nothing scrolls sideways')
    save = page.get_by_role('button', name='Save', exact=True)
    more = page.get_by_role('button', name='More Papyros actions')
    check(rect(save)['r'] <= 320 and rect(more)['r'] <= 320, 'iPhone SE: Save and More stay on screen')
    f = page.locator('.hdr__file')
    check(f.evaluate('e => e.scrollWidth > e.clientWidth') or rect(f)['r'] <= rect(save)['x'], 'iPhone SE: a long file name is cut short, not pushed off screen')
    ctx.close()

    # ---------- a phone held sideways: wide but short, still compact ----------
    ctx, page = new_page('iPhone 13 landscape')
    open_new_doc(page)
    check('hdr--compact' in (page.locator('header.hdr').get_attribute('class') or ''), 'landscape phone: compact header (little height)')
    check(no_sideways_scroll(page), 'landscape phone: nothing scrolls sideways')
    ctx.close()

    # ---------- a tablet: full header, wraps without scrolling sideways ----------
    ctx, page = new_page('iPad (gen 7)')
    open_new_doc(page)
    check('hdr--compact' not in (page.locator('header.hdr').get_attribute('class') or ''), 'tablet: full header')
    check(no_sideways_scroll(page), 'tablet: nothing scrolls sideways')
    small = page.evaluate("""() => [...document.querySelectorAll('header.hdr button')].filter(b => b.offsetParent && b.getBoundingClientRect().height < 40).map(b => b.textContent)""")
    check(not small, f'tablet: header buttons are touch-sized {small}')
    page.screenshot(path=os.path.join(OUT, 'mobile_papyros_tablet.png'))
    ctx.close()

    # ---------- desktop is unchanged ----------
    ctx, page = new_page('Desktop Chrome', viewport={'width': 1440, 'height': 900})
    open_new_doc(page)
    check(page.locator('.hdr__more').count() == 0, 'desktop: no More menu')
    check(page.get_by_role('button', name='Download PDF').is_visible(), 'desktop: actions on the header as before')
    ruler = page.locator('.docx-editor [class*=ruler i]')
    check(ruler.count() > 0 and ruler.first.is_visible(), 'desktop: the rulers are still shown')
    ctx.close()

    browser.close()

print()
print(f'{len(failures)} failure(s)' if failures else 'ALL MOBILE CHECKS PASSED')
sys.exit(1 if failures else 0)
