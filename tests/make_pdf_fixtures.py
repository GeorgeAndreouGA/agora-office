"""
PDF files for tests/pdf_import_e2e.py (Papyros "PDF to Word"). They are written by hand with the
standard library only, so every line, font and picture sits exactly where the test expects it.

  python3 tests/make_pdf_fixtures.py

  pdf_report.pdf   3 pages: a title, headings at two more sizes, wrapped paragraphs with bold and
                   italic words, a numbered and a bulleted list, a picture, a paragraph that runs
                   over a page break, label/value rows, a running header and "Page N of 3" footers.
  pdf_columns.pdf  one page in two columns under a full-width title.
  pdf_scan.pdf     two pages that are only pictures (a scan): there is no text to convert.
  pdf_locked.pdf   opens only with a password ("harbour"): RC4 128-bit, the PDF 1.4 security handler.

The fonts are the standard PDF fonts (Times, Helvetica), not embedded, with their Adobe widths
written into the file, so every reader measures the lines the same way.
"""
import hashlib, itertools, os, struct, zlib

HERE = os.path.dirname(os.path.abspath(__file__))
FIX = os.path.join(HERE, 'fixtures')
os.makedirs(FIX, exist_ok=True)

PAGE_W, PAGE_H = 595, 842  # A4 in points
LEFT, RIGHT, TOP, BOTTOM = 72, 523, 72, 762

# Adobe core-font advance widths (1/1000 em) for ' ' to '~', then the bullet and the en dash.
WIDTHS = {
    'Times-Roman': '250 333 408 500 500 833 778 333 333 333 500 564 250 333 250 278 500 500 500 500 500 500 500 500 500 500 278 278 564 564 564 444 921 722 667 667 722 611 556 722 722 333 389 722 611 889 722 722 556 722 667 556 611 722 722 944 722 722 611 333 278 333 469 500 333 444 500 444 500 444 333 500 500 278 278 500 278 778 500 500 500 500 333 389 278 500 500 722 500 500 444 480 200 480 541 350 500',
    'Times-Bold': '250 333 555 500 500 1000 833 333 333 333 500 570 250 333 250 278 500 500 500 500 500 500 500 500 500 500 333 333 570 570 570 500 930 722 667 722 722 667 611 778 778 389 500 778 667 944 722 778 611 778 722 556 667 722 722 1000 722 722 667 333 278 333 581 500 333 500 556 444 556 444 333 500 556 278 333 556 278 833 556 500 556 556 444 389 333 556 500 722 500 500 444 394 220 394 520 350 500',
    'Times-Italic': '250 333 420 500 500 833 778 333 333 333 500 675 250 333 250 278 500 500 500 500 500 500 500 500 500 500 333 333 675 675 675 500 920 611 611 667 722 611 611 722 722 333 444 667 556 833 667 722 611 722 611 500 556 722 611 833 611 556 556 389 278 389 422 500 333 500 500 444 500 444 278 500 500 278 278 444 278 722 500 500 500 500 389 389 278 500 444 667 444 444 389 400 275 400 541 350 500',
    'Helvetica-Bold': '278 333 474 556 556 889 722 278 333 333 389 584 278 333 278 278 556 556 556 556 556 556 556 556 556 556 333 333 584 584 584 611 975 722 722 722 722 667 611 778 722 278 556 722 611 833 722 778 667 778 722 667 611 722 667 944 667 667 611 333 278 333 584 556 278 556 611 556 611 556 333 611 611 278 278 556 278 889 611 611 611 611 389 556 333 611 556 778 556 556 500 389 280 389 584 350 556',
}
WIDTHS = {k: [int(n) for n in v.split()] for k, v in WIDTHS.items()}
FONT_RES = {'Times-Roman': b'TR', 'Times-Bold': b'TB', 'Times-Italic': b'TI', 'Helvetica-Bold': b'HB'}
TR, TB, TI, HB = 'Times-Roman', 'Times-Bold', 'Times-Italic', 'Helvetica-Bold'


def encode(text):
    # WinAnsi: the bullet is 0x95 and the en dash 0x96.
    return text.encode('cp1252')


def advance(code, font):
    if 32 <= code <= 126:
        return WIDTHS[font][code - 32]
    return WIDTHS[font][{0x95: 95, 0x96: 96}[code]]


def width(text, font, size):
    return sum(advance(c, font) for c in encode(text)) * size / 1000


def pdf_string(text):
    raw = encode(text).replace(b'\\', b'\\\\').replace(b'(', b'\\(').replace(b')', b'\\)')
    return b'(' + raw + b')'


# ------------------------------------------------------------------------------ pages and flow

class Page:
    def __init__(self):
        self.head, self.body, self.foot = [], [], []
        self.images = {}

    def text(self, x, baseline, text, font, size, part='body'):
        """Draw text with its baseline `baseline` points below the top of the page."""
        op = b'BT /%s %g Tf %.2f %.2f Td %s Tj ET' % (FONT_RES[font], size, x, PAGE_H - baseline, pdf_string(text))
        getattr(self, part).append(op)

    def image(self, name, image, x, top, w, h):
        self.images[name] = image
        self.body.append(b'q %.2f 0 0 %.2f %.2f %.2f cm /%s Do Q' % (w, h, x, PAGE_H - top - h, name.encode()))

    def content(self):
        return b'\n'.join(self.head + self.body + self.foot)


def words_of(runs):
    """[(text, font)] to words, each word a list of (fragment, font): a word may change font."""
    words = [[]]
    for text, font in runs:
        for i, part in enumerate(text.split(' ')):
            if i:
                words.append([])
            if part:
                words[-1].append((part, font))
    return [w for w in words if w]


def wrap(runs, size, x0, x1):
    """Fill lines greedily, the way a word processor does: a word that does not fit starts a line."""
    lines, line, used = [], [], 0.0
    for word in words_of(runs):
        w = sum(width(t, f, size) for t, f in word)
        space = width(' ', word[0][1], size) if line else 0
        if line and x0 + used + space + w > x1:
            lines.append(line)
            line, used, space = [], 0.0, 0
        line.append(word)
        used += space + w
    if line:
        lines.append(line)
    return lines


def draw_line(page, words, x, baseline, size):
    """One Tj per stretch of the same font, spaces inside it, as PDF writers do."""
    segments = []
    for i, word in enumerate(words):
        for k, (t, f) in enumerate(word):
            if i and not k:
                if segments and segments[-1][1] == f:
                    segments[-1][0] += ' '
                else:
                    segments.append([' ', f])
            if segments and segments[-1][1] == f:
                segments[-1][0] += t
            else:
                segments.append([t, f])
    for t, f in segments:
        page.text(x, baseline, t, f, size)
        x += width(t, f, size)


class Flow:
    def __init__(self, x0=LEFT, x1=RIGHT):
        self.pages = [Page()]
        self.y = TOP  # baseline of the last line drawn
        self.x0, self.x1 = x0, x1
        self.spans = {}

    @property
    def page(self):
        return self.pages[-1]

    def next_line(self, leading):
        if self.y + leading > BOTTOM:
            self.pages.append(Page())
            self.y = TOP
        self.y += leading
        return self.y

    def space(self, points):
        if self.y > TOP:
            self.y += points

    def heading(self, text, size, before=18, after=6):
        self.space(before)
        if self.y + 3 * size + 28 > BOTTOM:  # keep a heading with what follows it
            self.pages.append(Page())
            self.y = TOP
        self.page.text(self.x0, self.next_line(size * 1.2), text, HB, size)
        self.y += after

    def paragraph(self, runs, size=11, leading=14, after=8, tag=None, x0=None):
        x0 = self.x0 if x0 is None else x0
        pages = set()
        for words in wrap(runs, size, x0, self.x1):
            baseline = self.next_line(leading)
            pages.add(len(self.pages))
            draw_line(self.page, words, x0, baseline, size)
        if tag:
            self.spans[tag] = sorted(pages)
        self.y += after

    def item(self, marker, runs, size=11, leading=14, after=3, marker_x=LEFT, text_x=LEFT + 18):
        for i, words in enumerate(wrap(runs, size, text_x, self.x1)):
            baseline = self.next_line(leading)
            if not i:
                self.page.text(marker_x, baseline, marker, TR, size)
            draw_line(self.page, words, text_x, baseline, size)
        self.y += after

    def row(self, label, value, size=11, leading=14, value_x=360):
        baseline = self.next_line(leading)
        self.page.text(self.x0, baseline, label, TR, size)
        self.page.text(value_x, baseline, value, TR, size)

    def picture(self, name, image, w, h):
        if self.y + h + 12 > BOTTOM:
            self.pages.append(Page())
            self.y = TOP
        top = self.y + 10
        self.page.image(name, image, (PAGE_W - w) / 2, top, w, h)
        self.y = top + h + 4


# ------------------------------------------------------------------------------------- images

def harbour_image(w=96, h=64):
    """A small picture: sky, sea and a boat, as raw RGB."""
    rows = bytearray()
    for y in range(h):
        for x in range(w):
            if 40 <= x <= 62 and 30 <= y <= 38 - (x - 40) // 12:
                px = (164, 71, 42)
            elif y < 32:
                px = (120 + y * 3, 170 + y * 2, 230)
            else:
                px = (30, 90 + (x + y) % 7 * 4, 140)
            rows += bytes(px)
    return {'w': w, 'h': h, 'cs': b'/DeviceRGB', 'data': bytes(rows)}


def scan_image(seed, w=300, h=424):
    """A grey page with dark bars where the lines of text were: what a scanner makes."""
    rows = bytearray()
    for y in range(h):
        line = (y - 40) // 12
        ink = 40 <= y < h - 40 and (y - 40) % 12 < 6
        end = w - 40 - ((line * 37 + seed * 11) % 90)
        for x in range(w):
            rows.append(40 if ink and 36 <= x < end else 236)
    return {'w': w, 'h': h, 'cs': b'/DeviceGray', 'data': bytes(rows)}


# ------------------------------------------------------------------------------------ writing

PAD = bytes.fromhex('28BF4E5E4E758A4164004E56FFFA01082E2E00B6D0683E802F0CA9FE6453697A')


def rc4(key, data):
    s = list(range(256))
    j = 0
    for i in range(256):
        j = (j + s[i] + key[i % len(key)]) & 255
        s[i], s[j] = s[j], s[i]
    out = bytearray()
    i = j = 0
    for b in data:
        i = (i + 1) & 255
        j = (j + s[i]) & 255
        s[i], s[j] = s[j], s[i]
        out.append(b ^ s[(s[i] + s[j]) & 255])
    return bytes(out)


def padded(password):
    return (password.encode('latin-1') + PAD)[:32]


class Security:
    """Standard security handler, revision 3, 128-bit RC4 (PDF 1.4)."""

    P = -1028  # print and copy allowed, changes not

    def __init__(self, user, owner, file_id):
        h = hashlib.md5(padded(owner)).digest()
        for _ in range(50):
            h = hashlib.md5(h).digest()
        o = rc4(h[:16], padded(user))
        for i in range(1, 20):
            o = rc4(bytes(k ^ i for k in h[:16]), o)
        self.o = o
        h = hashlib.md5(padded(user) + o + struct.pack('<i', self.P) + file_id).digest()
        for _ in range(50):
            h = hashlib.md5(h[:16]).digest()
        self.key = h[:16]
        u = rc4(self.key, hashlib.md5(PAD + file_id).digest())
        for i in range(1, 20):
            u = rc4(bytes(k ^ i for k in self.key), u)
        self.u = u + bytes(16)

    def encrypt(self, num, data):
        key = hashlib.md5(self.key + struct.pack('<i', num)[:3] + b'\0\0').digest()
        return rc4(key, data)

    def dictionary(self):
        return b'<< /Filter /Standard /V 2 /R 3 /Length 128 /P %d /O <%s> /U <%s> >>' % (
            self.P, self.o.hex().encode(), self.u.hex().encode())


def write_pdf(path, pages, title=None, lang='en-GB', password=None):
    objs = []  # bytes, or (dictionary entries, stream data)

    def add(body):
        objs.append(body)
        return len(objs)

    fonts = {}
    for name, res in FONT_RES.items():
        widths = [advance(c, name) if 32 <= c <= 126 or c in (0x95, 0x96) else 0 for c in range(32, 151)]
        fonts[res] = add(b'<< /Type /Font /Subtype /Type1 /BaseFont /%s /Encoding /WinAnsiEncoding '
                         b'/FirstChar 32 /LastChar 150 /Widths [%s] >>' % (name.encode(), ' '.join(map(str, widths)).encode()))
    font_dict = b' '.join(b'/%s %d 0 R' % (res, num) for res, num in fonts.items())
    kids = []
    for page in pages:
        xobjects = []
        for name, im in page.images.items():
            data = zlib.compress(im['data'], 9)
            num = add((b'/Type /XObject /Subtype /Image /Width %d /Height %d /ColorSpace %s /BitsPerComponent 8 /Filter /FlateDecode'
                       % (im['w'], im['h'], im['cs']), data))
            xobjects.append(b'/%s %d 0 R' % (name.encode(), num))
        content = add((b'/Filter /FlateDecode', zlib.compress(page.content(), 9)))
        resources = b'<< /Font << %s >> /XObject << %s >> >>' % (font_dict, b' '.join(xobjects))
        kids.append(add(b'<< /Type /Page /Parent %%PAGES%% /MediaBox [0 0 %d %d] /Resources %s /Contents %d 0 R >>'
                        % (PAGE_W, PAGE_H, resources, content)))
    pages_num = add(b'<< /Type /Pages /Count %d /Kids [%s] >>' % (len(kids), b' '.join(b'%d 0 R' % k for k in kids)))
    objs[:] = [o.replace(b'%PAGES%', b'%d 0 R' % pages_num) if isinstance(o, bytes) else o for o in objs]
    root = add(b'<< /Type /Catalog /Pages %d 0 R /Lang (%s) >>' % (pages_num, lang.encode()) if not password
               else b'<< /Type /Catalog /Pages %d 0 R >>' % pages_num)
    info = add(b'<< /Title %s /Producer (Greek Office test fixtures) >>' % pdf_string(title)) if title and not password else None
    file_id = hashlib.md5(os.path.basename(path).encode()).digest()
    security = Security(password, 'owner-' + password, file_id) if password else None
    encrypt = add(security.dictionary()) if security else None

    out = bytearray(b'%PDF-1.7\n%\xe2\xe3\xcf\xd3\n')
    offsets = []
    for num, body in enumerate(objs, 1):
        offsets.append(len(out))
        if isinstance(body, tuple):
            entries, data = body
            if security and num != encrypt:
                data = security.encrypt(num, data)
            body = b'<< %s /Length %d >>\nstream\n%s\nendstream' % (entries, len(data), data)
        out += b'%d 0 obj\n%s\nendobj\n' % (num, body)
    xref = len(out)
    out += b'xref\n0 %d\n0000000000 65535 f \n' % (len(objs) + 1)
    out += b''.join(b'%010d 00000 n \n' % o for o in offsets)
    trailer = b'/Size %d /Root %d 0 R /ID [<%s> <%s>]' % (len(objs) + 1, root, file_id.hex().encode(), file_id.hex().encode())
    if info:
        trailer += b' /Info %d 0 R' % info
    if encrypt:
        trailer += b' /Encrypt %d 0 R' % encrypt
    out += b'trailer\n<< %s >>\nstartxref\n%d\n%%%%EOF\n' % (trailer, xref)
    with open(path, 'wb') as f:
        f.write(out)
    print('wrote', os.path.relpath(path, HERE), f'({len(pages)} pages, {len(out)} bytes)')


def add_furniture(pages, header):
    for n, page in enumerate(pages, 1):
        page.text(LEFT, 40, header, TI, 9, part='head')
        footer = f'Page {n} of {len(pages)}'
        page.text((PAGE_W - width(footer, TR, 9)) / 2, 810, footer, TR, 9, part='foot')


# ----------------------------------------------------------------------------------- fixtures

NOTES = [
    'The tide gauge on the north mole was cleaned in March and has kept good time since then, so its readings were used throughout.',
    'Visibility under water was poor in the autumn, when the rivers brought down more silt than in any year the divers can remember.',
    'The pilots were asked about the channel each month, and their remarks agree with the soundings in almost every case.',
    'A buoy that had dragged its anchor was found two hundred metres from its charted place and has since been moved back.',
    'The fishermen of the east quay reported nets caught on the wreck by the old ferry slip, which is now marked on the chart.',
    'No pollution was found in any of the water samples, although the samples from the fuel berth were close to the limit twice.',
    'The board asked whether the new ferry can turn in the inner basin; the soundings say it can, but only at half tide or above.',
    'The crane on the west quay was not used by the survey, which hired its own small lifting gear for the sampling frames.',
    'Weather stopped work on three days in January and on none in the summer, when the sea stayed calm for weeks at a time.',
    'Every chart drawn for this report is kept in the harbour office, where anyone with an interest in the harbour may see it.',
]


def report():
    f = Flow()
    f.heading('Annual Harbour Survey', 20, before=0, after=10)
    f.paragraph([
        ('This report sets out what the survey boats found in the harbour over the past year. The divers charted ', TR),
        ('nine', TB),
        (' wrecks, measured the depth at every berth and checked each mooring chain, and their notes are summarised here in ', TR),
        ('plain words', TI),
        (' for the harbour board.', TR),
    ])
    f.heading('Findings', 15)
    f.paragraph([('The main findings are listed below in the order the board asked for them.', TR)])
    f.item('1.', [('Nine wrecks were charted in the outer harbour.', TR)])
    f.item('2.', [('The channel has silted up near the pier head, where the depth at low water is now a full metre less than '
                   'the chart shows.', TR)])
    f.item('3.', [('Two moorings need new chains.', TR)])
    f.y += 6
    f.paragraph([('The work was shared out as follows.', TR)])
    f.item('•', [('Survey boats: Kestrel and Tern', TR)])
    f.item('•', [('Divers: four, working in two teams', TR)])
    f.item('•', [('Weather days lost: three', TR)])
    f.y += 6
    f.picture('Im1', harbour_image(), 180, 120)
    f.paragraph([('The picture above shows the outer harbour from the lighthouse, with the survey boat at anchor.', TR)])
    f.paragraph([('Most of the year went to plan, and the few surprises are described in the sections that follow.', TR)])
    # Fill page 1 so that the long paragraph starts a few lines above its foot and runs over the break.
    notes = itertools.cycle(NOTES)
    while BOTTOM - f.y > 9 * 14:
        f.paragraph([(next(notes), TR)])
    f.paragraph([
        ('The survey boats left the inner basin at first light on each working day and followed the same course along the '
         'breakwater, past the fuel berth and out to the fairway buoy, so that every sounding could be compared with the one '
         'taken a month before at the same state of the tide, and the readings were written up the same evening by the crew '
         'that had taken them, then checked against the tide tables and the logs of the harbour master, who keeps a record of '
         'every ship that comes in or goes out together with its draught and the berth it was given, which made it possible to '
         'see where the deepest keels had stirred up the bottom and where the silt had settled again once the traffic had '
         'passed, and this comparison is the basis for the dredging plan that closes the report.', TR),
    ], tag='span')
    f.heading('Methods', 15)
    f.paragraph([('Each method below was agreed with the harbour master before the season began.', TR)])
    f.heading('Sampling', 13, before=10)
    f.paragraph([('Soundings were taken every ten metres along fixed lines, and the bottom was sampled at every fourth '
                  'sounding so that the type of silt could be followed from one month to the next.', TR)])
    while len(f.pages) < 3:
        f.paragraph([(next(notes), TR)])
    f.paragraph([('Depths at the main berths at low water:', TR)], after=2)
    f.row('Pier head', '6.5 m')
    f.row('Fuel berth', '8.0 m')
    f.row('Ferry ramp', '4.2 m')
    pages = f.pages
    if len(pages) != 3 or len(f.spans['span']) != 2:
        raise SystemExit(f'pdf_report.pdf: the layout moved ({len(pages)} pages, long paragraph on pages {f.spans["span"]})')
    add_furniture(pages, 'Northwind Harbour Board – Annual Survey')
    write_pdf(os.path.join(FIX, 'pdf_report.pdf'), pages, title='Annual Harbour Survey')


def columns():
    page = Page()
    title = 'Notes from the Lighthouse'
    page.text(LEFT, 100, title, HB, 18)
    left = Flow(LEFT, 287)
    right = Flow(308, RIGHT)
    for flow in (left, right):
        flow.pages = [page]
        flow.y = 120
    left.paragraph([('The left column begins here. The keeper writes down the weather at dawn and at dusk, and '
                     'the ships that pass the point during the day, in a book that has been kept since the light was built.', TR)])
    left.paragraph([('The second note on the left says that the lamp was cleaned on Tuesday, and that the '
                     'new lens arrived from the mainland on the morning ferry.', TR)])
    right.paragraph([('The right column begins here. Gulls nested on the gallery again this spring, so the '
                      'painting of the rail has been put off until the chicks have flown.', TR)])
    right.paragraph([('The last note on the right asks for a new rope for the bell, because the old one '
                      'frayed through in the storm at the end of the winter.', TR)])
    write_pdf(os.path.join(FIX, 'pdf_columns.pdf'), [page], title=title)


def scan():
    pages = []
    for n in range(2):
        page = Page()
        page.image('Scan', scan_image(n), 0, 0, PAGE_W, PAGE_H)
        pages.append(page)
    write_pdf(os.path.join(FIX, 'pdf_scan.pdf'), pages)


def locked():
    f = Flow()
    f.heading('Confidential', 18, before=0)
    f.paragraph([('This file can only be opened with its password.', TR)])
    write_pdf(os.path.join(FIX, 'pdf_locked.pdf'), f.pages, password='harbour')


if __name__ == '__main__':
    report()
    columns()
    scan()
    locked()
