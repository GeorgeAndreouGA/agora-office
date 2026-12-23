import { describe, expect, it } from 'vitest';
import { layout } from '../layout';
import type { Block, PdfImage, PdfPage, PdfTextItem } from '../model';

const font = (bold = false, italic = false, family: string | null = 'Cambria') => ({ family, bold, italic, mono: false });

function item(text: string, x: number, baseline: number, o: Partial<PdfTextItem> = {}): PdfTextItem {
  const size = o.size ?? 11;
  return {
    text,
    x,
    baseline,
    width: o.width ?? text.length * size * 0.5,
    size,
    font: o.font ?? font(),
    rtl: false,
    spaceBefore: false,
    ...o,
  };
}

function page(items: PdfTextItem[], o: Partial<PdfPage> = {}): PdfPage {
  return { width: 595, height: 842, items, images: [], rotatedItems: 0, ...o };
}

const LEFT = 72;
const RIGHT = 523;
const FULL = RIGHT - LEFT;
/** A line that fills the column. */
const full = (text: string, baseline: number, o: Partial<PdfTextItem> = {}) => item(text, LEFT, baseline, { width: FULL, ...o });

const text = (b: Block) => (b.kind === 'image' ? '[image]' : b.runs.map((r) => r.text).join(''));

function image(top: number, o: Partial<PdfImage> = {}): PdfImage {
  return { x: 200, top, width: 195, height: 100, bytes: new Uint8Array([1]), type: 'png', hash: 'h', ...o };
}

describe('paragraphs', () => {
  it('joins wrapped lines and starts a new paragraph after a short line or a gap', () => {
    const m = layout([
      page([
        full('The quick brown fox jumps over the lazy dog and keeps running far', 100),
        item('away into the woods.', LEFT, 113.2),
        full('A second paragraph starts here and wraps onto a next line with a word that is infor-', 140),
        item('mation and an end.', LEFT, 153.2),
      ]),
    ]);
    expect(m.blocks.map(text)).toEqual([
      'The quick brown fox jumps over the lazy dog and keeps running far away into the woods.',
      'A second paragraph starts here and wraps onto a next line with a word that is infor-mation and an end.',
    ]);
    expect(m.blocks.every((b) => b.kind === 'paragraph')).toBe(true);
  });

  it('keeps bold and italic as runs, and turns wide gaps into tabs', () => {
    const m = layout([
      page([
        item('Plain ', 72, 100),
        item('bold', 105, 100, { font: font(true) }),
        item(' and ', 127, 100),
        item('italic', 155, 100, { font: font(false, true) }),
        item('Name', 72, 140),
        item('Value', 300, 140),
      ]),
    ]);
    const runs = m.blocks[0].kind === 'paragraph' ? m.blocks[0].runs : [];
    expect(runs.map((r) => [r.text, r.bold, r.italic])).toEqual([
      ['Plain ', false, false],
      ['bold', true, false],
      [' and ', false, false],
      ['italic', false, true],
    ]);
    expect(text(m.blocks[1])).toBe('Name\tValue');
  });

  it('continues a paragraph over a page break', () => {
    const m = layout([
      page([full('This sentence runs right to the end of the first page and then it', 780)]),
      page([item('goes on at the top of the next page.', LEFT, 80)]),
    ]);
    expect(m.blocks.map(text)).toEqual([
      'This sentence runs right to the end of the first page and then it goes on at the top of the next page.',
    ]);
  });

  it('joins a line that wrapped early because the next word would not fit, and only then', () => {
    const m = layout([
      page([
        full('A first line that fills the column and so sets where the right edge is.', 100),
        item('Short words in this line stop well before the right edge of', LEFT, 113.2, { width: 400 }),
        item('extraordinarily long words come next.', LEFT, 126.4),
        item('This line also ends short of the edge, by the same amount', LEFT, 160, { width: 400 }),
        item('a lot.', LEFT, 173.2),
      ]),
    ]);
    expect(m.blocks.map(text)).toEqual([
      'A first line that fills the column and so sets where the right edge is. Short words in this line stop well before the right edge of extraordinarily long words come next.',
      'This line also ends short of the edge, by the same amount',
      'a lot.',
    ]);
  });

  it('reads control characters (NUL, form feed) as spaces', () => {
    const nul = String.fromCharCode(0);
    const ff = String.fromCharCode(12);
    const m = layout([page([item(`Ål${nul}Søndre${ff}Havn`, LEFT, 100)])]);
    expect(m.blocks.map(text)).toEqual(['Ål Søndre Havn']);
  });

  it('centres a centred line', () => {
    const m = layout([page([full('A full line of body text that sets the column width for this page.', 140), item('Centred', 271.75, 100, { width: 51.5 })])]);
    const centred = m.blocks.find((b) => text(b) === 'Centred');
    expect(centred && centred.kind === 'paragraph' && centred.align).toBe('center');
  });

  it('reads a scrambled page top to bottom', () => {
    const lines = ['one', 'two', 'three', 'four', 'five', 'six'].map((w, i) => item(`Line ${w}.`, LEFT, 100 + i * 30));
    const m = layout([page([...lines].reverse())]);
    expect(m.blocks.map(text)).toEqual(['Line one.', 'Line two.', 'Line three.', 'Line four.', 'Line five.', 'Line six.']);
  });
});

describe('headings', () => {
  it('makes larger text a heading, with sizes close together sharing a level', () => {
    const body = (b: number) => full('Body text that is set in the normal size of the document, and fills a line.', b);
    const m = layout([
      page([
        item('Title', 72, 80, { size: 20, font: font(true) }),
        body(110),
        item('Section A', 72, 150, { size: 16.5, font: font(true) }),
        body(180),
        item('Section B', 72, 220, { size: 15, font: font(true) }),
        body(250),
        item('Detail', 72, 290, { size: 13 }),
        body(320),
        body(334),
      ]),
    ]);
    const heads = m.blocks.filter((b) => b.kind === 'heading').map((b) => [text(b), b.kind === 'heading' && b.level]);
    expect(heads).toEqual([
      ['Title', 1],
      ['Section A', 2],
      ['Section B', 2],
      ['Detail', 3],
    ]);
    expect(m.body.size).toBe(11);
    expect(m.headings[1]).toEqual({ size: 16.5, bold: true });
    expect(m.headings[2].bold).toBe(false);
  });

  it('joins a heading that wraps onto a second line', () => {
    const m = layout([
      page([
        item('Harbour Notes A survey of the outer moorings #042 ( WINTER', 56, 100, { size: 16.5 }),
        item(')', 56, 120, { size: 16.5 }),
        full('1. First entry of the survey, long enough to be ordinary body text here.', 150),
      ]),
    ]);
    expect(text(m.blocks[0])).toBe('Harbour Notes A survey of the outer moorings #042 ( WINTER )');
  });
});

describe('lists', () => {
  it('numbers a list whose numbers count up, without the typed numbers', () => {
    const m = layout([
      page([
        item('1.', 72, 100),
        item('First item', 90, 100, { spaceBefore: true }),
        item('2.', 72, 114),
        item('Second item that is long enough to wrap onto the next line of the list', 90, 114, { width: RIGHT - 90 }),
        item('and continues here.', 90, 128),
        item('3.', 72, 142),
        item('Third', 90, 142),
        full('A paragraph after the list, set apart by space and filling its whole line.', 175),
      ]),
    ]);
    const items = m.blocks.filter((b) => b.kind === 'listItem');
    expect(items.map(text)).toEqual([
      'First item',
      'Second item that is long enough to wrap onto the next line of the list and continues here.',
      'Third',
    ]);
    expect(m.lists).toHaveLength(1);
    expect(m.lists[0].levels[0]).toMatchObject({ format: 'decimal', suffix: '.', start: 1, indentLeft: 18, hanging: 18 });
    expect(m.blocks[3].kind).toBe('paragraph');
  });

  it('wraps list items at their own edge when a heading above runs wider', () => {
    const s = { size: 10.6 };
    const m = layout([
      page([
        item('Episode heading that runs much wider than the list beneath it', 56.8, 112.4, { size: 16, width: 472.3 }),
        item('1.', 160.6, 146.6, { ...s, width: 8 }),
        item('Fairway buoy - Moved back (in March)', 178.2, 146.6, { ...s, width: 165.8 }),
        item('2.', 160.6, 158.9, { ...s, width: 8 }),
        item('Kestrel and Tern - Moorings checked at the pier head and at the', 178.2, 158.9, { ...s, width: 303 }),
        item('fuel berth on Tuesday [Harbour log]', 178.2, 171.9, { ...s, width: 152.3 }),
        item('3.', 160.6, 184.9, { ...s, width: 8 }),
        item('Tide gauge - Cleaned', 178.2, 184.9, { ...s, width: 92.3 }),
        item('4.', 160.6, 197.8, { ...s, width: 8 }),
        item('Ferry ramp - Depth at low water is less than the chart (by a', 178.2, 197.8, { ...s, width: 308 }),
        item('full metre)', 178.2, 210.8, { ...s, width: 70 }),
      ]),
    ]);
    expect(m.blocks.map((b) => [b.kind, text(b)])).toEqual([
      ['heading', 'Episode heading that runs much wider than the list beneath it'],
      ['listItem', 'Fairway buoy - Moved back (in March)'],
      ['listItem', 'Kestrel and Tern - Moorings checked at the pier head and at the fuel berth on Tuesday [Harbour log]'],
      ['listItem', 'Tide gauge - Cleaned'],
      ['listItem', 'Ferry ramp - Depth at low water is less than the chart (by a full metre)'],
    ]);
    expect(m.lists).toHaveLength(1);
  });

  it('makes a bulleted list straight after a numbered one, and numbering that starts again, separate lists', () => {
    const m = layout([
      page([
        item('1.', 72, 100),
        item('First step', 90, 100),
        item('2.', 72, 114),
        item('Second step', 90, 114),
        item('•', 72, 138),
        item('A bullet', 90, 138),
        item('•', 72, 152),
        item('Another bullet', 90, 152),
        item('1.', 72, 176),
        item('Step one again', 90, 176),
        item('2.', 72, 190),
        item('Step two again', 90, 190),
      ]),
    ]);
    expect(m.blocks.map((b) => [text(b), b.kind === 'listItem' && b.list])).toEqual([
      ['First step', 1],
      ['Second step', 1],
      ['A bullet', 2],
      ['Another bullet', 2],
      ['Step one again', 3],
      ['Step two again', 3],
    ]);
    expect(m.lists.map((l) => [l.levels[0].format, l.levels[0].start])).toEqual([
      ['decimal', 1],
      ['bullet', 1],
      ['decimal', 1],
    ]);
  });

  it('keeps numbers set flush right (" 9." and "10.") at one level', () => {
    const items = Array.from({ length: 11 }, (_, i) => {
      const n = `${i + 1}.`;
      return [item(n, n.length > 2 ? 72 : 76, 100 + i * 14, { width: n.length * 4 }), item(`Track ${i + 1}`, 90, 100 + i * 14)];
    }).flat();
    const m = layout([page(items)]);
    expect(m.lists).toHaveLength(1);
    expect(m.lists[0].levels).toHaveLength(1);
    expect(m.lists[0].levels[0].start).toBe(1);
    expect(m.blocks.every((b) => b.kind === 'listItem' && b.level === 0)).toBe(true);
  });

  it('keeps numbers as typed text when they do not count up', () => {
    const m = layout([page([item('1. Alpha', 72, 100), item('3. Gamma', 72, 114)])]);
    expect(m.lists).toHaveLength(0);
    expect(m.blocks.map(text)).toEqual(['1. Alpha', '3. Gamma']);
  });

  it('makes bullets (Symbol-font ones included) a bulleted list, nested by indent', () => {
    const pua = String.fromCharCode(0xf0b7);
    const m = layout([
      page([
        item(pua, 72, 100),
        item('Top level', 90, 100),
        item('◦', 90, 114),
        item('Nested', 108, 114),
        item('• Back out', 72, 128),
      ]),
    ]);
    expect(m.blocks.map((b) => [text(b), b.kind === 'listItem' && b.level])).toEqual([
      ['Top level', 0],
      ['Nested', 1],
      ['Back out', 0],
    ]);
    expect(m.lists[0].levels.map((l) => [l.format, l.suffix])).toEqual([
      ['bullet', '•'],
      ['bullet', '◦'],
    ]);
  });

  it('does not take a lone initial for a lettered list', () => {
    const m = layout([page([item('A. Smith wrote this line.', 72, 100)])]);
    expect(m.lists).toHaveLength(0);
    expect(text(m.blocks[0])).toBe('A. Smith wrote this line.');
  });
});

describe('page furniture', () => {
  it('leaves out running headers and page numbers', () => {
    const pages = [1, 2, 3].map((n) =>
      page([
        item('Quarterly Report', 72, 40),
        item(`Body of page ${n}.`, 72, 120),
        item(`Page ${n} of 3`, 280, 810),
      ]),
    );
    const m = layout(pages);
    expect(m.blocks.map(text)).toEqual(['Body of page 1.', 'Body of page 2.', 'Body of page 3.']);
    expect(m.stats.headerFooterLines).toBe(6);
  });

  it('leaves out a header repeated on both pages of a two-page document, but not a one-off line', () => {
    const m = layout([
      page([item('Greek Office header', 72, 46), item('First page text.', 72, 120)]),
      page([item('Greek Office header', 72, 46), item('Second page text.', 72, 120)]),
    ]);
    expect(m.blocks.map(text)).toEqual(['First page text.', 'Second page text.']);
    const single = layout([page([item('A line high on the page', 72, 46), item('Body text.', 72, 120)])]);
    expect(single.blocks.map(text)).toEqual(['A line high on the page', 'Body text.']);
  });

  it('places pictures where they stand, keeps scanned pages as pictures, and drops page backgrounds', () => {
    const m = layout([
      page([item('Above the picture.', 72, 100), item('Below the picture.', 72, 400)], { images: [image(150), image(0, { x: 0, width: 595, height: 842 })] }),
      page([], { images: [image(0, { x: 0, width: 595, height: 842 })] }),
    ]);
    expect(m.blocks.map(text)).toEqual(['Above the picture.', '[image]', 'Below the picture.', '[image]']);
    expect(m.stats.pagesWithoutText).toBe(1);
    expect(m.stats.images).toBe(2);
    const scan = m.blocks[3];
    expect(scan.kind === 'image' && scan.width).toBeLessThanOrEqual(595 - m.page.marginLeft - m.page.marginRight + 0.01);
  });
});

describe('producer quirks', () => {
  it('moves a footnote drawn before the text to the end', () => {
    const second = page([item('A header', 72, 30), item('Second page.', 72, 100)]);
    const m = layout([
      page([
        item('A header', 72, 30),
        item('1 The footnote.', 72, 760),
        item('The title line', 72, 100),
        item('Some body text.', 72, 140),
        item('More body text.', 72, 180),
      ]),
      second,
    ]);
    expect(m.blocks.map(text)).toEqual(['The title line', 'Some body text.', 'More body text.', '1 The footnote.', 'Second page.']);
  });

  it('reads a private-use glyph before a line as a bullet', () => {
    const m = layout([page([item('\ue12c First bullet', 72, 100), item('\ue12c Second bullet', 72, 115)])]);
    expect(m.blocks.map((b) => b.kind)).toEqual(['listItem', 'listItem']);
    expect(m.blocks.map(text)).toEqual(['First bullet', 'Second bullet']);
  });
});
