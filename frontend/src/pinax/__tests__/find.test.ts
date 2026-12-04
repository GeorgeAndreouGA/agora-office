import { describe, expect, it } from 'vitest';
import type { GroupEl, Paragraph, ShapeEl, Slide, SlideElement, TableCell, TableEl, TextBody } from '../model';
import { findAll, matchesIn, paragraphText, replaceHits, replaceInParagraph } from '../find';

const run = (text: string, b = false) => ({ kind: 'text' as const, text, props: b ? { b: true } : {}, rPr: null, link: null });
const para = (...items: Paragraph['items']): Paragraph => ({ items, level: 0, props: {}, pPr: null, endRPr: null, endSize: null });
const body = (...ps: Paragraph[]): TextBody => ({ paragraphs: ps, body: {} as TextBody['body'], levels: [] });
const xf = { x: 0, y: 0, w: 1, h: 1, rot: 0, flipH: false, flipV: false };
const shape = (id: string, text: TextBody | null): ShapeEl => ({
  type: 'shape', id, name: id, xfrm: xf, xml: null, owner: '', changed: {}, geom: { kind: 'preset', name: 'rect', adj: {} },
  fill: null, line: null, text, ph: null, textBox: false, connector: false,
});
const cell = (text: string, merged = false): TableCell => ({
  text: body(para(run(text))), fill: null, borders: { l: null, r: null, t: null, b: null }, colSpan: 1, rowSpan: 1, merged,
  margins: { l: 0, r: 0, t: 0, b: 0 }, anchor: 't',
});
const table = (id: string, rows: TableCell[][]): TableEl => ({ type: 'table', id, name: id, xfrm: xf, xml: null, owner: '', changed: {}, cols: [], rows: rows.map((cells) => ({ h: 1, cells })) });
const group = (id: string, children: SlideElement[]): GroupEl => ({ type: 'group', id, name: id, xfrm: xf, xml: null, owner: '', changed: {}, children, child: { x: 0, y: 0, w: 1, h: 1 } });
const slide = (elements: SlideElement[], notes: string[] | null = null, extra: Partial<Slide> = {}): Slide =>
  ({ id: 's', part: null, doc: null, layout: '', elements, background: null, hidden: false, notes, ctx: {} as Slide['ctx'], showMasterShapes: true, ...extra }) as Slide;

describe('matchesIn', () => {
  it('finds every occurrence, ignoring case unless asked', () => {
    expect(matchesIn('Agora agora AGORA', 'agora')).toEqual([0, 6, 12]);
    expect(matchesIn('Agora agora AGORA', 'agora', { matchCase: true })).toEqual([6]);
  });
  it('finds whole words only when asked, Greek included', () => {
    expect(matchesIn('agora agoraphobia agora_x (agora)', 'agora', { wholeWord: true })).toEqual([0, 27]);
    expect(matchesIn('Αγορά αγοράζω αγορά', 'αγορά', { wholeWord: true })).toEqual([0, 14]);
  });
  it('treats the search text literally and does not overlap matches', () => {
    expect(matchesIn('a.b a*b (x)', '(x)')).toEqual([8]);
    expect(matchesIn('aaaa', 'aa')).toEqual([0, 2]);
  });
  it('finds nothing for an empty query', () => {
    expect(matchesIn('abc', '')).toEqual([]);
  });
  it('keeps offsets right around characters whose lower case is longer', () => {
    expect(matchesIn('İstanbul x', 'x')).toEqual([9]);
  });
});

describe('replaceInParagraph', () => {
  it('replaces inside one run', () => {
    const p = replaceInParagraph(para(run('the agora is')), 4, 5, 'stoa');
    expect(paragraphText(p)).toBe('the stoa is');
  });
  it('replaces across runs with the format of the first', () => {
    const p = replaceInParagraph(para(run('the ag', true), run('ora is')), 4, 5, 'stoa');
    expect(p.items).toMatchObject([{ text: 'the stoa', props: { b: true } }, { text: ' is', props: {} }]);
  });
  it('drops runs that become empty, and deletes with an empty replacement', () => {
    const p = replaceInParagraph(para(run('a'), run('gor'), run('a!')), 0, 5, '');
    expect(p.items).toMatchObject([{ text: '!' }]);
  });
  it('leaves fields and breaks alone', () => {
    const field = { kind: 'field' as const, text: '7', xml: '<a:fld/>', props: {} };
    const p = replaceInParagraph(para(run('x '), field, run(' x')), 4, 1, 'y');
    expect(p.items[1]).toBe(field);
    expect(paragraphText(p)).toBe('x ￼ y');
  });
});

describe('findAll and replaceHits', () => {
  const deck = () => [
    slide([shape('t', body(para(run('Agora')), para(run('the agora'))))], ['Talk about the agora.']),
    slide([table('tb', [[cell('agora'), cell('x')], [cell('agora', true), cell('y')]]), group('g', [shape('c1', body(para(run('agora'))))])]),
    slide([shape('o', body(para(run('agora'))))], null, { opaque: true }),
  ];
  it('finds in shapes, notes, table cells and groups, slide by slide, and skips merged-away cells and unreadable slides', () => {
    const hits = findAll(deck(), 'agora');
    expect(hits.map((h) => [h.slide, h.el, h.cell, h.path, h.para])).toEqual([
      [0, 't', null, [], 0],
      [0, 't', null, [], 1],
      [0, null, null, [], 0],
      [1, 'tb', [0, 0], [], 0],
      [1, 'g', null, ['c1'], 0],
    ]);
  });
  it('replaces everything in one go and marks what changed', () => {
    const slides = deck();
    const out = replaceHits(slides, findAll(slides, 'agora'), 'Stoa');
    const t = out[0].elements[0] as ShapeEl;
    expect(t.text!.paragraphs.map(paragraphText)).toEqual(['Stoa', 'the Stoa']);
    expect(t.changed.text).toBe(true);
    expect(out[0].notes).toEqual(['Talk about the Stoa.']);
    expect(out[0].notesChanged).toBe(true);
    const tb = out[1].elements[0] as TableEl;
    expect(paragraphText(tb.rows[0].cells[0].text.paragraphs[0])).toBe('Stoa');
    expect(tb.rows[0].cells[0].changed).toBe(true);
    expect(tb.rows[0].cells[1].changed).toBeUndefined();
    expect(tb.changed.cells).toBe(true);
    const g = out[1].elements[1] as GroupEl;
    expect(g.built).toBe(true);
    expect(paragraphText((g.children[0] as ShapeEl).text!.paragraphs[0])).toBe('Stoa');
    expect(out[2]).toBe(slides[2]);
    expect(findAll(out, 'agora')).toEqual([]);
  });
  it('a replacement containing the search text is replaced once', () => {
    const slides = [slide([shape('t', body(para(run('agora agora'))))])];
    const out = replaceHits(slides, findAll(slides, 'agora'), 'agora agora');
    expect(paragraphText((out[0].elements[0] as ShapeEl).text!.paragraphs[0])).toBe('agora agora agora agora');
  });
  it('replaces only the hits given (Replace one)', () => {
    const slides = deck();
    const hits = findAll(slides, 'agora');
    const out = replaceHits(slides, [hits[1]], 'X');
    expect((out[0].elements[0] as ShapeEl).text!.paragraphs.map(paragraphText)).toEqual(['Agora', 'the X']);
    expect(out[1]).toBe(slides[1]);
  });
});
