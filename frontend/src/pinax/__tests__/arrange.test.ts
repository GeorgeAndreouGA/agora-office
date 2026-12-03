import { describe, expect, it } from 'vitest';
import type { GroupEl, ShapeEl, Slide, SlideElement, TableEl, Xfrm } from '../model';
import {
  alignElements,
  boundsOf,
  canTurn,
  distributeElements,
  flipElements,
  groupElements,
  groupProblem,
  rotateElements,
  ungroupElements,
  ungroupedChildren,
} from '../ops';

const SIZE = { cx: 1000, cy: 600 };
const xf = (x: number, y: number, w: number, h: number, more: Partial<Xfrm> = {}): Xfrm => ({ x, y, w, h, rot: 0, flipH: false, flipV: false, ...more });
const shape = (id: string, x: Xfrm, extra: Partial<ShapeEl> = {}): ShapeEl => ({
  type: 'shape',
  id,
  name: id,
  xfrm: x,
  xml: null,
  owner: 'ppt/slides/slide1.xml',
  changed: {},
  geom: { kind: 'preset', name: 'rect', adj: {} },
  fill: null,
  line: null,
  text: null,
  ph: null,
  textBox: false,
  connector: false,
  ...extra,
});
const table = (id: string, x: Xfrm): TableEl => ({ type: 'table', id, name: id, xfrm: x, xml: null, owner: '', changed: {}, cols: [], rows: [] });
const slideOf = (...elements: SlideElement[]): Slide =>
  ({ id: 's', part: null, doc: null, layout: '', elements, background: null, hidden: false, notes: null, ctx: {} as Slide['ctx'], showMasterShapes: true }) as Slide;
const ids = (...v: string[]) => new Set(v);
const el = (s: Slide, id: string) => s.elements.find((e) => e.id === id)!;

describe('boundsOf', () => {
  it('is the box itself when not rotated', () => {
    expect(boundsOf(xf(10, 20, 100, 50))).toEqual({ x: 10, y: 20, w: 100, h: 50 });
  });
  it('swaps width and height at 90 and 270 degrees, about the same centre', () => {
    for (const rot of [90, 270, -90]) {
      const b = boundsOf(xf(0, 0, 100, 50, { rot }));
      expect(b.w).toBeCloseTo(50);
      expect(b.h).toBeCloseTo(100);
      expect(b.x + b.w / 2).toBeCloseTo(50);
      expect(b.y + b.h / 2).toBeCloseTo(25);
    }
  });
  it('grows at 45 degrees', () => {
    const b = boundsOf(xf(0, 0, 100, 100, { rot: 45 }));
    expect(b.w).toBeCloseTo(141.42, 1);
  });
});

describe('alignElements', () => {
  const s = slideOf(shape('a', xf(100, 100, 50, 50)), shape('b', xf(300, 200, 100, 20)), shape('c', xf(0, 0, 10, 10)));
  it('aligns several objects to each other', () => {
    const left = alignElements(s, ids('a', 'b'), 'left', SIZE);
    expect(el(left, 'b').xfrm.x).toBe(100);
    expect(el(left, 'a').xfrm.x).toBe(100);
    expect(el(left, 'c')).toBe(el(s, 'c'));
    const right = alignElements(s, ids('a', 'b'), 'right', SIZE);
    expect(el(right, 'a').xfrm.x).toBe(350);
    const bottom = alignElements(s, ids('a', 'b'), 'bottom', SIZE);
    expect(el(bottom, 'a').xfrm.y).toBe(170);
    expect(el(bottom, 'b').xfrm.y).toBe(200);
  });
  it('centres on the selection, not the slide', () => {
    const c = alignElements(s, ids('a', 'b'), 'center', SIZE);
    // Selection spans 100..400, centre 250.
    expect(el(c, 'a').xfrm.x + 25).toBe(250);
    expect(el(c, 'b').xfrm.x + 50).toBe(250);
    const m = alignElements(s, ids('a', 'b'), 'middle', SIZE);
    expect(el(m, 'a').xfrm.y + 25).toBe(el(m, 'b').xfrm.y + 10);
  });
  it('aligns one object to the slide', () => {
    const c = alignElements(s, ids('a'), 'center', SIZE);
    expect(el(c, 'a').xfrm.x).toBe(475);
    const b = alignElements(s, ids('a'), 'bottom', SIZE);
    expect(el(b, 'a').xfrm.y).toBe(550);
  });
  it('aligns a rotated object by the box it covers', () => {
    const r = slideOf(shape('r', xf(100, 100, 100, 20, { rot: 90 })));
    const out = alignElements(r, ids('r'), 'left', SIZE);
    // Turned 90°, it covers x 140..160, so it moves 140 left.
    expect(el(out, 'r').xfrm.x).toBe(-40);
  });
  it('marks moved objects changed and leaves an aligned slide as it was', () => {
    const out = alignElements(s, ids('a', 'b'), 'left', SIZE);
    expect(el(out, 'b').changed.xfrm).toBe(true);
    expect(alignElements(out, ids('a', 'b'), 'left', SIZE)).toBe(out);
    expect(alignElements(s, ids(), 'left', SIZE)).toBe(s);
  });
});

describe('distributeElements', () => {
  it('makes equal gaps between the outermost objects', () => {
    const s = slideOf(shape('a', xf(0, 0, 10, 10)), shape('b', xf(20, 0, 30, 10)), shape('c', xf(190, 0, 10, 10)));
    const out = distributeElements(s, ids('a', 'b', 'c'), 'h', SIZE);
    // Span 0..200, widths 50, so gaps of 75: b starts at 85.
    expect(el(out, 'a').xfrm.x).toBe(0);
    expect(el(out, 'b').xfrm.x).toBe(85);
    expect(el(out, 'c').xfrm.x).toBe(190);
  });
  it('orders by position, not by stacking order', () => {
    const s = slideOf(shape('c', xf(0, 300, 10, 10)), shape('a', xf(0, 0, 10, 10)), shape('b', xf(0, 10, 10, 10)));
    const out = distributeElements(s, ids('a', 'b', 'c'), 'v', SIZE);
    expect(el(out, 'b').xfrm.y).toBe(150);
  });
  it('spreads one or two objects across the slide', () => {
    const s = slideOf(shape('a', xf(0, 0, 100, 10)), shape('b', xf(10, 0, 100, 10)));
    const out = distributeElements(s, ids('a', 'b'), 'h', SIZE);
    expect(el(out, 'a').xfrm.x).toBe(0);
    expect(el(out, 'b').xfrm.x).toBe(900);
    const one = distributeElements(slideOf(shape('a', xf(0, 0, 100, 10))), ids('a'), 'h', SIZE);
    expect(el(one, 'a').xfrm.x).toBe(450);
  });
});

describe('rotate and flip', () => {
  it('rotates by 90 degrees both ways and wraps at 360', () => {
    let s = slideOf(shape('a', xf(0, 0, 10, 10, { rot: 300 })));
    s = rotateElements(s, ids('a'), 90);
    expect(el(s, 'a').xfrm.rot).toBe(30);
    s = rotateElements(s, ids('a'), -90);
    s = rotateElements(s, ids('a'), -90);
    expect(el(s, 'a').xfrm.rot).toBe(210);
    expect(el(s, 'a').changed.xfrm).toBe(true);
  });
  it('flips and reverses the angle, and a second flip restores it', () => {
    const s0 = slideOf(shape('a', xf(0, 0, 10, 10, { rot: 30 })));
    const s1 = flipElements(s0, ids('a'), 'h');
    expect(el(s1, 'a').xfrm).toMatchObject({ flipH: true, flipV: false, rot: 330 });
    const s2 = flipElements(s1, ids('a'), 'h');
    expect(el(s2, 'a').xfrm).toMatchObject({ flipH: false, rot: 30 });
    expect(el(flipElements(s0, ids('a'), 'v'), 'a').xfrm.flipV).toBe(true);
  });
  it('leaves tables alone, and does nothing when only tables are selected', () => {
    const s = slideOf(table('t', xf(0, 0, 10, 10)), shape('a', xf(0, 0, 10, 10)));
    expect(canTurn(el(s, 't'))).toBe(false);
    const out = rotateElements(s, ids('t', 'a'), 90);
    expect(el(out, 't')).toBe(el(s, 't'));
    expect(el(out, 'a').xfrm.rot).toBe(90);
    expect(rotateElements(s, ids('t'), 90)).toBe(s);
  });
});

describe('group and ungroup', () => {
  it('explains what cannot be grouped', () => {
    expect(groupProblem([shape('a', xf(0, 0, 1, 1))])).toMatch(/two or more/);
    expect(groupProblem([shape('a', xf(0, 0, 1, 1)), shape('p', xf(0, 0, 1, 1), { ph: { type: 'title', idx: 0, prompt: '' } })])).toMatch(/Placeholders/);
    expect(groupProblem([shape('a', xf(0, 0, 1, 1)), table('t', xf(0, 0, 1, 1))])).toMatch(/Tables/);
    expect(groupProblem([shape('a', xf(0, 0, 1, 1)), shape('b', xf(0, 0, 1, 1))])).toBeNull();
  });
  it('groups at the place of the topmost object, around their bounds', () => {
    const s = slideOf(shape('a', xf(10, 20, 30, 40)), shape('x', xf(0, 0, 1, 1)), shape('b', xf(100, 5, 10, 10)), shape('y', xf(0, 0, 1, 1)));
    const r = groupElements(s, ids('a', 'b'))!;
    expect(r.slide.elements.map((e) => e.id)).toEqual(['x', r.group.id, 'y']);
    expect(r.group.xfrm).toMatchObject({ x: 10, y: 5, w: 100, h: 55 });
    expect(r.group.children.map((c) => c.id)).toEqual(['a', 'b']);
    expect(r.group.built).toBe(true);
    expect(groupElements(s, ids('a'))).toBeNull();
  });
  it('ungrouping a just-made group gives the objects back where they were', () => {
    const s = slideOf(shape('a', xf(10, 20, 30, 40, { rot: 15 })), shape('b', xf(100, 5, 10, 10)));
    const g = groupElements(s, ids('a', 'b'))!;
    const u = ungroupElements(g.slide, ids(g.group.id))!;
    expect(u.ids).toEqual(['a', 'b']);
    expect(el(u.slide, 'a').xfrm).toEqual(xf(10, 20, 30, 40, { rot: 15 }));
    expect(el(u.slide, 'b').xfrm).toEqual(xf(100, 5, 10, 10));
    expect(el(u.slide, 'a').changed.xfrm).toBe(true);
  });
  it('ungroups a moved and resized group into the drawn places', () => {
    const g: GroupEl = {
      type: 'group',
      id: 'g',
      name: 'g',
      xfrm: xf(1000, 1000, 200, 100),
      xml: null,
      owner: '',
      changed: {},
      children: [shape('a', xf(0, 0, 50, 50)), shape('b', xf(50, 0, 50, 50))],
      child: { x: 0, y: 0, w: 100, h: 50 },
    };
    const [a, b] = ungroupedChildren(g);
    expect(a.xfrm).toMatchObject({ x: 1000, y: 1000, w: 100, h: 100 });
    expect(b.xfrm).toMatchObject({ x: 1100, y: 1000, w: 100, h: 100 });
  });
  it('carries a group turn and flip onto the children', () => {
    const g: GroupEl = {
      type: 'group',
      id: 'g',
      name: 'g',
      xfrm: xf(0, 0, 200, 100, { rot: 90 }),
      xml: null,
      owner: '',
      changed: {},
      children: [shape('a', xf(0, 0, 100, 100, { rot: 10 }))],
      child: { x: 0, y: 0, w: 200, h: 100 },
    };
    const [a] = ungroupedChildren(g);
    // Group centre (100, 50); child centre (50, 50) is 50 left of it, which turns to 50 above.
    expect(a.xfrm).toMatchObject({ x: 50, y: -50, rot: 100 });
    const flipped = ungroupedChildren({ ...g, xfrm: xf(0, 0, 200, 100, { flipH: true }) })[0];
    expect(flipped.xfrm).toMatchObject({ x: 100, y: 0, rot: 350, flipH: true });
  });
  it('keeps the colour of a shape filled like its group', () => {
    const xml = new DOMParser().parseFromString('<p:sp xmlns:p="p" xmlns:a="a"><p:spPr><a:grpFill/></p:spPr></p:sp>', 'application/xml').documentElement;
    const g: GroupEl = {
      type: 'group',
      id: 'g',
      name: 'g',
      xfrm: xf(0, 0, 10, 10),
      xml: null,
      owner: '',
      changed: {},
      children: [shape('a', xf(0, 0, 10, 10), { xml })],
      child: { x: 0, y: 0, w: 10, h: 10 },
    };
    expect(ungroupedChildren(g)[0].changed.fill).toBe(true);
  });
  it('does nothing without a group selected', () => {
    expect(ungroupElements(slideOf(shape('a', xf(0, 0, 1, 1))), ids('a'))).toBeNull();
  });
});
