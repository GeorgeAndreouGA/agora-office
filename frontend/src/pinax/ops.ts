/**
 * Editing operations on the Pinax model. All of them return new objects (the model is
 * immutable, which is what makes undo a stack of snapshots).
 *
 * New content is generated as PresentationML and read back through the same reader as a file,
 * so a shape made in Pinax is modelled exactly as it will be saved.
 */
import { type Deck, type FrameEl, type GroupEl, type Paragraph, type ShapeEl, type Slide, type SlideElement, type TableEl, type TextBody, type Xfrm, newId } from './model';
import type { ChartData } from './pptx/chart';
import { type CellFrom, deleteColumn, deleteRow, insertColumn, insertRow, tableSize } from './pptx/tableEdit';
import type { Fill, Line } from './pptx/theme';
import { buildSlide, readFragment } from './pptx/read';
import { MEDIA_REF, NEW_OWNER } from './pptx/write';
import { NS, esc, parseXml } from './pptx/xml';

const HEAD = `xmlns:a="${NS.a}" xmlns:r="${NS.r}" xmlns:p="${NS.p}"`;

function fragment(deck: Deck, slide: Slide, inner: string): SlideElement[] {
  const doc = parseXml(`<p:spTree ${HEAD}>${inner}</p:spTree>`);
  return readFragment(deck, slide, doc.documentElement, NEW_OWNER);
}

const xfrmXml = (x: Xfrm) =>
  `<a:xfrm${x.rot ? ` rot="${Math.round(x.rot * 60000)}"` : ''}><a:off x="${Math.round(x.x)}" y="${Math.round(x.y)}"/><a:ext cx="${Math.round(x.w)}" cy="${Math.round(x.h)}"/></a:xfrm>`;

// ---------------------------------------------------------------- slides

/** A new slide from a layout, with that layout's (empty) placeholders. */
export function newSlide(deck: Deck, layoutPart: string): Slide | null {
  const layout = deck.layouts.get(layoutPart);
  if (!layout) return null;
  let id = 2;
  const shapes = layout.placeholders
    .filter((d) => !['dt', 'ftr', 'sldNum', 'sldImg', 'hdr'].includes(d.type))
    .map((d) => {
      const attrs = [d.type !== 'obj' ? `type="${d.type}"` : '', d.idx ? `idx="${d.idx}"` : ''].filter(Boolean).join(' ');
      const name = d.type === 'title' || d.type === 'ctrTitle' ? 'Title' : d.type === 'subTitle' ? 'Subtitle' : 'Content Placeholder';
      return `<p:sp><p:nvSpPr><p:cNvPr id="${id++}" name="${name} ${id - 1}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph ${attrs}/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="en-US" dirty="0"/></a:p></p:txBody></p:sp>`;
    })
    .join('');
  const xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sld ${HEAD}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>${shapes}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`;
  const slide = buildSlide(deck, parseXml(xml), null, layoutPart, NEW_OWNER);
  return slide ? { ...slide, changed: true } : null;
}

export function duplicateSlide(slide: Slide): Slide {
  const ids = new Map(slide.elements.map((e) => [e.id, newId()]));
  return {
    ...slide,
    id: newId('s'),
    elements: slide.elements.map((e) => ({ ...e, id: ids.get(e.id)! })),
    // Animations follow their elements to the copy.
    animations: slide.animations.flatMap((a) => (ids.has(a.target) ? [{ ...a, target: ids.get(a.target)! }] : [])),
    notesChanged: slide.notes ? true : undefined,
    changed: true,
  };
}

// ---------------------------------------------------------------- elements

export function withXfrm<T extends SlideElement>(el: T, xfrm: Xfrm): T {
  return { ...el, xfrm, changed: { ...el.changed, xfrm: true } };
}

export function withText(el: ShapeEl, text: TextBody): ShapeEl {
  return { ...el, text, changed: { ...el.changed, text: true } };
}

export function withFill(el: ShapeEl, fill: Fill | null): ShapeEl {
  return { ...el, fill, changed: { ...el.changed, fill: true } };
}

export function withLine<T extends SlideElement & { line: Line | null }>(el: T, line: Line | null): T {
  return { ...el, line, changed: { ...el.changed, line: true } };
}

export function mapElements(slide: Slide, ids: ReadonlySet<string>, fn: (el: SlideElement) => SlideElement): Slide {
  return { ...slide, elements: slide.elements.map((e) => (ids.has(e.id) ? fn(e) : e)), changed: true };
}

export function deleteElements(slide: Slide, ids: ReadonlySet<string>): Slide {
  return { ...slide, elements: slide.elements.filter((e) => !ids.has(e.id)), changed: true };
}

/** Copies of elements (new ids, same original XML), offset so they are visible. */
export function copiesOf(elements: SlideElement[], offset: number): SlideElement[] {
  return elements.map((e) => withXfrm({ ...e, id: newId() }, { ...e.xfrm, x: e.xfrm.x + offset, y: e.xfrm.y + offset }));
}

export type ZMove = 'front' | 'back' | 'forward' | 'backward';

export function reorder(slide: Slide, ids: ReadonlySet<string>, move: ZMove): Slide {
  const els = [...slide.elements];
  const picked = els.filter((e) => ids.has(e.id));
  if (!picked.length) return slide;
  let out: SlideElement[];
  if (move === 'front') out = [...els.filter((e) => !ids.has(e.id)), ...picked];
  else if (move === 'back') out = [...picked, ...els.filter((e) => !ids.has(e.id))];
  else {
    out = els;
    const step = move === 'forward' ? 1 : -1;
    const order = move === 'forward' ? [...out.keys()].reverse() : [...out.keys()];
    for (const i of order) {
      if (!ids.has(out[i].id)) continue;
      const j = i + step;
      if (j < 0 || j >= out.length || ids.has(out[j].id)) continue;
      [out[i], out[j]] = [out[j], out[i]];
    }
  }
  return { ...slide, elements: out, changed: true };
}

// ---------------------------------------------------------------- new content

export function newTextBox(deck: Deck, slide: Slide, x: Xfrm): SlideElement | null {
  return (
    fragment(
      deck,
      slide,
      `<p:sp><p:nvSpPr><p:cNvPr id="2" name="TextBox"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr>${xfrmXml(x)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr><p:txBody><a:bodyPr wrap="square" rtlCol="0"><a:spAutoFit/></a:bodyPr><a:lstStyle/><a:p><a:endParaRPr lang="en-US" dirty="0"/></a:p></p:txBody></p:sp>`,
    )[0] ?? null
  );
}

export const SHAPE_CHOICES: { prst: string; label: string }[] = [
  { prst: 'rect', label: 'Rectangle' },
  { prst: 'roundRect', label: 'Rounded rectangle' },
  { prst: 'ellipse', label: 'Ellipse' },
  { prst: 'triangle', label: 'Triangle' },
  { prst: 'diamond', label: 'Diamond' },
  { prst: 'hexagon', label: 'Hexagon' },
  { prst: 'star5', label: 'Star' },
  { prst: 'rightArrow', label: 'Arrow' },
  { prst: 'chevron', label: 'Chevron' },
  { prst: 'wedgeRoundRectCallout', label: 'Callout' },
  { prst: 'line', label: 'Line' },
  { prst: 'arrowLine', label: 'Line with arrow' },
];

export function newShape(deck: Deck, slide: Slide, prst: string, x: Xfrm): SlideElement | null {
  if (prst === 'line' || prst === 'arrowLine') {
    const arrow = prst === 'arrowLine' ? '<a:tailEnd type="triangle"/>' : '';
    return (
      fragment(
        deck,
        slide,
        `<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="2" name="Line"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr><p:spPr>${xfrmXml(x)}<a:prstGeom prst="line"><a:avLst/></a:prstGeom><a:ln w="28575"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill>${arrow}</a:ln></p:spPr></p:cxnSp>`,
      )[0] ?? null
    );
  }
  return (
    fragment(
      deck,
      slide,
      `<p:sp><p:nvSpPr><p:cNvPr id="2" name="Shape"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${xfrmXml(x)}<a:prstGeom prst="${esc(prst)}"><a:avLst/></a:prstGeom></p:spPr><p:style><a:lnRef idx="2"><a:schemeClr val="accent1"><a:shade val="50000"/></a:schemeClr></a:lnRef><a:fillRef idx="1"><a:schemeClr val="accent1"/></a:fillRef><a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></p:style><p:txBody><a:bodyPr rtlCol="0" anchor="ctr"/><a:lstStyle/><a:p><a:pPr algn="ctr"/><a:endParaRPr lang="en-US" dirty="0"/></a:p></p:txBody></p:sp>`,
    )[0] ?? null
  );
}

export function newPicture(deck: Deck, slide: Slide, mediaPart: string, x: Xfrm): SlideElement | null {
  return (
    fragment(
      deck,
      slide,
      `<p:pic><p:nvPicPr><p:cNvPr id="2" name="Picture"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="${MEDIA_REF}${esc(mediaPart)}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>${xfrmXml(x)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>`,
    )[0] ?? null
  );
}

/** Replace the plain text of a shape (used for notes-like quick edits and tests). */
export function plainParagraphs(texts: string[]): Paragraph[] {
  return texts.map((t) => ({
    items: t ? [{ kind: 'text' as const, text: t, props: {}, rPr: null, link: null }] : [],
    level: 0,
    props: {},
    pPr: null,
    endRPr: null,
    endSize: null,
  }));
}

// ---------------------------------------------------------------- align, rotate, flip

/** The axis-aligned box an element covers on the slide, taking its rotation into account. */
export function boundsOf(x: Xfrm): { x: number; y: number; w: number; h: number } {
  const t = ((x.rot % 360) + 360) % 360;
  const rad = (t * Math.PI) / 180;
  const c = Math.abs(Math.cos(rad));
  const s = Math.abs(Math.sin(rad));
  const w = x.w * c + x.h * s;
  const h = x.w * s + x.h * c;
  return { x: x.x + x.w / 2 - w / 2, y: x.y + x.h / 2 - h / 2, w, h };
}

export type AlignHow = 'left' | 'center' | 'right' | 'top' | 'middle' | 'bottom';

const moved = <T extends SlideElement>(el: T, dx: number, dy: number): T =>
  dx || dy ? withXfrm(el, { ...el.xfrm, x: el.xfrm.x + dx, y: el.xfrm.y + dy }) : el;

/**
 * Line the selected elements up, as PowerPoint's Arrange > Align: against each other when two
 * or more are selected, against the slide when one is.
 */
export function alignElements(slide: Slide, ids: ReadonlySet<string>, how: AlignHow, size: { cx: number; cy: number }): Slide {
  const picked = slide.elements.filter((e) => ids.has(e.id));
  if (!picked.length) return slide;
  const boxes = picked.map((e) => boundsOf(e.xfrm));
  const area =
    picked.length === 1
      ? { x: 0, y: 0, w: size.cx, h: size.cy }
      : (() => {
          const x = Math.min(...boxes.map((b) => b.x));
          const y = Math.min(...boxes.map((b) => b.y));
          return { x, y, w: Math.max(...boxes.map((b) => b.x + b.w)) - x, h: Math.max(...boxes.map((b) => b.y + b.h)) - y };
        })();
  const delta = (b: { x: number; y: number; w: number; h: number }): [number, number] => {
    switch (how) {
      case 'left':
        return [area.x - b.x, 0];
      case 'center':
        return [area.x + area.w / 2 - (b.x + b.w / 2), 0];
      case 'right':
        return [area.x + area.w - (b.x + b.w), 0];
      case 'top':
        return [0, area.y - b.y];
      case 'middle':
        return [0, area.y + area.h / 2 - (b.y + b.h / 2)];
      case 'bottom':
        return [0, area.y + area.h - (b.y + b.h)];
    }
  };
  let changed = false;
  const elements = slide.elements.map((e) => {
    if (!ids.has(e.id)) return e;
    const [dx, dy] = delta(boundsOf(e.xfrm));
    const rx = Math.round(dx);
    const ry = Math.round(dy);
    if (rx || ry) changed = true;
    return moved(e, rx, ry);
  });
  return changed ? { ...slide, elements, changed: true } : slide;
}

/**
 * Spread the selected elements with equal gaps between them, as PowerPoint's Distribute: between
 * the outermost two when three or more are selected, across the slide otherwise.
 */
export function distributeElements(slide: Slide, ids: ReadonlySet<string>, axis: 'h' | 'v', size: { cx: number; cy: number }): Slide {
  const picked = slide.elements.filter((e) => ids.has(e.id));
  if (!picked.length) return slide;
  const H = axis === 'h';
  const items = picked
    .map((e) => ({ e, b: boundsOf(e.xfrm) }))
    .sort((a, b) => (H ? a.b.x + a.b.w / 2 - (b.b.x + b.b.w / 2) : a.b.y + a.b.h / 2 - (b.b.y + b.b.h / 2)));
  const start = (b: { x: number; y: number }) => (H ? b.x : b.y);
  const len = (b: { w: number; h: number }) => (H ? b.w : b.h);
  let from: number;
  let to: number;
  if (items.length >= 3) {
    from = start(items[0].b);
    to = Math.max(...items.map((i) => start(i.b) + len(i.b)));
  } else {
    from = 0;
    to = H ? size.cx : size.cy;
  }
  const total = items.reduce((s, i) => s + len(i.b), 0);
  const gap = (to - from - total) / (items.length - 1 || 1);
  const target = new Map<string, number>();
  let pos = from;
  if (items.length === 1) pos = from + (to - from - total) / 2;
  for (const i of items) {
    target.set(i.e.id, Math.round(pos - start(i.b)));
    pos += len(i.b) + gap;
  }
  let changed = false;
  const elements = slide.elements.map((e) => {
    const d = target.get(e.id);
    if (!d) return e;
    changed = true;
    return H ? moved(e, d, 0) : moved(e, 0, d);
  });
  return changed ? { ...slide, elements, changed: true } : slide;
}

/** Tables and charts cannot be rotated or flipped in PowerPoint either. */
export const canTurn = (el: SlideElement) => el.type !== 'table' && el.type !== 'frame';

const norm = (deg: number) => {
  const r = ((deg % 360) + 360) % 360;
  return Math.abs(r - Math.round(r)) < 1e-9 ? Math.round(r) % 360 : r;
};

export function rotateElements(slide: Slide, ids: ReadonlySet<string>, by: number): Slide {
  return mapTurnable(slide, ids, (e) => withXfrm(e, { ...e.xfrm, rot: norm(e.xfrm.rot + by) }));
}

/** Mirror left-right ('h') or top-bottom ('v'). A turned shape is mirrored as it looks, so its angle reverses. */
export function flipElements(slide: Slide, ids: ReadonlySet<string>, axis: 'h' | 'v'): Slide {
  return mapTurnable(slide, ids, (e) =>
    withXfrm(e, {
      ...e.xfrm,
      rot: norm(-e.xfrm.rot),
      flipH: axis === 'h' ? !e.xfrm.flipH : e.xfrm.flipH,
      flipV: axis === 'v' ? !e.xfrm.flipV : e.xfrm.flipV,
    }),
  );
}

function mapTurnable(slide: Slide, ids: ReadonlySet<string>, fn: (e: SlideElement) => SlideElement): Slide {
  if (!slide.elements.some((e) => ids.has(e.id) && canTurn(e))) return slide;
  return { ...slide, elements: slide.elements.map((e) => (ids.has(e.id) && canTurn(e) ? fn(e) : e)), changed: true };
}

// ---------------------------------------------------------------- group

/** Why the selection cannot be grouped, or null when it can. */
export function groupProblem(els: SlideElement[]): string | null {
  if (els.length < 2) return 'Select two or more objects to group them.';
  if (els.some((e) => (e.type === 'shape' || e.type === 'picture') && e.ph)) return 'Placeholders cannot be grouped, as in PowerPoint.';
  if (els.some((e) => e.type === 'table' || e.type === 'frame')) return 'Tables and charts cannot be grouped, as in PowerPoint.';
  return null;
}

/**
 * Group the selected elements, in their stacking order, at the place of the topmost one. The
 * group's child space is the slide's own, so the children keep their coordinates.
 */
export function groupElements(slide: Slide, ids: ReadonlySet<string>): { slide: Slide; group: GroupEl } | null {
  const picked = slide.elements.filter((e) => ids.has(e.id));
  if (groupProblem(picked)) return null;
  const boxes = picked.map((e) => boundsOf(e.xfrm));
  const x = Math.min(...boxes.map((b) => b.x));
  const y = Math.min(...boxes.map((b) => b.y));
  const w = Math.max(...boxes.map((b) => b.x + b.w)) - x;
  const h = Math.max(...boxes.map((b) => b.y + b.h)) - y;
  const group: GroupEl = {
    type: 'group',
    id: newId(),
    name: 'Group',
    xfrm: { x, y, w, h, rot: 0, flipH: false, flipV: false },
    xml: null,
    owner: NEW_OWNER,
    changed: { xfrm: true },
    built: true,
    children: picked,
    child: { x, y, w: w || 1, h: h || 1 },
  };
  const last = Math.max(...picked.map((e) => slide.elements.indexOf(e)));
  const elements: SlideElement[] = [];
  slide.elements.forEach((e, i) => {
    if (i === last) elements.push(group);
    else if (!ids.has(e.id)) elements.push(e);
  });
  return { slide: { ...slide, elements, changed: true }, group };
}

/** The children of a group as slide elements, where they are drawn now (scale, turn and flip applied). */
export function ungroupedChildren(g: GroupEl): SlideElement[] {
  const sx = g.child.w ? g.xfrm.w / g.child.w : 1;
  const sy = g.child.h ? g.xfrm.h / g.child.h : 1;
  const gcx = g.xfrm.x + g.xfrm.w / 2;
  const gcy = g.xfrm.y + g.xfrm.h / 2;
  const rad = (g.xfrm.rot * Math.PI) / 180;
  const cos = Math.cos(rad);
  const sin = Math.sin(rad);
  const mirrored = g.xfrm.flipH !== g.xfrm.flipV;
  return g.children.map((c) => {
    const w = c.xfrm.w * sx;
    const h = c.xfrm.h * sy;
    // Centre of the child relative to the group's centre, in slide units, before the group turns.
    let dx = g.xfrm.x + (c.xfrm.x - g.child.x) * sx + w / 2 - gcx;
    let dy = g.xfrm.y + (c.xfrm.y - g.child.y) * sy + h / 2 - gcy;
    if (g.xfrm.flipH) dx = -dx;
    if (g.xfrm.flipV) dy = -dy;
    const cx = gcx + dx * cos - dy * sin;
    const cy = gcy + dx * sin + dy * cos;
    const xfrm: Xfrm = {
      x: Math.round(cx - w / 2),
      y: Math.round(cy - h / 2),
      w: Math.round(w),
      h: Math.round(h),
      rot: norm((mirrored ? -c.xfrm.rot : c.xfrm.rot) + g.xfrm.rot),
      flipH: c.xfrm.flipH !== g.xfrm.flipH,
      flipV: c.xfrm.flipV !== g.xfrm.flipV,
    };
    // A shape filled "like its group" keeps the colour it shows now.
    const fill = c.type === 'shape' && c.xml && hasGroupFill(c.xml) ? { fill: true as const } : {};
    return { ...c, xfrm, changed: { ...c.changed, xfrm: true, ...fill } } as SlideElement;
  });
}

function hasGroupFill(node: Element): boolean {
  const spPr = Array.from(node.children).find((k) => k.localName === 'spPr');
  return !!spPr && Array.from(spPr.children).some((k) => k.localName === 'grpFill');
}

export function ungroupElements(slide: Slide, ids: ReadonlySet<string>): { slide: Slide; ids: string[] } | null {
  const groups = slide.elements.filter((e): e is GroupEl => ids.has(e.id) && e.type === 'group');
  if (!groups.length) return null;
  const out: string[] = [];
  const elements = slide.elements.flatMap((e) => {
    if (!ids.has(e.id) || e.type !== 'group') return [e];
    const kids = ungroupedChildren(e);
    out.push(...kids.map((k) => k.id));
    return kids;
  });
  return { slide: { ...slide, elements, changed: true }, ids: out };
}

// ---------------------------------------------------------------- tables

const TABLE_STYLE = '{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}'; // Medium Style 2 - Accent 1, PowerPoint's default

/** A new table like PowerPoint's Insert > Table: header row, banded rows, default style. */
export function newTable(deck: Deck, slide: Slide, rows: number, cols: number, x: Xfrm): SlideElement | null {
  rows = Math.max(1, Math.min(MAX_TABLE, Math.floor(rows)));
  cols = Math.max(1, Math.min(MAX_TABLE, Math.floor(cols)));
  const cw = Math.round(x.w / cols);
  const rh = 370840; // PowerPoint's row height for 18 pt text
  const cell = '<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="en-US" dirty="0"/></a:p></a:txBody><a:tcPr/></a:tc>';
  const grid = Array.from({ length: cols }, () => `<a:gridCol w="${cw}"/>`).join('');
  const trs = Array.from({ length: rows }, () => `<a:tr h="${rh}">${cell.repeat(cols)}</a:tr>`).join('');
  const frame = { ...x, w: cw * cols, h: rh * rows };
  return (
    fragment(
      deck,
      slide,
      `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="2" name="Table"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="${Math.round(frame.x)}" y="${Math.round(frame.y)}"/><a:ext cx="${frame.w}" cy="${frame.h}"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr firstRow="1" bandRow="1"><a:tableStyleId>${TABLE_STYLE}</a:tableStyleId></a:tblPr><a:tblGrid>${grid}</a:tblGrid>${trs}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>`,
    )[0] ?? null
  );
}

/** PowerPoint allows 75 rows and columns; Pinax stops at the same place. */
export const MAX_TABLE = 75;

export type TableEdit =
  | { kind: 'insertRow'; at: number; like: number }
  | { kind: 'deleteRow'; row: number }
  | { kind: 'insertColumn'; at: number; like: number }
  | { kind: 'deleteColumn'; col: number };

/**
 * Change the rows or columns of a table. The table's XML is edited and read back (so its style
 * follows the new shape); text typed since the last save is carried over cell by cell. Returns
 * null when the edit is refused (the last row or column, or past PowerPoint's limit).
 */
export function editTable(deck: Deck, slide: Slide, el: TableEl, edit: TableEdit): TableEl | null {
  if (!el.xml) return null;
  const node = el.xml.cloneNode(true) as Element;
  const tbl = node.getElementsByTagNameNS(NS.a, 'tbl')[0];
  if (!tbl) return null;
  const size = tableSize(tbl);
  let from: CellFrom | null;
  if (edit.kind === 'insertRow') from = size.rows >= MAX_TABLE ? null : insertRow(tbl, edit.at, edit.like);
  else if (edit.kind === 'deleteRow') from = deleteRow(tbl, edit.row);
  else if (edit.kind === 'insertColumn') from = size.cols >= MAX_TABLE ? null : insertColumn(tbl, edit.at, edit.like);
  else from = deleteColumn(tbl, edit.col);
  if (!from) return null;
  const xml = new XMLSerializer().serializeToString(node);
  const tree = parseXml(`<p:spTree ${HEAD}>${xml}</p:spTree>`).documentElement;
  const read = readFragment(deck, slide, tree, el.owner)[0];
  if (!read || read.type !== 'table') return null;
  const textChanged = el.rows.some((r) => r.cells.some((c) => c.changed));
  const rows = read.rows.map((row, r) => ({
    ...row,
    cells: row.cells.map((cell, c) => {
      const src = from!(r, c);
      const old = src ? el.rows[src[0]]?.cells[src[1]] : undefined;
      return old?.changed ? { ...cell, text: old.text, changed: true as const } : cell;
    }),
  }));
  const w = read.cols.reduce((s, v) => s + v, 0);
  const h = read.rows.reduce((s, r) => s + r.h, 0);
  return {
    ...read,
    id: el.id,
    rows,
    xfrm: { ...el.xfrm, w: w || el.xfrm.w, h: h || el.xfrm.h },
    changed: { ...el.changed, xfrm: true, ...(textChanged ? { cells: true as const } : {}) },
  };
}

// ---------------------------------------------------------------- charts

/** A new chart frame with PowerPoint's sample data (written as a real chart when saved). */
export function newChart(deck: Deck, slide: Slide, data: ChartData, x: Xfrm): FrameEl | null {
  const el = fragment(
    deck,
    slide,
    `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="2" name="Chart"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="${Math.round(x.x)}" y="${Math.round(x.y)}"/><a:ext cx="${Math.round(x.w)}" cy="${Math.round(x.h)}"/></p:xfrm><a:graphic><a:graphicData uri="${NS.c}"><c:chart xmlns:c="${NS.c}" r:id="rIdChart"/></a:graphicData></a:graphic></p:graphicFrame>`,
  )[0];
  if (!el || el.type !== 'frame') return null;
  return { ...el, kind: 'chart', label: data.title ? `Chart: ${data.title}` : 'Chart', chart: data, chartDoc: null, chartPart: null, changed: { chart: true } };
}

/** A chart with new data (and title), to be written as a new chart part on save. */
export function withChartData(el: FrameEl, data: ChartData): FrameEl {
  return { ...el, chart: data, label: data.title ? `Chart: ${data.title}` : 'Chart', changed: { ...el.changed, chart: true } };
}
