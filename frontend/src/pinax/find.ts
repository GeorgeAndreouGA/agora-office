/**
 * Find and Replace across a presentation, as PowerPoint's Home > Replace: the text of every
 * shape, table cell and grouped shape on every slide, and the speaker notes. A match may run
 * across differently formatted runs; the replacement takes the format of the first. Fields
 * (slide numbers, dates) and line breaks are never matched into.
 */
import type { GroupEl, Paragraph, Slide, SlideElement, TableEl, TextBody } from './model';

export interface FindOptions {
  matchCase?: boolean;
  wholeWord?: boolean;
}

/** Where a match is: a slide, then an element (with a path into groups), a cell, or the notes. */
export interface Hit {
  slide: number;
  /** Top-level element id; null for the notes. */
  el: string | null;
  /** Ids of grouped children below `el`, outermost first. */
  path: string[];
  cell: [number, number] | null;
  para: number;
  start: number;
  length: number;
}

const OBJ = '￼'; // stands in for a line break or field: never part of a match
const WORD = /[\p{L}\p{N}_]/u;

/** The searchable text of a paragraph. */
export function paragraphText(p: Paragraph): string {
  return p.items.map((i) => (i.kind === 'text' ? i.text : OBJ)).join('');
}

function fold(s: string, matchCase: boolean): string {
  if (matchCase) return s;
  // Fold each UTF-16 unit on its own so offsets stay the same as in the original text.
  let out = '';
  for (const ch of s) {
    const l = ch.toLowerCase();
    out += l.length === ch.length ? l : ch;
  }
  return out;
}

/** Start offsets of `query` in `text`. */
export function matchesIn(text: string, query: string, opts: FindOptions = {}): number[] {
  if (!query || query.includes(OBJ)) return [];
  const hay = fold(text, !!opts.matchCase);
  const needle = fold(query, !!opts.matchCase);
  const out: number[] = [];
  let i = hay.indexOf(needle);
  while (i >= 0) {
    const before = i > 0 ? text[i - 1] : '';
    const after = text[i + needle.length] ?? '';
    const ok = !opts.wholeWord || ((!before || !WORD.test(before)) && (!after || !WORD.test(after)));
    if (ok) {
      out.push(i);
      i = hay.indexOf(needle, i + needle.length);
    } else i = hay.indexOf(needle, i + 1);
  }
  return out;
}

/** Replace `length` characters at `start` of a paragraph's text, keeping the first run's format. */
export function replaceInParagraph(p: Paragraph, start: number, length: number, text: string): Paragraph {
  const end = start + length;
  let pos = 0;
  let placed = false;
  const items: Paragraph['items'] = [];
  for (const it of p.items) {
    const len = it.kind === 'text' ? it.text.length : 1;
    const a = pos;
    const b = pos + len;
    pos = b;
    if (it.kind !== 'text' || b <= start || a >= end) {
      // An empty match at the end of a run lands in the next text run, or here at the boundary.
      if (!placed && length === 0 && it.kind === 'text' && a === start) {
        items.push({ ...it, text: text + it.text });
        placed = true;
        continue;
      }
      items.push(it);
      continue;
    }
    const from = Math.max(start, a) - a;
    const to = Math.min(end, b) - a;
    const next = it.text.slice(0, from) + (placed ? '' : text) + it.text.slice(to);
    placed = true;
    if (next) items.push({ ...it, text: next });
  }
  return { ...p, items };
}

function bodyHits(body: TextBody | null, query: string, opts: FindOptions, at: Omit<Hit, 'para' | 'start' | 'length'>): Hit[] {
  if (!body) return [];
  const out: Hit[] = [];
  body.paragraphs.forEach((p, para) => {
    for (const start of matchesIn(paragraphText(p), query, opts)) out.push({ ...at, para, start, length: query.length });
  });
  return out;
}

function elementHits(el: SlideElement, slide: number, top: string, path: string[], query: string, opts: FindOptions): Hit[] {
  if (el.type === 'shape') return bodyHits(el.text, query, opts, { slide, el: top, path, cell: null });
  if (el.type === 'table') {
    return el.rows.flatMap((row, r) =>
      row.cells.flatMap((cell, c) => (cell.merged ? [] : bodyHits(cell.text, query, opts, { slide, el: top, path, cell: [r, c] }))),
    );
  }
  if (el.type === 'group') return el.children.flatMap((ch) => elementHits(ch, slide, top, [...path, ch.id], query, opts));
  return [];
}

/** Every match in the presentation, in reading order: slide by slide, objects then notes. */
export function findAll(slides: readonly Slide[], query: string, opts: FindOptions = {}): Hit[] {
  if (!query) return [];
  const out: Hit[] = [];
  slides.forEach((s, i) => {
    if (s.opaque) return;
    for (const el of s.elements) out.push(...elementHits(el, i, el.id, [], query, opts));
    (s.notes ?? []).forEach((line, para) => {
      for (const start of matchesIn(line, query, opts)) out.push({ slide: i, el: null, path: [], cell: null, para, start, length: query.length });
    });
  });
  return out;
}

// ---------------------------------------------------------------- replacing

function replaceBody(body: TextBody, edits: { para: number; start: number; length: number }[], text: string): TextBody {
  const paragraphs = [...body.paragraphs];
  // Last to first, so earlier offsets stay right.
  for (const e of [...edits].sort((a, b) => b.para - a.para || b.start - a.start)) {
    const p = paragraphs[e.para];
    if (p) paragraphs[e.para] = replaceInParagraph(p, e.start, e.length, text);
  }
  return { ...body, paragraphs };
}

function replaceInElement(el: SlideElement, hits: Hit[], depth: number, text: string): SlideElement {
  if (el.type === 'group') {
    const g = el as GroupEl;
    let touched = false;
    const children = g.children.map((ch) => {
      const mine = hits.filter((h) => h.path[depth] === ch.id);
      if (!mine.length) return ch;
      touched = true;
      return replaceInElement(ch, mine, depth + 1, text);
    });
    // A group with edited children is written from them (see the writer).
    return touched ? { ...g, children, built: true } : g;
  }
  if (el.type === 'shape' && el.text) {
    return { ...el, text: replaceBody(el.text, hits, text), changed: { ...el.changed, text: true } };
  }
  if (el.type === 'table') {
    const t = el as TableEl;
    const rows = t.rows.map((row, r) => ({
      ...row,
      cells: row.cells.map((cell, c) => {
        const mine = hits.filter((h) => h.cell && h.cell[0] === r && h.cell[1] === c);
        return mine.length ? { ...cell, text: replaceBody(cell.text, mine, text), changed: true as const } : cell;
      }),
    }));
    return { ...t, rows, changed: { ...t.changed, cells: true } };
  }
  return el;
}

/** Apply replacements (all from one search, so their offsets agree) and return the new slides. */
export function replaceHits(slides: readonly Slide[], hits: readonly Hit[], text: string): Slide[] {
  return slides.map((s, i) => {
    const mine = hits.filter((h) => h.slide === i);
    if (!mine.length || s.opaque) return s;
    const elements = s.elements.map((el) => {
      const hs = mine.filter((h) => h.el === el.id);
      return hs.length ? replaceInElement(el, hs, 0, text) : el;
    });
    const noteHits = mine.filter((h) => h.el === null);
    let notes = s.notes;
    if (noteHits.length && notes) {
      notes = [...notes];
      for (const h of [...noteHits].sort((a, b) => b.para - a.para || b.start - a.start)) {
        const line = notes[h.para];
        notes[h.para] = line.slice(0, h.start) + text + line.slice(h.start + h.length);
      }
    }
    return { ...s, elements, notes, ...(noteHits.length ? { notesChanged: true as const } : {}), changed: true };
  });
}
