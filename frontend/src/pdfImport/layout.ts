/**
 * From positioned text to a document: lines, paragraphs, headings, lists and pictures.
 *
 * A PDF only says where each piece of text is drawn. This step rebuilds what a word processor
 * needs: text that flows. Lines follow the order the PDF draws them in (for Word, LibreOffice and
 * Greek Office PDFs that is reading order, columns included); a page whose order is scrambled is
 * read top to bottom instead. Wrapped lines are joined into paragraphs, a font clearly larger than
 * the body text makes a heading, "1." / "a)" / "•" at the start of a line makes a list item, and
 * text repeated in the top or bottom margin of most pages (running headers, page numbers) is left
 * out. Nothing here is positioned: the result reflows when it is edited.
 */
import type {
  Align,
  Block,
  ConversionStats,
  DocModel,
  ListDef,
  ListFormat,
  ListLevel,
  PdfImage,
  PdfPage,
  PdfTextItem,
  Run,
} from './model';

interface Line {
  page: number;
  items: PdfTextItem[];
  /** Separator before each item (index 0 unused): '', ' ' or '\t'. */
  seps: string[];
  left: number;
  right: number;
  baseline: number;
  size: number;
  rtl: boolean;
  text: string;
  /** Edges of the column the line sits in, from the lines it overlaps. */
  colLeft: number;
  colRight: number;
}

interface Marker {
  format: ListFormat;
  /** Number or letter index; 0 for bullets. */
  value: number;
  /** "." or ")" after a number, or the bullet character. */
  suffix: string;
  /** Characters of line text the marker and its spacing take. */
  length: number;
  x: number;
  textX: number;
}

interface Draft {
  kind: 'heading' | 'paragraph' | 'listItem';
  page: number;
  lines: Line[];
  size: number;
  marker?: Marker;
  /** Left edge of the lines after the first. */
  contLeft?: number;
  top: number;
}

type Placed = Draft | { kind: 'image'; page: number; top: number; image: PdfImage; scan: boolean };

const median = (xs: number[], fallback: number) => {
  if (!xs.length) return fallback;
  const s = [...xs].sort((a, b) => a - b);
  return s[Math.floor(s.length / 2)];
};
const percentile = (xs: number[], p: number, fallback: number) => {
  if (!xs.length) return fallback;
  const s = [...xs].sort((a, b) => a - b);
  return s[Math.min(s.length - 1, Math.max(0, Math.round((s.length - 1) * p)))];
};
const clamp = (v: number, lo: number, hi: number) => Math.min(hi, Math.max(lo, v));
const roundHalf = (v: number) => Math.round(v * 2) / 2;

/** Char-weighted most common value. */
function mode<T>(pairs: [T, number][], fallback: T): T {
  const m = new Map<T, number>();
  for (const [k, w] of pairs) m.set(k, (m.get(k) ?? 0) + w);
  let best = fallback;
  let bestW = -1;
  for (const [k, w] of m) if (w > bestW) [best, bestW] = [k, w];
  return best;
}

// ------------------------------------------------------------------------------------- lines

function sameBaseline(line: { baseline: number; size: number }, item: PdfTextItem) {
  return Math.abs(item.baseline - line.baseline) <= 0.45 * Math.max(line.size, item.size);
}

function finishLine(page: number, raw: PdfTextItem[]): Line {
  // One space for any run of whitespace, so line text and run text count characters alike.
  const items = raw.map((i) => ({ ...i, text: i.text.replace(/\s+/g, ' ') }));
  const rtl = items.filter((i) => i.rtl).reduce((n, i) => n + i.text.length, 0) * 2 > items.reduce((n, i) => n + i.text.length, 0);
  const sorted = [...items].sort((a, b) => (rtl ? b.x + b.width - (a.x + a.width) : a.x - b.x));
  const size = mode(sorted.map((i) => [roundHalf(i.size), i.text.trim().length] as [number, number]), sorted[0].size);
  // The baseline of the line's own text, not of a superscript.
  const main = sorted.filter((i) => i.size >= size * 0.85);
  const baseline = mode(main.map((i) => [Math.round(i.baseline * 4) / 4, i.text.length] as [number, number]), sorted[0].baseline);
  sorted[0] = { ...sorted[0], text: sorted[0].text.trimStart() };
  const seps = [''];
  let text = sorted[0].text;
  for (let k = 1; k < sorted.length; k++) {
    const prev = sorted[k - 1];
    const cur = sorted[k];
    const gap = rtl ? prev.x - (cur.x + cur.width) : cur.x - (prev.x + prev.width);
    let sep = '';
    if (gap > 2.5 * size) sep = '\t';
    else if (/\s$/.test(prev.text) || /^\s/.test(cur.text)) sep = '';
    else if (gap > 0.18 * size || (cur.spaceBefore && gap > 0.05 * size)) sep = ' ';
    seps.push(sep);
    text += sep + cur.text;
  }
  const left = Math.min(...sorted.map((i) => i.x));
  const right = Math.max(...sorted.map((i) => i.x + i.width));
  return { page, items: sorted, seps, left, right, baseline, size, rtl, text, colLeft: left, colRight: right };
}

/** Group a page's text items into lines, in the order the PDF draws them. */
/** Control characters (PDF.js gives NUL for a glyph it cannot map) read as spaces. */
// eslint-disable-next-line no-control-regex
const CONTROL = /[\u0000-\u0008\u000B\u000C\u000E-\u001F\u007F]/g;

function cleanItems(items: PdfTextItem[]): PdfTextItem[] {
  const out: PdfTextItem[] = [];
  let space = false;
  for (const item of items) {
    const text = item.text.replace(CONTROL, ' ');
    if (!text.trim()) {
      space = true;
      continue;
    }
    out.push({ ...item, text, spaceBefore: item.spaceBefore || space || /^\s/.test(text) });
    space = /\s$/.test(text);
  }
  return out;
}

function pageLines(page: PdfPage, index: number): Line[] {
  const drafts: { items: PdfTextItem[]; baseline: number; size: number; right: number; left: number }[] = [];
  for (const item of cleanItems(page.items)) {
    const last = drafts[drafts.length - 1];
    let target = null;
    if (last && sameBaseline(last, item) && item.x >= last.right - 0.5 * Math.max(item.size, last.size)) {
      target = last;
    } else {
      // A piece drawn out of order (a list number drawn after its text, a superscript).
      for (let k = drafts.length - 2; k >= Math.max(0, drafts.length - 4); k--) {
        const d = drafts[k];
        if (sameBaseline(d, item) && (item.x >= d.right - 1 || item.x + item.width <= d.left + 1)) {
          target = d;
          break;
        }
      }
    }
    if (target) {
      target.items.push(item);
      target.right = Math.max(target.right, item.x + item.width);
      target.left = Math.min(target.left, item.x);
      if (item.size > target.size) target.size = item.size;
    } else {
      drafts.push({ items: [item], baseline: item.baseline, size: item.size, right: item.x + item.width, left: item.x });
    }
  }
  let lines = drafts.map((d) => finishLine(index, d.items));

  // A scrambled drawing order shows as lines that jump back up within the same column.
  let jumps = 0;
  for (let k = 1; k < lines.length; k++) {
    const a = lines[k - 1];
    const b = lines[k];
    if (b.baseline < a.baseline - 0.5 * a.size && Math.min(a.right, b.right) > Math.max(a.left, b.left)) jumps++;
  }
  if (jumps > Math.max(2, lines.length * 0.15)) {
    lines = [...lines].sort((a, b) => (Math.abs(a.baseline - b.baseline) < 0.3 * a.size ? a.left - b.left : a.baseline - b.baseline));
  }

  // Column edges: the extent of the lines each line shares horizontal space with. The right edge
  // comes from lines of the same size where there are enough of them: a heading may run wider
  // than a list or a quotation set in from the right beneath it.
  for (const l of lines) {
    let lo = l.left;
    let hi = l.right;
    let hiSame = l.right;
    let same = 0;
    for (const o of lines) {
      if (o === l) continue;
      const overlap = Math.min(l.right, o.right) - Math.max(l.left, o.left);
      if (overlap > 0.5 * Math.min(l.right - l.left, o.right - o.left)) {
        lo = Math.min(lo, o.left);
        hi = Math.max(hi, o.right);
        if (Math.abs(o.size - l.size) <= Math.max(0.6, 0.12 * l.size)) {
          hiSame = Math.max(hiSame, o.right);
          same++;
        }
      }
    }
    l.colLeft = lo;
    l.colRight = same >= 3 ? hiSame : hi;
  }
  return lines;
}

// ------------------------------------------------------------------- headers, footers, markers

const PAGE_NUMBER = /^(?:(?:page|p\.|σελίδα|σελ\.)\s*)?\d{1,4}(?:\s*(?:of|\/|από|-)\s*\d{1,4})?$|^[-–—]\s*\d{1,4}\s*[-–—]$/i;

/** Lines in the page margins that repeat on most pages, and lone page numbers there. */
function headerFooterLines(pages: Line[][], heights: number[]): Set<Line> {
  const band = (l: Line) => {
    const h = heights[l.page];
    if (l.baseline - l.size < h * 0.085) return 'top';
    if (l.baseline > h * 0.915) return 'bottom';
    return null;
  };
  const key = (l: Line) => `${band(l)}|${l.text.toLowerCase().replace(/\d+/g, '#').replace(/\s+/g, ' ').trim()}`;
  const seen = new Map<string, Set<number>>();
  for (const lines of pages) {
    for (const l of lines) {
      if (!band(l)) continue;
      const k = key(l);
      if (!seen.has(k)) seen.set(k, new Set());
      seen.get(k)!.add(l.page);
    }
  }
  const textPages = pages.filter((p) => p.length).length;
  const out = new Set<Line>();
  for (const lines of pages) {
    for (const l of lines) {
      if (!band(l)) continue;
      // On two pages a header must be on both; on more, on at least three and 40% of them.
      const need = textPages <= 2 ? 2 : Math.max(3, Math.ceil(textPages * 0.4));
      const repeated = seen.get(key(l))!.size >= need;
      if (repeated || PAGE_NUMBER.test(l.text.trim())) out.add(l);
    }
  }
  return out;
}

/** Symbol / Wingdings bullets arrive as private-use characters. */
const PUA_BULLETS: Record<string, string> = {
  '\uf0b7': '•',
  '\uf0a7': '▪',
  '\uf0a8': '•',
  '\uf076': '❖',
  '\uf0d8': '➢',
  '\uf0fc': '✓',
  '\uf06e': '■',
  '\uf06c': '●',
  '\uf0e8': '➔',
};
// (Any private-use character counts: some PDF writers number their own codes for bullet glyphs.)
const BULLET_RE = /^([•●○◦▪▫■□‣⁃∙·\-–—*➢➤►▶✓✔→❖◆◇♦\ue000-\uf8ff])(\s+)/;
const NUMBER_RE = /^\(?(\d{1,3})([.)])(\s+)/;
const LETTER_RE = /^\(?([a-zA-Z])([.)])(\s+)/;

function detectMarker(line: Line): Marker | null {
  const t = line.text;
  let format: ListFormat;
  let value = 0;
  let suffix: string;
  let len: number;
  let m = NUMBER_RE.exec(t);
  if (m) {
    format = 'decimal';
    value = Number(m[1]);
    suffix = m[2];
    len = m[0].length;
  } else if ((m = BULLET_RE.exec(t))) {
    format = 'bullet';
    suffix = PUA_BULLETS[m[1]] ?? (m[1] >= '\ue000' && m[1] <= '\uf8ff' ? '•' : m[1] === '-' || m[1] === '*' ? '–' : m[1]);
    len = m[0].length;
  } else if ((m = LETTER_RE.exec(t))) {
    const lower = m[1] === m[1].toLowerCase();
    format = lower ? 'lowerLetter' : 'upperLetter';
    value = m[1].toLowerCase().charCodeAt(0) - 96;
    suffix = m[2];
    len = m[0].length;
  } else {
    return null;
  }
  const markerText = t.slice(0, len).trim();
  const first = line.items[0];
  let textX: number;
  if (line.items.length > 1 && first.text.trim() === markerText) {
    textX = line.items[1].x;
  } else {
    // Marker and text in one piece: estimate where the text starts.
    textX = first.x + (first.width * Math.min(len, first.text.length)) / Math.max(1, first.text.length);
  }
  return { format, value, suffix, length: len, x: line.left, textX: Math.max(textX, line.left + 0.5 * line.size) };
}

// ------------------------------------------------------------------------------------ blocks

/**
 * Two list markers at one level: they start at the same place, or their text does and the markers
 * differ by about a digit (numbers set flush right: " 9." and "10.").
 */
function sameLevel(a: Marker, b: Marker, size: number): boolean {
  if (Math.abs(a.x - b.x) < 4) return true;
  return Math.abs(a.textX - b.textX) < 3 && Math.abs(a.x - b.x) < 1.2 * size;
}

/**
 * Did the line run to the edge of its column, so that the next line carries on its paragraph?
 * Word processors wrap when the next word does not fit, so the test is whether the next line's
 * first word would have fitted in the space left; a line close to the edge counts as full too.
 */
function isFull(line: Line, next?: Line): boolean {
  const width = line.colRight - line.colLeft;
  if (line.right >= line.colRight - Math.max(2.5 * line.size, 0.08 * width)) return true;
  if (!next) return false;
  const first = next.items[0];
  const word = /^\S+/.exec(first.text)?.[0] ?? '';
  const wordWidth = (first.width * word.length) / Math.max(1, first.text.length);
  return line.right + 0.25 * line.size + wordWidth > line.colRight - 1;
}

function joinLineText(a: string, b: string): string {
  if (/\p{L}-$/u.test(a) && /^\p{L}/u.test(b)) return '';
  return ' ';
}

export interface LayoutOptions {
  /** Body size override for tests; otherwise the most common size. */
  bodySize?: number;
}

/** Some writers draw footnotes before the text: a first run that sits below all the rest goes last. */
function footnotesLast(lines: Line[]): Line[] {
  for (let early = 1; early <= lines.length * 0.4; early++) {
    const rest = lines.slice(early);
    const floor = Math.max(...rest.map((l) => l.baseline));
    if (lines.slice(0, early).every((l) => l.baseline > floor)) return [...rest, ...lines.slice(0, early)];
  }
  return lines;
}

export function layout(pages: PdfPage[], options: LayoutOptions = {}): DocModel {
  const stats: ConversionStats = {
    pages: pages.length,
    pagesWithoutText: 0,
    images: 0,
    headerFooterLines: 0,
    rotatedItems: pages.reduce((n, p) => n + p.rotatedItems, 0),
  };
  const allLines = pages.map((p, i) => pageLines(p, i));
  const dropped = headerFooterLines(
    allLines,
    pages.map((p) => p.height),
  );
  stats.headerFooterLines = dropped.size;
  const linesByPage = allLines.map((ls) => footnotesLast(ls.filter((l) => !dropped.has(l))));
  const bodyLines = linesByPage.flat();

  const items = bodyLines.flatMap((l) => l.items);
  const bodySize =
    options.bodySize ?? mode(items.map((i) => [roundHalf(i.size), i.text.trim().length] as [number, number]), 11);
  const bodyFamily = mode(
    items.filter((i) => i.font.family).map((i) => [i.font.family as string, i.text.trim().length] as [string, number]),
    null as string | null,
  );

  // How far apart consecutive lines of one paragraph are, as a multiple of the font size.
  const leads: number[] = [];
  for (const lines of linesByPage) {
    for (let k = 1; k < lines.length; k++) {
      const a = lines[k - 1];
      const b = lines[k];
      const dy = b.baseline - a.baseline;
      if (Math.abs(a.size - b.size) < 0.5 && dy > 0.5 * a.size && dy < 2.5 * a.size && Math.abs(a.left - b.left) < 2 * a.size) {
        leads.push(dy / a.size);
      }
    }
  }
  const lead = clamp(median(leads, 1.2), 1, 2);

  const isHeadingSize = (size: number) => size >= bodySize * 1.15 && size - bodySize >= 1.5;

  // Page geometry for the Word document, from where the text sits.
  const first = pages.find((_, i) => linesByPage[i].length) ?? pages[0];
  const pageW = first?.width ?? 595;
  const pageH = first?.height ?? 842;
  const marginLeft = clamp(percentile(bodyLines.map((l) => l.left), 0.05, 72), 18, 144);
  const marginRight = clamp(pageW - percentile(bodyLines.map((l) => l.right), 0.95, pageW - 72), 18, 144);
  const marginTop = clamp(percentile(bodyLines.map((l) => l.baseline - l.size), 0.03, 72), 18, 144);
  const marginBottom = clamp(pageH - percentile(bodyLines.map((l) => l.baseline), 0.97, pageH - 72), 18, 144);
  const textWidth = Math.max(72, pageW - marginLeft - marginRight);
  const textHeight = Math.max(72, pageH - marginTop - marginBottom);

  // Lines into blocks, page by page.
  const placed: Placed[] = [];
  linesByPage.forEach((lines, pageIndex) => {
    const pageBlocks: Draft[] = [];
    for (const line of lines) {
      const heading = isHeadingSize(line.size);
      const marker = heading ? null : detectMarker(line);
      const cur = pageBlocks[pageBlocks.length - 1];
      if (cur && !marker && continues(cur, line, heading)) {
        if (cur.lines.length === 1) cur.contLeft = line.left;
        cur.lines.push(line);
        continue;
      }
      pageBlocks.push({
        kind: heading ? 'heading' : marker ? 'listItem' : 'paragraph',
        page: pageIndex,
        lines: [line],
        size: line.size,
        marker: marker ?? undefined,
        top: line.baseline - line.size,
      });
    }

    // Pictures go where they stand on the page.
    const page = pages[pageIndex];
    const noText = lines.length === 0;
    if (noText) stats.pagesWithoutText++;
    const merged: Placed[] = [...pageBlocks];
    for (const image of page.images) {
      if (image.width < 6 || image.height < 6) continue;
      // A picture under the whole page behind real text is a background or the scan of an OCR'd page.
      if (!noText && image.width * image.height >= 0.85 * page.width * page.height) continue;
      const at = merged.findIndex((b) => b.top >= image.top - 1);
      const entry: Placed = { kind: 'image', page: pageIndex, top: image.top, image, scan: noText };
      if (at < 0) merged.push(entry);
      else merged.splice(at, 0, entry);
    }
    placed.push(...merged);
  });

  function continues(cur: Draft, line: Line, heading: boolean): boolean {
    const prev = cur.lines[cur.lines.length - 1];
    const s = Math.max(prev.size, line.size);
    if (heading !== (cur.kind === 'heading')) return false;
    // Mixed sizes within one paragraph are common (a run set a point smaller); headings are told
    // apart by size class above, so this only has to catch a clearly different text block.
    if (Math.abs(line.size - cur.size) > Math.max(0.6, 0.12 * cur.size)) return false;
    const dy = line.baseline - prev.baseline;
    if (dy <= 0.3 * s || dy > lead * s * 1.45 + 1) return false;
    if (cur.kind === 'heading') return cur.lines.length < 6;
    if (!isFull(prev, line)) return false;
    if (cur.kind === 'listItem') {
      const m = cur.marker!;
      return line.left > m.x + 0.4 * s && Math.abs(line.left - (cur.contLeft ?? m.textX)) <= Math.max(4, 0.8 * s);
    }
    if (cur.lines.length === 1) {
      const indent = prev.left - line.left;
      return indent >= -Math.max(3, 0.4 * s) && indent <= 6 * s;
    }
    return Math.abs(line.left - cur.contLeft!) <= Math.max(3, 0.4 * s);
  }

  // A paragraph that runs on over a page break is one paragraph.
  const flowing: Placed[] = [];
  for (const b of placed) {
    const prev = flowing[flowing.length - 1];
    if (
      prev &&
      prev.kind !== 'image' &&
      b.kind === 'paragraph' &&
      prev.page + 1 === b.page &&
      (prev.kind === 'paragraph' || prev.kind === 'listItem') &&
      Math.abs(prev.size - b.size) <= 0.6 &&
      isFull(prev.lines[prev.lines.length - 1], b.lines[0]) &&
      !/[.!?:;…"”»)\]]$/.test(prev.lines[prev.lines.length - 1].text.trim()) &&
      (prev.kind === 'paragraph' || Math.abs(b.lines[0].left - (prev.contLeft ?? prev.marker!.textX)) <= Math.max(4, 0.8 * b.size))
    ) {
      prev.lines.push(...b.lines);
      continue;
    }
    flowing.push(b);
  }

  // Heading levels: sizes within about 12% of each other are one level.
  const headingDrafts = flowing.filter((b): b is Draft => b.kind === 'heading');
  for (const h of headingDrafts) {
    const text = h.lines.map((l) => l.text).join(' ');
    if (h.lines.length > 3 || text.length > 250) h.kind = 'paragraph'; // large print, not a heading
  }
  const sizes = [...new Set(headingDrafts.filter((h) => h.kind === 'heading').map((h) => roundHalf(h.size)))].sort((a, b) => b - a);
  const clusters: number[][] = [];
  for (const s of sizes) {
    const c = clusters[clusters.length - 1];
    if (c && s >= c[0] * 0.88) c.push(s);
    else clusters.push([s]);
  }
  const levelOf = (size: number) => {
    const i = clusters.findIndex((c) => c.includes(roundHalf(size)));
    return Math.min(3, Math.max(1, i + 1)) as 1 | 2 | 3;
  };
  const headingInfo = clusters.slice(0, 3).map((c, i) => {
    const members = headingDrafts.filter((h) => h.kind === 'heading' && levelOf(h.size) === i + 1);
    const its = members.flatMap((h) => h.lines.flatMap((l) => l.items));
    const chars = its.reduce((n, it) => n + it.text.length, 0);
    const boldChars = its.filter((it) => it.font.bold).reduce((n, it) => n + it.text.length, 0);
    return {
      size: mode(its.map((it) => [roundHalf(it.size), it.text.length] as [number, number]), c[0]),
      bold: boldChars * 2 >= chars,
    };
  });

  // Lists: consecutive items, by indent level; numbered only when the numbers really count up.
  const lists: ListDef[] = [];
  const literal = new Set<Draft>();
  const levelOfItem = new Map<Draft, number>();
  const listOf = new Map<Draft, number>();
  let run: Draft[] = [];
  const flush = () => {
    if (!run.length) return;
    const reps: Marker[] = [];
    for (const it of run) {
      if (!reps.some((r) => sameLevel(r, it.marker!, it.size))) reps.push(it.marker!);
    }
    reps.sort((a, b) => a.x - b.x);
    const lvl = (it: Draft) => Math.min(2, reps.findIndex((r) => sameLevel(r, it.marker!, it.size)));
    const levels: (ListLevel | undefined)[] = [];
    const next: (number | undefined)[] = [];
    let ok = true;
    for (const it of run) {
      const L = lvl(it);
      const m = it.marker!;
      const def = levels[L];
      if (!def) {
        levels[L] = {
          format: m.format,
          suffix: m.suffix,
          start: m.format === 'bullet' ? 1 : m.value,
          indentLeft: Math.max(0, m.textX - it.lines[0].colLeft),
          hanging: Math.max(6, m.textX - m.x),
        };
      } else if (def.format !== m.format || (m.format !== 'bullet' && def.suffix !== m.suffix)) {
        ok = false;
      }
      if (m.format !== 'bullet') {
        if (next[L] !== undefined && m.value !== next[L]) ok = false;
        next[L] = m.value + 1;
      }
      next.length = L + 1; // deeper levels start again
      levelOfItem.set(it, L);
    }
    const letters = run.every((it) => it.marker!.format === 'lowerLetter' || it.marker!.format === 'upperLetter');
    if (letters && run.length < 2) ok = false; // "A. Smith" is a name, not a list
    if (!ok || levels.some((l) => !l)) {
      for (const it of run) literal.add(it);
    } else {
      const id = lists.length + 1;
      lists.push({ id, levels: levels as ListLevel[] });
      for (const it of run) listOf.set(it, id);
    }
    run = [];
  };
  // A different kind of marker at the top level, or numbering that starts again, begins a new
  // list: a bulleted list straight after a numbered one is two lists, not one broken one.
  const startsList = (b: Draft) => {
    const top = run[0]?.marker;
    const m = b.marker!;
    if (!top || !sameLevel(top, m, b.size)) return false;
    if (m.format !== top.format || (m.format !== 'bullet' && m.suffix !== top.suffix)) return true;
    return m.format !== 'bullet' && m.value === 1;
  };
  for (const b of flowing) {
    if (b.kind !== 'listItem') flush();
    else {
      if (startsList(b)) flush();
      run.push(b);
    }
  }
  flush();

  // Out to blocks.
  const blocks: Block[] = [];
  for (const b of flowing) {
    if (b.kind === 'image') {
      stats.images++;
      let w = b.image.width;
      let h = b.image.height;
      const maxH = b.scan ? textHeight : textHeight * 1.5;
      const scale = Math.min(1, textWidth / w, maxH / h);
      w *= scale;
      h *= scale;
      const centre = b.image.x + b.image.width / 2;
      const centred = Math.abs(centre - (marginLeft + textWidth / 2)) < textWidth * 0.06;
      blocks.push({
        kind: 'image',
        image: b.image,
        width: w,
        height: h,
        align: centred ? 'center' : 'left',
        indentLeft: centred ? 0 : clamp(b.image.x - marginLeft, 0, Math.max(0, textWidth - w)),
      });
      continue;
    }
    const isList = b.kind === 'listItem' && !literal.has(b);
    const runs = toRuns(b, bodyFamily, isList ? b.marker!.length : 0);
    if (!runs.length) continue;
    if (b.kind === 'heading') {
      blocks.push({ kind: 'heading', level: levelOf(b.size), runs, align: alignOf(b) });
    } else if (isList) {
      const lvl = levelOfItem.get(b) ?? 0;
      const def = lists[listOf.get(b)! - 1].levels[lvl];
      blocks.push({ kind: 'listItem', list: listOf.get(b)!, level: lvl, runs, indentLeft: def.indentLeft, hanging: def.hanging, size: b.size });
    } else {
      const colLeft = Math.min(...b.lines.map((l) => l.colLeft));
      const firstLeft = b.lines[0].left;
      let indentLeft: number;
      let firstLine: number;
      if (b.kind === 'listItem') {
        // A list we could not number: keep its marker as text and hang the lines after it.
        indentLeft = b.marker!.textX - colLeft;
        firstLine = -(b.marker!.textX - b.marker!.x);
      } else {
        const cont = b.lines.length > 1 ? b.contLeft! : firstLeft;
        indentLeft = cont - colLeft;
        firstLine = firstLeft - cont;
      }
      const tiny = 0.5 * b.size;
      blocks.push({
        kind: 'paragraph',
        runs,
        align: b.kind === 'listItem' ? 'left' : alignOf(b),
        indentLeft: indentLeft > tiny ? indentLeft : 0,
        firstLine: Math.abs(firstLine) > tiny ? firstLine : 0,
        size: b.size,
      });
    }
  }

  return {
    blocks,
    lists,
    page: { width: pageW, height: pageH, marginTop, marginRight, marginBottom, marginLeft },
    body: { size: bodySize, family: bodyFamily },
    headings: headingInfo.length ? headingInfo : [{ size: roundHalf(bodySize * 1.45), bold: true }],
    stats,
  };
}

function alignOf(b: Draft): Align {
  const lines = b.lines;
  const centred = (l: Line, last: boolean) => {
    const w = l.colRight - l.colLeft;
    const lgap = l.left - l.colLeft;
    const rgap = l.colRight - l.right;
    return lgap > 6 && Math.abs(lgap - rgap) <= Math.max(4, 0.04 * w) && (last || l.right - l.left < 0.92 * w);
  };
  if (lines.every((l, i) => centred(l, i === lines.length - 1))) return 'center';
  if (lines.length === 1) {
    const l = lines[0];
    if (Math.abs(l.colRight - l.right) <= 3 && l.left - l.colLeft > 0.3 * (l.colRight - l.colLeft)) return 'right';
    return 'left';
  }
  if (lines.length >= 3 && lines.slice(0, -1).every((l) => Math.abs(l.colRight - l.right) <= Math.max(1.5, 0.008 * (l.colRight - l.colLeft)))) {
    return 'both';
  }
  return 'left';
}

/** The block's text as formatted runs, without its list marker when it becomes a numbered list. */
function toRuns(b: Draft, bodyFamily: string | null, skipChars: number): Run[] {
  const runs: Run[] = [];
  const push = (text: string, r: Omit<Run, 'text'>) => {
    if (!text) return;
    const last = runs[runs.length - 1];
    if (
      last &&
      last.bold === r.bold &&
      last.italic === r.italic &&
      last.size === r.size &&
      last.family === r.family &&
      last.superscript === r.superscript
    ) {
      last.text += text;
    } else {
      runs.push({ text, ...r });
    }
  };
  let prevText = '';
  b.lines.forEach((line, li) => {
    line.items.forEach((it, k) => {
      // A line ending in a hyphen joins the next without a space; the hyphen stays (it may be real).
      const sep = k === 0 ? (li === 0 ? '' : joinLineText(prevText.trimEnd(), it.text)) : line.seps[k];
      const text = it.text;
      const superscript = it.size < 0.85 * line.size && it.baseline < line.baseline - 0.2 * line.size;
      const fmt: Omit<Run, 'text'> = {
        bold: it.font.bold,
        italic: it.font.italic,
        size: superscript || Math.abs(it.size - b.size) <= 0.6 ? null : roundHalf(it.size),
        family: it.font.family && it.font.family !== bodyFamily ? it.font.family : null,
        superscript,
      };
      // Separators take the formatting of the text before them.
      if (sep && runs.length) runs[runs.length - 1].text += sep;
      else if (sep) push(sep, fmt);
      push(text, fmt);
      prevText = text;
    });
  });

  // Drop the list marker ("1. ", "• ") from the front.
  let skip = skipChars;
  while (skip > 0 && runs.length) {
    const r = runs[0];
    if (r.text.length <= skip) {
      skip -= r.text.length;
      runs.shift();
    } else {
      r.text = r.text.slice(skip);
      skip = 0;
    }
  }
  if (runs.length) runs[0].text = runs[0].text.replace(/^\s+/, '');
  if (runs.length) runs[runs.length - 1].text = runs[runs.length - 1].text.replace(/\s+$/, '');
  for (const r of runs) r.text = r.text.replace(/ {2,}/g, ' ');
  // A line break between runs can leave a space at the end of one and the start of the next.
  for (let k = 1; k < runs.length; k++) if (runs[k - 1].text.endsWith(' ')) runs[k].text = runs[k].text.replace(/^ +/, '');
  return runs.filter((r) => r.text);
}
