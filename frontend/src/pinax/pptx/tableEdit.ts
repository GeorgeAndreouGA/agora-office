/**
 * Row and column edits on a DrawingML table (<a:tbl>), as PowerPoint's Table Layout does them:
 * insert above/below/left/right, delete. Works on a copy of the table's XML; Pinax then reads
 * the result back, so table-style banding, header rows and borders follow the new shape.
 *
 * Merged cells stay consistent: a row or column inserted inside a merge joins it, and deleting
 * the first row or column of a merge hands it (and its text) to the next one.
 *
 * Every edit returns `from`: for a cell of the new table, the cell of the old table it came from
 * (null for a new cell), so text the user typed but has not saved yet can be carried over.
 */
import { NS } from './xml';

export type CellFrom = (r: number, c: number) => [number, number] | null;

const A = NS.a;
const kidsA = (el: Element, local: string) => Array.from(el.children).filter((k) => k.namespaceURI === A && k.localName === local);
const flag = (el: Element, name: string) => el.getAttribute(name) === '1' || el.getAttribute(name) === 'true';
const span = (el: Element, name: string) => Math.max(1, Number(el.getAttribute(name)) || 1);
const setSpan = (el: Element, name: string, n: number) => (n > 1 ? el.setAttribute(name, String(n)) : el.removeAttribute(name));

function rows(tbl: Element): Element[][] {
  return kidsA(tbl, 'tr').map((tr) => kidsA(tr, 'tc'));
}

function grid(tbl: Element): Element {
  let g = kidsA(tbl, 'tblGrid')[0];
  if (!g) {
    g = tbl.ownerDocument.createElementNS(A, 'a:tblGrid');
    tbl.insertBefore(g, kidsA(tbl, 'tr')[0] ?? null);
  }
  return g;
}

/** An empty cell shaped like `tpl`: same cell properties and paragraph look, no text. */
function emptyLike(tpl: Element): Element {
  const doc = tpl.ownerDocument;
  const tc = tpl.cloneNode(true) as Element;
  for (const a of ['rowSpan', 'gridSpan', 'vMerge', 'hMerge']) tc.removeAttribute(a);
  const body = kidsA(tc, 'txBody')[0];
  if (body) {
    const firstP = kidsA(body, 'p')[0];
    const pPr = firstP ? kidsA(firstP, 'pPr')[0] : undefined;
    const rPr = firstP ? (kidsA(firstP, 'r').map((r) => kidsA(r, 'rPr')[0]).find(Boolean) ?? kidsA(firstP, 'endParaRPr')[0]) : undefined;
    for (const p of kidsA(body, 'p')) body.removeChild(p);
    const p = doc.createElementNS(A, 'a:p');
    if (pPr) p.appendChild(pPr.cloneNode(true));
    const end = doc.createElementNS(A, 'a:endParaRPr');
    if (rPr) for (const at of Array.from(rPr.attributes)) end.setAttribute(at.name, at.value);
    if (rPr) for (const k of Array.from(rPr.children)) end.appendChild(k.cloneNode(true));
    end.removeAttribute('dirty');
    p.appendChild(end);
    body.appendChild(p);
  } else {
    const b = doc.createElementNS(A, 'a:txBody');
    b.appendChild(doc.createElementNS(A, 'a:bodyPr'));
    b.appendChild(doc.createElementNS(A, 'a:lstStyle'));
    const p = doc.createElementNS(A, 'a:p');
    p.appendChild(doc.createElementNS(A, 'a:endParaRPr'));
    b.appendChild(p);
    tc.insertBefore(b, tc.firstChild);
  }
  return tc;
}

/** Table size in rows and grid columns. */
export function tableSize(tbl: Element): { rows: number; cols: number } {
  return { rows: kidsA(tbl, 'tr').length, cols: kidsA(grid(tbl), 'gridCol').length };
}

/** Insert a row so that it becomes row `at` (0 = top, rows = bottom), styled like row `like`. */
export function insertRow(tbl: Element, at: number, like: number): CellFrom {
  const trs = kidsA(tbl, 'tr');
  if (!trs.length) return () => null;
  const n = trs.length;
  at = Math.max(0, Math.min(n, at));
  like = Math.max(0, Math.min(n - 1, like));
  const cells = rows(tbl);
  const tpl = trs[like];
  const tr = tpl.cloneNode(false) as Element;
  for (const k of Array.from(tpl.children)) if (!(k.namespaceURI === A && k.localName === 'tc')) tr.appendChild(k.cloneNode(true));
  const tcs = cells[like];
  const ext = kidsA(tr, 'extLst')[0] ?? null;
  tcs.forEach((src, c) => {
    const tc = emptyLike(src);
    // Keep the row's horizontal merges, so the row has the same shape as its neighbour.
    if (flag(src, 'hMerge')) tc.setAttribute('hMerge', '1');
    else if (span(src, 'gridSpan') > 1) setSpan(tc, 'gridSpan', span(src, 'gridSpan'));
    // Inside a vertical merge (the cell below is covered): join it.
    const below = cells[at]?.[c];
    if (at > 0 && at < n && below && flag(below, 'vMerge')) {
      tc.setAttribute('vMerge', '1');
      for (let r = at - 1; r >= 0; r--) {
        const o = cells[r][c];
        if (o && !flag(o, 'vMerge')) {
          setSpan(o, 'rowSpan', span(o, 'rowSpan') + 1);
          break;
        }
      }
    }
    tr.insertBefore(tc, ext);
  });
  tbl.insertBefore(tr, trs[at] ?? kidsA(tbl, 'extLst')[0] ?? null);
  return (r, c) => (r === at ? null : [r < at ? r : r - 1, c]);
}

/** Delete row `r`. Refused (null) for the last row: delete the table instead. */
export function deleteRow(tbl: Element, r: number): CellFrom | null {
  const trs = kidsA(tbl, 'tr');
  if (trs.length <= 1 || r < 0 || r >= trs.length) return null;
  const cells = rows(tbl);
  const moved = new Map<number, number>(); // column -> origin moved down from row r
  cells[r].forEach((tc, c) => {
    if (flag(tc, 'vMerge')) {
      for (let k = r - 1; k >= 0; k--) {
        const o = cells[k][c];
        if (o && !flag(o, 'vMerge')) {
          setSpan(o, 'rowSpan', span(o, 'rowSpan') - 1);
          break;
        }
      }
    } else if (span(tc, 'rowSpan') > 1) {
      const next = cells[r + 1]?.[c];
      if (!next) return;
      if (flag(tc, 'hMerge')) {
        // Part of a wider merge: the merge's first cell moves down; this one just follows.
        next.removeAttribute('vMerge');
        setSpan(next, 'rowSpan', span(tc, 'rowSpan') - 1);
        return;
      }
      // The cell under it takes over the merge, with the text.
      const cols = span(tc, 'gridSpan');
      for (let k = c; k < c + cols; k++) cells[r + 1][k]?.removeAttribute('vMerge');
      setSpan(next, 'rowSpan', span(tc, 'rowSpan') - 1);
      setSpan(next, 'gridSpan', cols);
      next.removeAttribute('hMerge');
      const body = kidsA(tc, 'txBody')[0];
      const old = kidsA(next, 'txBody')[0];
      if (body) {
        if (old) next.replaceChild(body.cloneNode(true), old);
        else next.insertBefore(body.cloneNode(true), next.firstChild);
      }
      moved.set(c, r);
    }
  });
  trs[r].parentNode!.removeChild(trs[r]);
  return (nr, c) => {
    if (nr === r && moved.has(c)) return [r, c];
    return [nr < r ? nr : nr + 1, c];
  };
}

/** Insert a grid column so that it becomes column `at`, styled like column `like`. */
export function insertColumn(tbl: Element, at: number, like: number): CellFrom {
  const g = grid(tbl);
  const gcs = kidsA(g, 'gridCol');
  if (!gcs.length) return () => null;
  const n = gcs.length;
  at = Math.max(0, Math.min(n, at));
  like = Math.max(0, Math.min(n - 1, like));
  const gc = gcs[like].cloneNode(true) as Element;
  // A gridCol's extLst carries a column id (a16:colId) that must stay unique: drop it from the copy.
  for (const e of Array.from(gc.children)) gc.removeChild(e);
  g.insertBefore(gc, gcs[at] ?? null);
  for (const tcs of rows(tbl)) {
    const src = tcs[like];
    if (!src) continue;
    const tc = emptyLike(src);
    if (flag(src, 'vMerge')) tc.setAttribute('vMerge', '1');
    else if (span(src, 'rowSpan') > 1) setSpan(tc, 'rowSpan', span(src, 'rowSpan'));
    const right = tcs[at];
    if (at > 0 && at < n && right && flag(right, 'hMerge')) {
      tc.setAttribute('hMerge', '1');
      for (let c = at - 1; c >= 0; c--) {
        const o = tcs[c];
        if (o && !flag(o, 'hMerge')) {
          setSpan(o, 'gridSpan', span(o, 'gridSpan') + 1);
          break;
        }
      }
    }
    const tr = tcs[0].parentNode as Element;
    tr.insertBefore(tc, tcs[at] ?? kidsA(tr, 'extLst')[0] ?? null);
  }
  return (r, c) => (c === at ? null : [r, c < at ? c : c - 1]);
}

/** Delete grid column `c`. Refused (null) for the last column: delete the table instead. */
export function deleteColumn(tbl: Element, c: number): CellFrom | null {
  const g = grid(tbl);
  const gcs = kidsA(g, 'gridCol');
  if (gcs.length <= 1 || c < 0 || c >= gcs.length) return null;
  const moved = new Set<number>(); // rows whose merge origin moved right from column c
  const all = rows(tbl);
  all.forEach((tcs, r) => {
    const tc = tcs[c];
    if (!tc) return;
    if (flag(tc, 'hMerge')) {
      for (let k = c - 1; k >= 0; k--) {
        const o = tcs[k];
        if (o && !flag(o, 'hMerge')) {
          setSpan(o, 'gridSpan', span(o, 'gridSpan') - 1);
          break;
        }
      }
    } else if (span(tc, 'gridSpan') > 1) {
      const next = tcs[c + 1];
      if (next) {
        next.removeAttribute('hMerge');
        setSpan(next, 'gridSpan', span(tc, 'gridSpan') - 1);
        if (flag(tc, 'vMerge')) next.setAttribute('vMerge', '1');
        else {
          next.removeAttribute('vMerge');
          const down = span(tc, 'rowSpan');
          setSpan(next, 'rowSpan', down);
          // The rows it covers now hang off the new first column of the merge.
          for (let k = r + 1; k < r + down; k++) all[k]?.[c + 1]?.removeAttribute('hMerge');
        }
        const body = kidsA(tc, 'txBody')[0];
        const old = kidsA(next, 'txBody')[0];
        if (body) {
          if (old) next.replaceChild(body.cloneNode(true), old);
          else next.insertBefore(body.cloneNode(true), next.firstChild);
        }
        moved.add(r);
      }
    }
    tc.parentNode!.removeChild(tc);
  });
  g.removeChild(gcs[c]);
  return (r, nc) => {
    if (nc === c && moved.has(r)) return [r, c];
    return [r, nc < c ? nc : nc + 1];
  };
}
