/**
 * ExcelJS only finds cell notes at the part names Excel itself uses (xl/comments1.xml and
 * xl/drawings/vmlDrawing1.vml, linked as "../comments1.xml"), and fails to open the whole workbook
 * when a sheet links its notes anywhere else, as openpyxl ("xl/comments/comment1.xml") and some
 * other tools do. This moves such parts to the names ExcelJS expects before it reads the file.
 * Links to note parts that do not exist are dropped (the notes were already lost).
 */
import { strFromU8, strToU8, unzipSync, zipSync, type Zippable } from 'fflate';
import { sheetParts } from './sheetxml';

const REL_COMMENTS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments';
const REL_VML = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing';

function resolve(baseDir: string, target: string): string {
  const parts = (target.startsWith('/') ? target.slice(1) : `${baseDir}/${target}`).split('/');
  const out: string[] = [];
  for (const p of parts) {
    if (p === '..') out.pop();
    else if (p && p !== '.') out.push(p);
  }
  return out.join('/');
}

/** Bytes with note parts at ExcelJS's names, or null when nothing needed changing. */
export function withCanonicalNoteParts(bytes: Uint8Array): Uint8Array | null {
  let files: Record<string, Uint8Array>;
  try {
    files = unzipSync(bytes);
  } catch {
    return null;
  }
  const relNames = Object.keys(files).filter((n) => /^xl\/worksheets\/_rels\/[^/]+\.xml\.rels$/.test(n));
  const used = new Set(Object.keys(files));
  const next = (pattern: (i: number) => string) => {
    let i = 1;
    while (used.has(pattern(i))) i++;
    used.add(pattern(i));
    return i;
  };
  let changed = false;
  const moves: [string, string][] = [];
  for (const relName of relNames) {
    let xml = strFromU8(files[relName]);
    const before = xml;
    xml = xml.replace(/<Relationship\b[^>]*\/>/g, (rel) => {
      const type = /Type="([^"]*)"/.exec(rel)?.[1];
      if (type !== REL_COMMENTS && type !== REL_VML) return rel;
      const target = /Target="([^"]*)"/.exec(rel)?.[1] ?? '';
      const part = resolve('xl/worksheets', target);
      if (!files[part]) return ''; // a link to nothing: ExcelJS would fail on it
      const canonical = type === REL_COMMENTS ? /^xl\/comments\d+\.xml$/.test(part) : /^xl\/drawings\/vmlDrawing\d+\.vml$/.test(part);
      const relTarget = (p: string) => `../${p.replace(/^xl\//, '')}`;
      if (canonical) return target === relTarget(part) ? rel : rel.replace(/Target="[^"]*"/, `Target="${relTarget(part)}"`);
      const dest = type === REL_COMMENTS ? `xl/comments${next((i) => `xl/comments${i}.xml`)}.xml` : `xl/drawings/vmlDrawing${next((i) => `xl/drawings/vmlDrawing${i}.vml`)}.vml`;
      moves.push([part, dest]);
      return rel.replace(/Target="[^"]*"/, `Target="${relTarget(dest)}"`);
    });
    if (xml !== before) {
      files[relName] = strToU8(xml);
      changed = true;
    }
  }
  for (const [from, to] of moves) {
    if (!files[from]) continue;
    files[to] = files[from];
    // The same part may be linked from two sheets; keep the original as well in that case.
    if (!moves.some(([f, t]) => f === from && t !== to)) delete files[from];
  }
  if (!changed) return null;
  const zipped: Zippable = {};
  if (files['[Content_Types].xml']) zipped['[Content_Types].xml'] = files['[Content_Types].xml'];
  for (const [n, d] of Object.entries(files)) if (n !== '[Content_Types].xml') zipped[n] = d;
  return zipSync(zipped, { level: 6 });
}

const NS_PKG_REL = 'http://schemas.openxmlformats.org/package/2006/relationships';

/**
 * Cell notes of every sheet, read from the comments parts directly: ExcelJS drops the text of
 * notes stored as plain <t> (rather than rich-text runs), as openpyxl and LibreOffice write them.
 * Returns sheet name -> [{ row, col, text }] (0-based). Never throws.
 */
export function readNotes(bytes: Uint8Array, sheets: Map<string, string>): Map<string, { row: number; col: number; text: string }[]> {
  const out = new Map<string, { row: number; col: number; text: string }[]>();
  let files: Record<string, Uint8Array>;
  try {
    files = unzipSync(bytes, { filter: (f) => /^xl\/(worksheets\/_rels\/.*\.rels|.*comment[^/]*\.xml|comments\/.*\.xml)$/i.test(f.name) });
  } catch {
    return out;
  }
  const parser = new DOMParser();
  for (const [name, part] of sheets) {
    const dir = part.slice(0, part.lastIndexOf('/'));
    const relsName = `${dir}/_rels/${part.slice(dir.length + 1)}.rels`;
    if (!files[relsName]) continue;
    const rels = parser.parseFromString(strFromU8(files[relsName]), 'application/xml');
    const rel = Array.from(rels.getElementsByTagNameNS(NS_PKG_REL, 'Relationship')).find((r) => r.getAttribute('Type') === REL_COMMENTS);
    const target = rel?.getAttribute('Target');
    if (!target) continue;
    const data = files[resolve(dir, target)];
    if (!data) continue;
    const doc = parser.parseFromString(strFromU8(data), 'application/xml');
    if (doc.getElementsByTagName('parsererror').length) continue;
    const list: { row: number; col: number; text: string }[] = [];
    for (const c of Array.from(doc.getElementsByTagNameNS('*', 'comment'))) {
      const m = /^\$?([A-Za-z]{1,3})\$?(\d+)$/.exec(c.getAttribute('ref') ?? '');
      if (!m) continue;
      let col = 0;
      for (const ch of m[1].toUpperCase()) col = col * 26 + (ch.charCodeAt(0) - 64);
      const textEl = Array.from(c.children).find((e) => e.localName === 'text');
      if (!textEl) continue;
      // Phonetic runs (<rPh>) are reading aids, not the note's text.
      const text = Array.from(textEl.getElementsByTagNameNS('*', 't'))
        .filter((t) => t.parentElement?.localName !== 'rPh')
        .map((t) => t.textContent ?? '')
        .join('')
        .replace(/\r\n?/g, '\n');
      if (text.trim()) list.push({ row: Number(m[2]) - 1, col: col - 1, text });
    }
    if (list.length) out.set(name, list);
  }
  return out;
}

/** readNotes for a whole workbook file (finds its sheets itself). Null when the file cannot be read. */
export function readWorkbookNotes(bytes: Uint8Array): Map<string, { row: number; col: number; text: string }[]> | null {
  try {
    const files = unzipSync(bytes, { filter: (f) => f.name === 'xl/workbook.xml' || f.name === 'xl/_rels/workbook.xml.rels' });
    const sheets = sheetParts(files);
    return sheets.size ? readNotes(bytes, sheets) : null;
  } catch {
    return null;
  }
}
