/**
 * Raw worksheet XML, for the parts of a sheet ExcelJS does not read or write in full
 * (filter criteria, notes formatting...). Reading works on the file that was opened; writing
 * patches the file ExcelJS has just saved. Both go by sheet name, so a sheet renamed in the
 * editor is followed through the name map the caller passes.
 */
import { strFromU8, strToU8, unzipSync, zipSync, type Zippable } from 'fflate';

const NS_MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const NS_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const NS_PKG_REL = 'http://schemas.openxmlformats.org/package/2006/relationships';

export interface CellRange {
  startRow: number;
  startColumn: number;
  endRow: number;
  endColumn: number;
}

/** "AB" -> 27 (0-based: 27 means column AB is the 28th). Returns -1 for anything else. */
export function columnIndex(letters: string): number {
  if (!/^[A-Za-z]{1,3}$/.test(letters)) return -1;
  let n = 0;
  for (const ch of letters.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n - 1;
}

/** 0 -> "A", 27 -> "AB". */
export function columnLetters(index: number): string {
  let n = index + 1;
  let s = '';
  while (n > 0) {
    const r = (n - 1) % 26;
    s = String.fromCharCode(65 + r) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

/** Excel's grid limits: 1,048,576 rows by 16,384 columns (XFD). */
export const MAX_ROW = 1_048_575;
export const MAX_COLUMN = 16_383;

/**
 * "B2:D10", "$B$2:$D$10", "C5" (one cell), "A:C" (whole columns) or "2:4" (whole rows) -> 0-based
 * range. Returns null for anything malformed or outside Excel's grid. Corners may come in either order.
 */
export function parseRange(ref: string | null | undefined): CellRange | null {
  if (!ref) return null;
  const parts = ref.replace(/\$/g, '').trim().split(':');
  if (parts.length < 1 || parts.length > 2) return null;
  const cell = (s: string) => {
    const m = /^([A-Za-z]{1,3})?(\d{1,7})?$/.exec(s);
    if (!m || (!m[1] && !m[2])) return null;
    return { col: m[1] ? columnIndex(m[1]) : null, row: m[2] ? Number(m[2]) - 1 : null };
  };
  const a = cell(parts[0]);
  const b = cell(parts[1] ?? parts[0]);
  if (!a || !b) return null;
  // A lone "A" or "5" is not a reference; whole columns and rows need both ends ("A:A", "5:5").
  if (parts.length === 1 && (a.col === null || a.row === null)) return null;
  // Both ends must be the same kind: cells, whole columns or whole rows.
  if ((a.col === null) !== (b.col === null) || (a.row === null) !== (b.row === null)) return null;
  const r1 = a.row ?? 0;
  const r2 = b.row ?? MAX_ROW;
  const c1 = a.col ?? 0;
  const c2 = b.col ?? MAX_COLUMN;
  if ([r1, r2].some((r) => r < 0 || r > MAX_ROW) || [c1, c2].some((c) => c < 0 || c > MAX_COLUMN)) return null;
  return {
    startRow: Math.min(r1, r2),
    endRow: Math.max(r1, r2),
    startColumn: Math.min(c1, c2),
    endColumn: Math.max(c1, c2),
  };
}

/** 0-based range -> "B2:D10" ("C5" for one cell). */
export function formatRange(r: CellRange): string {
  const a = `${columnLetters(r.startColumn)}${r.startRow + 1}`;
  const b = `${columnLetters(r.endColumn)}${r.endRow + 1}`;
  return a === b ? a : `${a}:${b}`;
}

export function escapeXml(s: string): string {
  return s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

/** Sheet name -> its part name ("xl/worksheets/sheet1.xml"), from workbook.xml and its relationships. */
export function sheetParts(files: Record<string, Uint8Array>): Map<string, string> {
  const out = new Map<string, string>();
  const wb = files['xl/workbook.xml'];
  const rels = files['xl/_rels/workbook.xml.rels'];
  if (!wb || !rels) return out;
  const p = new DOMParser();
  const wbDoc = p.parseFromString(strFromU8(wb), 'application/xml');
  const relDoc = p.parseFromString(strFromU8(rels), 'application/xml');
  const targets = new Map<string, string>();
  for (const r of Array.from(relDoc.getElementsByTagNameNS(NS_PKG_REL, 'Relationship'))) {
    const t = r.getAttribute('Target') ?? '';
    targets.set(r.getAttribute('Id') ?? '', t.startsWith('/') ? t.slice(1) : `xl/${t}`.replace(/\/\.\//g, '/'));
  }
  for (const s of Array.from(wbDoc.getElementsByTagNameNS(NS_MAIN, 'sheet'))) {
    const target = targets.get(s.getAttributeNS(NS_REL, 'id') ?? '');
    if (target) out.set(s.getAttribute('name') ?? '', target);
  }
  return out;
}

/** Parsed XML of every worksheet in a workbook, by sheet name. Unreadable sheets are left out. Never throws. */
export function readSheetDocs(bytes: Uint8Array): Map<string, Document> {
  const out = new Map<string, Document>();
  try {
    const files = unzipSync(bytes, {
      filter: (f) => /^xl\/(workbook\.xml|_rels\/workbook\.xml\.rels|worksheets\/[^/]+\.xml)$/i.test(f.name),
    });
    for (const [name, part] of sheetParts(files)) {
      const data = files[part];
      if (!data) continue;
      const doc = new DOMParser().parseFromString(strFromU8(data), 'application/xml');
      if (doc.getElementsByTagName('parsererror').length) continue;
      out.set(name, doc);
    }
  } catch {
    /* not a readable workbook: nothing extra to import */
  }
  return out;
}

/** Direct children of an element with the given local name (namespace prefixes ignored). */
export function childrenNamed(el: Element, local: string): Element[] {
  return Array.from(el.children).filter((c) => c.localName === local);
}

/**
 * Rewrite worksheet parts of a saved workbook by sheet name. `patch` gets the sheet's XML text and
 * returns the new text (or the same text to leave it). Returns the original bytes when nothing changed.
 */
export function patchSheets(saved: Uint8Array, patch: (sheetName: string, xml: string) => string): Uint8Array {
  return patchPackage(saved, (pkg) => {
    for (const [name, part] of pkg.sheets) {
      const xml = pkg.read(part);
      if (xml !== undefined) pkg.write(part, patch(name, xml));
    }
  });
}

/** Parsed xl/styles.xml of a workbook, or null. Never throws. */
export function readStylesDoc(bytes: Uint8Array): Document | null {
  try {
    const files = unzipSync(bytes, { filter: (f) => f.name === 'xl/styles.xml' });
    const data = files['xl/styles.xml'];
    if (!data) return null;
    const doc = new DOMParser().parseFromString(strFromU8(data), 'application/xml');
    return doc.getElementsByTagName('parsererror').length ? null : doc;
  } catch {
    return null;
  }
}

export interface PackageEditor {
  /** Sheet name -> part name. */
  sheets: Map<string, string>;
  read(part: string): string | undefined;
  write(part: string, xml: string): void;
}

/**
 * Edit text parts of a saved package in one pass. Returns the original bytes when nothing
 * changed, or when they cannot be read.
 */
export function patchPackage(saved: Uint8Array, edit: (pkg: PackageEditor) => void): Uint8Array {
  let files: Record<string, Uint8Array>;
  try {
    files = unzipSync(saved);
  } catch {
    return saved;
  }
  let changed = false;
  edit({
    sheets: sheetParts(files),
    read: (part) => (files[part] ? strFromU8(files[part]) : undefined),
    write: (part, xml) => {
      const before = files[part] ? strFromU8(files[part]) : undefined;
      if (before === xml) return;
      files[part] = strToU8(xml);
      changed = true;
    },
  });
  if (!changed) return saved;
  const zipped: Zippable = {};
  if (files['[Content_Types].xml']) zipped['[Content_Types].xml'] = files['[Content_Types].xml'];
  for (const [n, d] of Object.entries(files)) if (n !== '[Content_Types].xml') zipped[n] = d;
  return zipSync(zipped, { level: 6 });
}
