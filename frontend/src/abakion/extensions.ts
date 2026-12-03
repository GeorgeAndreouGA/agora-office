/**
 * Worksheet extensions (the <extLst> at the end of a sheet) kept across a save.
 *
 * ExcelJS rebuilds every sheet and drops the extensions it does not know: sparklines, the newer
 * half of data bars and icon sets, x14 data validations and conditional formats. They are plain
 * XML that refers to cells by address, so they are captured from the opened file and written back
 * into the same sheet after ExcelJS has saved.
 *
 * An extension that links to another part (r:id: slicers, timelines...) is not restorable, since
 * that part is not kept; gateFile counts those as lossy instead (see sheetExtensionLoss).
 */
import { strFromU8, strToU8, unzipSync, zipSync, type Zippable } from 'fflate';

const NS_MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const NS_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const NS_PKG_REL = 'http://schemas.openxmlformats.org/package/2006/relationships';

/** Sheet name -> its part name, read from workbook.xml and its relationships. */
function sheetParts(files: Record<string, Uint8Array>): Map<string, string> {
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

function rootExtLst(doc: Document): Element | null {
  const root = doc.documentElement;
  for (const c of Array.from(root.children)) if (c.localName === 'extLst') return c;
  return null;
}

function linksElsewhere(ext: Element): boolean {
  for (const el of [ext, ...Array.from(ext.getElementsByTagName('*'))]) {
    for (const a of Array.from(el.attributes)) if (a.namespaceURI === NS_REL) return true;
  }
  return false;
}

/** Restorable extensions of each sheet in a workbook, by sheet name. Never throws. */
export function captureSheetExtensions(bytes: Uint8Array): Map<string, { uri: string; xml: string }[]> {
  const out = new Map<string, { uri: string; xml: string }[]>();
  try {
    const files = unzipSync(bytes, { filter: (f) => /^xl\/(workbook\.xml|_rels\/workbook\.xml\.rels|worksheets\/[^/]+\.xml)$/i.test(f.name) });
    const ser = new XMLSerializer();
    for (const [name, part] of sheetParts(files)) {
      const data = files[part];
      if (!data) continue;
      const doc = new DOMParser().parseFromString(strFromU8(data), 'application/xml');
      if (doc.getElementsByTagName('parsererror').length) continue;
      const lst = rootExtLst(doc);
      if (!lst) continue;
      const exts = Array.from(lst.children)
        .filter((e) => e.localName === 'ext' && !linksElsewhere(e))
        .map((e) => ({ uri: e.getAttribute('uri') ?? '', xml: ser.serializeToString(e) }));
      if (exts.length) out.set(name, exts);
    }
  } catch {
    /* nothing to restore */
  }
  return out;
}

/** True when any sheet has an extension that links to another part (lost on save). */
export function sheetExtensionLoss(files: Record<string, Uint8Array>): boolean {
  for (const [name, data] of Object.entries(files)) {
    if (!/^xl\/worksheets\/[^/]+\.xml$/i.test(name)) continue;
    const xml = strFromU8(data);
    const start = xml.lastIndexOf('<extLst');
    if (start < 0) continue;
    const tail = xml.slice(start);
    // Only the sheet's own extLst: the last child of <worksheet>.
    if (!/<\/extLst>\s*<\/(?:[\w.-]+:)?worksheet>\s*$/.test(tail)) continue;
    if (/\sr:id\s*=/.test(tail)) return true;
  }
  return false;
}

/**
 * Write captured extensions back into a saved workbook. `names` maps each captured sheet name to
 * the name the sheet has now (renamed in the editor); sheets that were deleted are skipped.
 */
export function restoreSheetExtensions(
  saved: Uint8Array,
  captured: Map<string, { uri: string; xml: string }[]>,
  names: Map<string, string>,
): Uint8Array {
  if (!captured.size) return saved;
  let files: Record<string, Uint8Array>;
  try {
    files = unzipSync(saved);
  } catch {
    return saved;
  }
  const parts = sheetParts(files);
  let changed = false;
  for (const [origName, exts] of captured) {
    const now = names.get(origName);
    const part = now !== undefined ? parts.get(now) : undefined;
    if (!part || !files[part]) continue;
    let xml = strFromU8(files[part]);
    const end = /<\/((?:[\w.-]+:)?)worksheet>\s*$/.exec(xml);
    if (!end) continue;
    const prefix = end[1];
    const lstStart = xml.lastIndexOf(`<${prefix}extLst`);
    const hasLst = lstStart >= 0 && new RegExp(`</${prefix}extLst>\\s*</${prefix}worksheet>\\s*$`).test(xml.slice(lstStart));
    const present = hasLst ? xml.slice(lstStart) : '';
    const missing = exts.filter((e) => !e.uri || !present.includes(`uri="${e.uri}"`));
    if (!missing.length) continue;
    const body = missing.map((e) => e.xml).join('');
    if (hasLst) {
      xml = xml.replace(new RegExp(`</${prefix}extLst>(\\s*</${prefix}worksheet>\\s*)$`), `${body}</${prefix}extLst>$1`);
    } else {
      xml = xml.replace(/(<\/(?:[\w.-]+:)?worksheet>\s*)$/, `<${prefix}extLst>${body}</${prefix}extLst>$1`);
    }
    files[part] = strToU8(xml);
    changed = true;
  }
  if (!changed) return saved;
  const zipped: Zippable = {};
  if (files['[Content_Types].xml']) zipped['[Content_Types].xml'] = files['[Content_Types].xml'];
  for (const [n, d] of Object.entries(files)) if (n !== '[Content_Types].xml') zipped[n] = d;
  return zipSync(zipped, { level: 6 });
}
