/**
 * Hyperlinks and notes between .xlsx and Univer.
 *
 * Univer keeps a cell's link inside the cell's rich text (a HYPERLINK custom range), and links to
 * places in the workbook as "#gid=<sheet id>&range=A1". Excel keeps external links as
 * relationships and in-workbook links as a location ("'Sheet 2'!A1") in <hyperlinks>. ExcelJS only
 * reads the external kind, so in-workbook links are read from the sheet XML here.
 *
 * Notes (Excel's yellow cell notes, "comments" in older Excel) are plain text in Univer.
 */
import type { ICellData } from '@univerjs/presets';
import { childrenNamed, formatRange, parseRange } from './sheetxml';

const HYPERLINK_RANGE = 0; // CustomRangeType.HYPERLINK
const NS_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

// What may be written to a file as a link. Anything else (javascript:, data:, file:...) is dropped
// and the cell keeps its text.
export const SAFE_LINK_RE = /^(?:https?:|mailto:|tel:|ftp:|#)/i;

/** A cell whose whole text links to `url` (Univer rich-text form). */
export function linkCell(text: string, url: string, tooltip?: string): ICellData {
  const id = `link-${Math.random().toString(36).slice(2, 10)}`;
  // An empty display would make an empty range; show the address instead, as Excel does.
  const shown = text === '' ? url.replace(/^#/, '') : text;
  return {
    v: shown,
    t: 1,
    p: {
      id: 'd',
      documentStyle: {},
      body: {
        dataStream: `${shown}\r\n`,
        textRuns: [],
        paragraphs: [{ startIndex: shown.length }],
        customRanges: [
          {
            startIndex: 0,
            endIndex: shown.length - 1,
            rangeId: id,
            rangeType: HYPERLINK_RANGE,
            properties: tooltip ? { url, tooltip } : { url },
          },
        ],
      },
    },
  } as unknown as ICellData;
}

/** The link of a cell (the first one, when parts of its text link to different places). */
export function cellLink(cd: ICellData | null | undefined): string | undefined {
  const ranges = (cd?.p?.body as { customRanges?: { rangeType: number; properties?: { url?: unknown } }[] } | undefined)?.customRanges;
  const url = ranges?.find((r) => r.rangeType === HYPERLINK_RANGE && typeof r.properties?.url === 'string')?.properties?.url as string | undefined;
  if (url) return url;
  // Older Abakion kept the link beside the value.
  return (cd?.custom as { hl?: string } | undefined)?.hl;
}

const quoteSheet = (name: string) => (/^[A-Za-z_][A-Za-z0-9_.]*$/.test(name) && !/^[A-Za-z]{1,3}\d+$/.test(name) ? name : `'${name.replace(/'/g, "''")}'`);

/**
 * Excel location ("'My sheet'!B2", "Sheet2!A1:B3", "Sheet2!A:A") -> Univer link. Locations that are
 * not a sheet and cells (defined names) keep their text after "#".
 */
export function locationToUniver(location: string, sheetIdByName: Map<string, string>): string {
  const loc = location.replace(/^#/, '').trim();
  const m = /^(?:'((?:[^']|'')+)'|([^!]+))!(.+)$/.exec(loc);
  if (m) {
    const name = m[1] !== undefined ? m[1].replace(/''/g, "'") : m[2];
    const id = sheetIdByName.get(name);
    const range = parseRange(m[3]);
    if (id && range) return `#gid=${id}&range=${formatRange(range)}`;
  }
  return `#${loc}`;
}

/** Univer link -> what Excel stores: an address, or "#'Sheet'!A1" for a place in the workbook. Null when unsafe. */
export function univerToExcelLink(url: string, sheetNameById: Map<string, string>): string | null {
  const u = url.trim();
  if (u.startsWith('#')) {
    const params = new URLSearchParams(u.slice(1));
    const gid = params.get('gid');
    if (gid !== null) {
      const name = sheetNameById.get(gid);
      if (!name) return null; // the sheet is gone
      const range = parseRange(params.get('range') ?? 'A1');
      return `#${quoteSheet(name)}!${range ? formatRange(range) : 'A1'}`;
    }
    if (params.get('rangeid') !== null) return null; // a Univer defined-name id means nothing to Excel
    return u.length > 1 ? u : null;
  }
  // Univer accepts bare addresses ("www.example.com"); Excel needs a scheme.
  const withScheme = /^[a-z][a-z0-9+.-]*:/i.test(u) ? u : /^www\./i.test(u) ? `https://${u}` : u;
  return SAFE_LINK_RE.test(withScheme) ? withScheme : null;
}

export interface SheetLink {
  ref: string;
  row: number;
  col: number;
  location: string;
  display?: string;
  tooltip?: string;
}

/** In-workbook links (<hyperlink location=...> without a relationship) of one parsed sheet. */
export function readInternalLinks(doc: Document): SheetLink[] {
  const box = childrenNamed(doc.documentElement, 'hyperlinks')[0];
  if (!box) return [];
  const out: SheetLink[] = [];
  for (const h of childrenNamed(box, 'hyperlink')) {
    if (h.getAttributeNS(NS_REL, 'id')) continue; // external: ExcelJS reads those
    const location = h.getAttribute('location');
    const range = parseRange(h.getAttribute('ref'));
    if (!location || !range) continue;
    // A link over a range applies to each of its cells in Excel; Abakion links the first one.
    out.push({
      ref: formatRange(range),
      row: range.startRow,
      col: range.startColumn,
      location,
      display: h.getAttribute('display') ?? undefined,
      tooltip: h.getAttribute('tooltip') ?? undefined,
    });
  }
  return out;
}

/** Plain text of an ExcelJS note (a string, or rich text with "texts"). */
export function noteText(note: unknown): string {
  if (typeof note === 'string') return note;
  const texts = (note as { texts?: { text?: unknown }[] } | null)?.texts;
  if (Array.isArray(texts)) return texts.map((t) => (typeof t?.text === 'string' ? t.text : '')).join('');
  return '';
}

export const NOTE_RESOURCE = 'SHEET_NOTE_PLUGIN';

export interface SheetNote {
  id: string;
  row: number;
  col: number;
  width: number;
  height: number;
  note: string;
  show?: boolean;
}

/** Univer's note resource ({ sheetId: { row: { col: note } } }) as a flat list per sheet. Never throws. */
export function notesFromResources(resources: { name: string; data: string }[] | undefined): Record<string, SheetNote[]> {
  const res = resources?.find((r) => r.name === NOTE_RESOURCE);
  if (!res?.data) return {};
  try {
    const parsed = JSON.parse(res.data) as Record<string, Record<string, Record<string, SheetNote>>>;
    const out: Record<string, SheetNote[]> = {};
    for (const [sheetId, rows] of Object.entries(parsed ?? {})) {
      if (!rows || typeof rows !== 'object') continue;
      const list: SheetNote[] = [];
      for (const [r, cols] of Object.entries(rows)) {
        if (!cols || typeof cols !== 'object') continue;
        for (const [c, n] of Object.entries(cols)) {
          if (!n || typeof n.note !== 'string') continue;
          const row = Number(r);
          const col = Number(c);
          if (!Number.isInteger(row) || !Number.isInteger(col) || row < 0 || col < 0) continue;
          list.push({ ...n, row, col });
        }
      }
      if (list.length) out[sheetId] = list;
    }
    return out;
  } catch {
    return {};
  }
}

/** Notes of the sheets as Univer's note resource data. */
export function notesResource(notes: Record<string, SheetNote[]>): string {
  const out: Record<string, Record<number, Record<number, SheetNote>>> = {};
  for (const [sheetId, list] of Object.entries(notes)) {
    for (const n of list) ((out[sheetId] ??= {})[n.row] ??= {})[n.col] = n;
  }
  return JSON.stringify(out);
}

// Elements after <hyperlinks> in a worksheet (CT_Worksheet order).
const AFTER_LINKS = [
  'printOptions', 'pageMargins', 'pageSetup', 'headerFooter', 'rowBreaks', 'colBreaks', 'customProperties',
  'cellWatches', 'ignoredErrors', 'smartTags', 'drawing', 'legacyDrawing', 'legacyDrawingHF', 'drawingHF',
  'picture', 'oleObjects', 'controls', 'webPublishItems', 'tableParts', 'extLst',
];

/** Add in-workbook links (<hyperlink ref location/>) to a saved sheet, into its <hyperlinks> or a new one. */
export function withInternalLinksXml(xml: string, links: { ref: string; location: string; tooltip?: string }[]): string {
  if (!links.length) return xml;
  const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  const items = links
    .map((l) => `<hyperlink ref="${esc(l.ref)}" location="${esc(l.location)}"${l.tooltip ? ` tooltip="${esc(l.tooltip.slice(0, 255))}"` : ''}/>`)
    .join('');
  if (/<hyperlinks\b[^>]*\/>/.test(xml)) return xml.replace(/<hyperlinks\b[^>]*\/>/, `<hyperlinks>${items}</hyperlinks>`);
  if (/<\/hyperlinks>/.test(xml)) return xml.replace('</hyperlinks>', `${items}</hyperlinks>`);
  for (const name of AFTER_LINKS) {
    const m = new RegExp(`<${name}\\b`).exec(xml);
    if (m) return `${xml.slice(0, m.index)}<hyperlinks>${items}</hyperlinks>${xml.slice(m.index)}`;
  }
  return xml.replace(/(<\/worksheet>\s*)$/, `<hyperlinks>${items}</hyperlinks>$1`);
}
