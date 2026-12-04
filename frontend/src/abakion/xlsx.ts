/**
 * .xlsx <-> Univer conversion, done entirely in the browser with ExcelJS.
 *
 * Import maps values, formulas, styles, merges, sizes, frozen panes, hidden rows/columns/sheets
 * and tab colours into Univer's workbook model.
 *
 * Export writes back INTO the workbook that was opened, so parts Univer does not edit but
 * ExcelJS understands (data validation, conditional formatting, defined names, comments,
 * images) are kept where ExcelJS can keep them.
 */
import * as ExcelJS from 'exceljs';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { numfmt, type FUniver, type ICellData, type IStyleData, type IWorkbookData, type IWorksheetData } from '@univerjs/presets';
import { parseThemePalette, resolveColor, toArgb, type ExcelColor } from './colors';
import { FILTER_RESOURCE, filtersFromResources, readAutoFilter, withAutoFilterXml, type AutoFilter } from './filter';
import { columnLetters, formatRange, patchPackage } from './sheetxml';
import { withCanonicalNoteParts } from './notesparts';
import {
  CF_RESOURCE,
  cfFromResources,
  conditionalFormatsXml,
  dxfCount,
  readConditionalFormats,
  readDxfs,
  withConditionalFormatsXml,
  withDxfs,
  type CfEntry,
  type CfOutput,
  type SheetCf,
} from './condformat';
import {
  readValidations,
  validationsFromResources,
  VALIDATION_RESOURCE,
  withValidationsXml,
  type ValidationRule,
} from './validation';

import {
  cellLink,
  linkCell,
  locationToUniver,
  NOTE_RESOURCE,
  noteText,
  notesFromResources,
  notesResource,
  readInternalLinks,
  univerToExcelLink,
  withInternalLinksXml,
  type SheetNote,
} from './links';

/** What a sheet had that the editor cannot show, kept to be written back on save. */
export interface SheetKept {
  cf: SheetCf['kept'];
  validations: string[];
}

// ---------- units ----------
const DEFAULT_COL_CHARS = 8.43;
const DEFAULT_ROW_PT = 15;
const charsToPx = (w: number) => Math.round(w * 7 + 5);
const pxToChars = (px: number) => Math.max(0, Math.round(((px - 5) / 7) * 100) / 100);
const ptToPx = (pt: number) => Math.round((pt * 4) / 3);
const pxToPt = (px: number) => Math.round(px * 0.75 * 100) / 100;

// Excel stores dates as days since 1899-12-30 (1900 date system). Univer uses the same system.
// A workbook saved in the 1904 system (date1904, mostly old Mac files) is normalised on import:
// ExcelJS already turns its serials into real JS Dates using the 1904 epoch, so converting those
// Dates with the 1900 epoch here yields the right calendar date in Univer's system. On export
// univerToXlsx therefore clears date1904, otherwise Excel would read our 1900 serials as 1904
// ones and every date would move forward by 1462 days (four years and a day).
const EXCEL_EPOCH_MS = Date.UTC(1899, 11, 30);
const dateToSerial = (d: Date) => (d.getTime() - EXCEL_EPOCH_MS) / 86_400_000;

// ---------- enums (numeric values from @univerjs/core) ----------
const BORDER_TO_UNIVER: Record<string, number> = {
  thin: 1, hair: 2, dotted: 3, dashed: 4, dashDot: 5, dashDotDot: 6, double: 7,
  medium: 8, mediumDashed: 9, mediumDashDot: 10, mediumDashDotDot: 11, slantDashDot: 12, thick: 13,
};
const BORDER_FROM_UNIVER = Object.fromEntries(
  Object.entries(BORDER_TO_UNIVER).map(([k, v]) => [v, k]),
) as Record<number, ExcelJS.BorderStyle>;

const H_TO_UNIVER: Record<string, number> = {
  left: 1, center: 2, right: 3, justify: 4, distributed: 6, fill: 1, centerContinuous: 2,
};
const H_FROM_UNIVER: Record<number, ExcelJS.Alignment['horizontal']> = {
  1: 'left', 2: 'center', 3: 'right', 4: 'justify', 5: 'justify', 6: 'distributed',
};
const V_TO_UNIVER: Record<string, number> = { top: 1, middle: 2, bottom: 3, justify: 2, distributed: 2 };
const V_FROM_UNIVER: Record<number, ExcelJS.Alignment['vertical']> = { 1: 'top', 2: 'middle', 3: 'bottom' };

const CELL_STRING = 1;
const CELL_NUMBER = 2;
const CELL_BOOLEAN = 3;

// Functions Excel stores with a _xlfn. prefix (added after Excel 2007).
const FUTURE_FUNCTIONS = [
  'CONCAT', 'TEXTJOIN', 'IFS', 'SWITCH', 'MAXIFS', 'MINIFS', 'XLOOKUP', 'XMATCH', 'UNIQUE',
  'SEQUENCE', 'RANDARRAY', 'SORTBY', 'LET', 'IFNA', 'XOR', 'DAYS', 'ISOWEEKNUM', 'AGGREGATE',
  'NUMBERVALUE', 'STDEV.S', 'STDEV.P', 'VAR.S', 'VAR.P', 'PERCENTILE.INC', 'PERCENTILE.EXC',
  'QUARTILE.INC', 'QUARTILE.EXC', 'RANK.EQ', 'RANK.AVG', 'MODE.SNGL', 'MODE.MULT', 'NORM.DIST',
  'NORM.S.DIST', 'NORM.INV', 'NORM.S.INV', 'CEILING.MATH', 'FLOOR.MATH', 'FORECAST.LINEAR',
  'CONFIDENCE.NORM', 'CONFIDENCE.T', 'T.DIST', 'T.INV', 'CHISQ.DIST', 'BINOM.DIST', 'EXPON.DIST',
  'GAMMA.DIST', 'LOGNORM.DIST', 'POISSON.DIST', 'WEIBULL.DIST', 'COVARIANCE.P', 'COVARIANCE.S',
  'BITAND', 'BITOR', 'BITXOR', 'IMAGE', 'TEXTBEFORE', 'TEXTAFTER', 'TEXTSPLIT', 'VSTACK', 'HSTACK',
  'TOCOL', 'TOROW', 'TAKE', 'DROP', 'CHOOSECOLS', 'CHOOSEROWS', 'EXPAND', 'WRAPROWS', 'WRAPCOLS',
];
const WORKSHEET_FUNCTIONS = ['FILTER', 'SORT'];
const escapeRe = (s: string) => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
const FUTURE_RE = new RegExp(`(?<![A-Za-z0-9_.])(${FUTURE_FUNCTIONS.map(escapeRe).join('|')})\\(`, 'gi');
const WORKSHEET_RE = new RegExp(`(?<![A-Za-z0-9_.])(${WORKSHEET_FUNCTIONS.join('|')})\\(`, 'gi');

/** Excel file formula -> Univer formula ("=..." without storage prefixes). */
function formulaIn(formula: string): string {
  return `=${formula.replace(/_xlfn\.|_xlws\./gi, '')}`;
}

/** Univer formula -> Excel file formula (no "=", with the prefixes Excel needs). */
function formulaOut(formula: string): string {
  const body = formula.startsWith('=') ? formula.slice(1) : formula;
  return body
    .replace(FUTURE_RE, (_m, fn: string) => `_xlfn.${fn.toUpperCase()}(`)
    .replace(WORKSHEET_RE, (_m, fn: string) => `_xlfn._xlws.${fn.toUpperCase()}(`);
}


function safeSheetName(name: string, taken: Set<string>): string {
  // Excel rejects names that begin or end with an apostrophe, and "History" is reserved for the
  // change-tracking sheet. Strip the apostrophes after truncating, since slicing can expose a new one.
  const base = (name || 'Sheet').replace(/[[\]:*?/\\]/g, ' ').trim().slice(0, 31).replace(/^'+|'+$/g, '').trim() || 'Sheet';
  // Marking it taken makes the loop below pick "History (2)".
  if (base.toLowerCase() === 'history') taken.add('history');
  let candidate = base;
  let n = 2;
  while (taken.has(candidate.toLowerCase())) {
    const suffix = ` (${n++})`;
    candidate = `${base.slice(0, 31 - suffix.length)}${suffix}`;
  }
  taken.add(candidate.toLowerCase());
  return candidate;
}

// ---------- reading ----------

async function loadExcel(bytes: Uint8Array): Promise<ExcelJS.Workbook> {
  const wb = new ExcelJS.Workbook();
  const buffer = bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;
  await wb.xlsx.load(buffer);
  return wb;
}

function relativePath(fromDir: string, target: string): string {
  const from = fromDir.split('/').filter(Boolean);
  const to = target.replace(/^\/+/, '').split('/').filter(Boolean);
  let i = 0;
  while (i < from.length && i < to.length - 1 && from[i] === to[i]) i++;
  return [...Array(from.length - i).fill('..'), ...to.slice(i)].join('/');
}

/**
 * Relationship targets may be absolute ("/xl/drawings/drawing1.xml", written by some tools).
 * That is valid, but ExcelJS only resolves relative ones, so rewrite them before loading.
 */
function withRelativeRels(bytes: Uint8Array): Uint8Array | null {
  const parts = unzipSync(bytes);
  let changed = false;
  for (const name of Object.keys(parts)) {
    const m = /^(.*?)_rels\/[^/]+\.rels$/.exec(name);
    if (!m) continue;
    const baseDir = m[1].replace(/\/$/, '');
    const xml = strFromU8(parts[name]);
    const fixed = xml.replace(/Target="(\/[^"]+)"/g, (_all, target: string) => {
      changed = true;
      return `Target="${relativePath(baseDir, target)}"`;
    });
    parts[name] = strToU8(fixed);
  }
  return changed ? zipSync(parts, { level: 6 }) : null;
}

/** Last resort: leave out the drawing layer (charts, pictures, shapes) so the cells still open. */
function withoutDrawings(bytes: Uint8Array): Uint8Array {
  const parts = unzipSync(bytes);
  for (const name of Object.keys(parts)) {
    if (/^xl\/(drawings|charts)\//i.test(name)) delete parts[name];
    else if (/^xl\/worksheets\/sheet[^/]*\.xml$/i.test(name)) {
      parts[name] = strToU8(strFromU8(parts[name]).replace(/<drawing\b[^>]*\/>/g, ''));
    }
  }
  return zipSync(parts, { level: 6 });
}

/**
 * Leave out each sheet's own <extLst> (sparklines, newer conditional formats...) for reading only.
 * Those extensions are captured from the original bytes and written back on save
 * (see extensions.ts), so nothing is lost by reading without them.
 */
function withoutSheetExtensions(bytes: Uint8Array): Uint8Array | null {
  const parts = unzipSync(bytes);
  let changed = false;
  for (const name of Object.keys(parts)) {
    if (!/^xl\/worksheets\/[^/]+\.xml$/i.test(name)) continue;
    const xml = strFromU8(parts[name]);
    const start = xml.lastIndexOf('<extLst');
    if (start < 0 || !/<\/extLst>\s*<\/worksheet>\s*$/.test(xml.slice(start))) continue;
    parts[name] = strToU8(xml.slice(0, start) + xml.slice(start).replace(/^[\s\S]*<\/extLst>/, ''));
    changed = true;
  }
  return changed ? zipSync(parts, { level: 6 }) : null;
}

export interface ReadResult {
  workbook: ExcelJS.Workbook;
  /** True when the drawing layer (charts, pictures, shapes) had to be left out to open the file. */
  droppedDrawings: boolean;
}

export async function readXlsx(original: Uint8Array): Promise<ReadResult> {
  // Notes at part names ExcelJS does not look for make it fail on the whole file.
  const bytes = withCanonicalNoteParts(original) ?? original;
  let first: unknown;
  try {
    return { workbook: await loadExcel(bytes), droppedDrawings: false };
  } catch (err) {
    first = err;
  }
  const relative = withRelativeRels(bytes);
  if (relative) {
    try {
      return { workbook: await loadExcel(relative), droppedDrawings: false };
    } catch {
      /* fall through */
    }
  }
  const lean = withoutSheetExtensions(relative ?? bytes);
  if (lean) {
    try {
      return { workbook: await loadExcel(lean), droppedDrawings: false };
    } catch {
      /* fall through */
    }
  }
  try {
    return { workbook: await loadExcel(withoutDrawings(lean ?? relative ?? bytes)), droppedDrawings: true };
  } catch {
    throw first;
  }
}

function styleToUniver(style: Partial<ExcelJS.Style> | undefined, theme: string[]): IStyleData | null {
  if (!style) return null;
  const out: IStyleData = {};
  const f = style.font;
  if (f) {
    if (f.name) out.ff = f.name;
    if (f.size) out.fs = f.size;
    if (f.bold) out.bl = 1;
    if (f.italic) out.it = 1;
    if (f.underline && f.underline !== 'none') out.ul = { s: 1 };
    if (f.strike) out.st = { s: 1 };
    const color = resolveColor(f.color as ExcelColor, theme);
    if (color && color !== '#000000') out.cl = { rgb: color };
    if (f.vertAlign === 'superscript') out.va = 3;
    if (f.vertAlign === 'subscript') out.va = 2;
  }
  const fill = style.fill;
  if (fill?.type === 'pattern' && fill.pattern && fill.pattern !== 'none') {
    const color = resolveColor(fill.fgColor as ExcelColor, theme) ?? resolveColor(fill.bgColor as ExcelColor, theme);
    if (color) out.bg = { rgb: color };
  } else if (fill?.type === 'gradient' && fill.stops?.length) {
    const color = resolveColor(fill.stops[0].color as ExcelColor, theme);
    if (color) out.bg = { rgb: color };
  }
  const b = style.border;
  if (b) {
    const side = (s: Partial<ExcelJS.Border> | undefined) =>
      s?.style && BORDER_TO_UNIVER[s.style]
        ? { s: BORDER_TO_UNIVER[s.style], cl: { rgb: resolveColor(s.color as ExcelColor, theme) ?? '#000000' } }
        : undefined;
    const bd: NonNullable<IStyleData['bd']> = {};
    const t = side(b.top), r = side(b.right), bo = side(b.bottom), l = side(b.left);
    if (t) bd.t = t;
    if (r) bd.r = r;
    if (bo) bd.b = bo;
    if (l) bd.l = l;
    const diag = b.diagonal as (Partial<ExcelJS.BorderDiagonal> | undefined);
    const d = side(diag);
    if (d && diag?.up) bd.bl_tr = d;
    if (d && diag?.down) bd.tl_br = d;
    if (Object.keys(bd).length) out.bd = bd;
  }
  const a = style.alignment;
  if (a) {
    if (a.horizontal && H_TO_UNIVER[a.horizontal]) out.ht = H_TO_UNIVER[a.horizontal];
    if (a.vertical && V_TO_UNIVER[a.vertical]) out.vt = V_TO_UNIVER[a.vertical];
    if (a.wrapText) out.tb = 3;
    const rot = a.textRotation;
    if (rot === 'vertical' || rot === 255) out.tr = { a: 0, v: 1 };
    else if (typeof rot === 'number' && rot !== 0) out.tr = { a: rot <= 90 ? rot : -(rot - 90) };
  }
  if (style.numFmt && style.numFmt !== 'General') out.n = { pattern: style.numFmt };
  return Object.keys(out).length ? out : null;
}

function resultToUniver(result: unknown): Pick<ICellData, 'v' | 't'> {
  if (result === null || result === undefined) return {};
  if (result instanceof Date) return { v: dateToSerial(result), t: CELL_NUMBER };
  if (typeof result === 'number') return { v: result, t: CELL_NUMBER };
  if (typeof result === 'boolean') return { v: result, t: CELL_BOOLEAN };
  if (typeof result === 'object' && 'error' in (result as object)) {
    return { v: String((result as { error: string }).error), t: CELL_STRING };
  }
  return { v: String(result), t: CELL_STRING };
}

function cellToUniver(cell: ExcelJS.Cell): ICellData | null {
  const V = ExcelJS.ValueType;
  const value = cell.value as unknown;
  switch (cell.type) {
    case V.Null:
    case V.Merge:
      return null;
    case V.Number:
      return { v: value as number, t: CELL_NUMBER };
    case V.String:
    case V.SharedString:
      return { v: String(value), t: CELL_STRING };
    case V.Boolean:
      return { v: !!value, t: CELL_BOOLEAN };
    case V.Date:
      return { v: dateToSerial(value as Date), t: CELL_NUMBER };
    case V.Hyperlink: {
      const h = value as ExcelJS.CellHyperlinkValue;
      const text = typeof h.text === 'string' ? h.text : (h.text as unknown as ExcelJS.CellRichTextValue)?.richText?.map((r) => r.text).join('') ?? '';
      return linkCell(text, h.hyperlink, (h as { tooltip?: string }).tooltip);
    }
    case V.RichText:
      return { v: (value as ExcelJS.CellRichTextValue).richText.map((r) => r.text).join(''), t: CELL_STRING };
    case V.Error:
      return { v: String((value as ExcelJS.CellErrorValue).error), t: CELL_STRING };
    case V.Formula: {
      const formula = cell.formula;
      const fv = value as { result?: unknown };
      if (!formula) return resultToUniver(fv?.result);
      return { f: formulaIn(formula), ...resultToUniver(fv?.result) };
    }
    default:
      return value === null || value === undefined ? null : { v: String(value), t: CELL_STRING };
  }
}

export interface ImportResult {
  data: Partial<IWorkbookData>;
  /** Univer sheet id -> rules kept verbatim (see SheetKept). */
  kept: Map<string, SheetKept>;
  /** Univer sheet id -> ExcelJS worksheet id, so saving writes back into the same sheet. */
  idMap: Map<string, number>;
}

/**
 * `sheetDocs` is the opened file's own worksheet XML by sheet name (see readSheetDocs), for the
 * parts ExcelJS does not read in full, such as filter criteria.
 */
export function workbookToUniver(
  wb: ExcelJS.Workbook,
  name: string,
  locale: string,
  sheetDocs: Map<string, Document> = new Map(),
  stylesDoc: Document | null = null,
  rawNotes: Map<string, { row: number; col: number; text: string }[]> | null = null,
): ImportResult {
  const theme = parseThemePalette((wb as unknown as { _themes?: Record<string, string> })._themes?.theme1);
  const styles: Record<string, IStyleData> = {};
  const styleIds = new Map<string, string>();
  const styleIdFor = (s: IStyleData | null): string | undefined => {
    if (!s) return undefined;
    const key = JSON.stringify(s);
    let id = styleIds.get(key);
    if (!id) {
      id = `s${styleIds.size + 1}`;
      styleIds.set(key, id);
      styles[id] = s;
    }
    return id;
  };
  // Many cells share one ExcelJS style object; convert each object once.
  const styleCache = new WeakMap<object, string | undefined>();
  const styleOf = (style: Partial<ExcelJS.Style> | undefined) => {
    if (!style || typeof style !== 'object') return undefined;
    if (styleCache.has(style)) return styleCache.get(style);
    const id = styleIdFor(styleToUniver(style, theme));
    styleCache.set(style, id);
    return id;
  };

  const sheets: Record<string, Partial<IWorksheetData>> = {};
  const sheetOrder: string[] = [];
  const idMap = new Map<string, number>();
  const filters: Record<string, AutoFilter> = {};
  const condFormats: Record<string, CfEntry[]> = {};
  const validations: Record<string, ValidationRule[]> = {};
  const kept = new Map<string, SheetKept>();
  const dxfs = readDxfs(stylesDoc, theme);
  const notes: Record<string, SheetNote[]> = {};
  const sheetIdByName = new Map(wb.worksheets.map((w) => [w.name, `sheet-${w.id}`]));

  wb.worksheets.forEach((ws) => {
    const id = `sheet-${ws.id}`;
    idMap.set(id, ws.id);
    sheetOrder.push(id);

    const raw = sheetDocs.get(ws.name);
    const filter = raw ? readAutoFilter(raw) : null;
    if (filter) filters[id] = filter;
    if (raw) {
      const cf = readConditionalFormats(raw, id, dxfs, theme);
      if (cf.rules.length) condFormats[id] = cf.rules;
      const dv = readValidations(raw, id);
      if (dv.rules.length) validations[id] = dv.rules;
      if (cf.kept.length || dv.kept.length) kept.set(id, { cf: cf.kept, validations: dv.kept });
    }
    // Rows an active filter hides are the filter's to show again, not hidden rows of their own.
    const filterHides = (r0: number) =>
      !!filter?.filterColumns?.length && r0 > filter.ref.startRow && r0 <= filter.ref.endRow;

    const cellData: Record<number, Record<number, ICellData>> = {};
    const rowData: Record<number, { h?: number; hd?: number }> = {};
    const columnData: Record<number, { w?: number; hd?: number }> = {};
    const defaultRowPt = ws.properties.defaultRowHeight || DEFAULT_ROW_PT;
    const defaultColChars = ws.properties.defaultColWidth || DEFAULT_COL_CHARS;
    let maxCol = 0;

    for (let r = 1; r <= ws.rowCount; r++) {
      const row = ws.findRow(r);
      if (!row) continue;
      if (row.hidden && !filterHides(r - 1)) rowData[r - 1] = { ...(rowData[r - 1] ?? {}), hd: 1 };
      if (row.height && Math.abs(row.height - defaultRowPt) > 0.1) {
        rowData[r - 1] = { ...(rowData[r - 1] ?? {}), h: ptToPx(row.height) };
      }
      row.eachCell({ includeEmpty: true }, (cell, c) => {
        if (!rawNotes) {
          const note = cell.type === ExcelJS.ValueType.Merge ? '' : noteText(cell.note);
          if (note) (notes[id] ??= []).push({ id: `note-${id}-${r}-${c}`, row: r - 1, col: c - 1, width: 160, height: 72, note });
        }
        const data = cellToUniver(cell);
        const s = cell.type === ExcelJS.ValueType.Merge ? undefined : styleOf(cell.style);
        if (!data && !s) return;
        const out: ICellData = data ?? {};
        if (s) out.s = s;
        (cellData[r - 1] ??= {})[c - 1] = out;
        if (c > maxCol) maxCol = c;
      });
    }

    for (const n of rawNotes?.get(ws.name) ?? []) {
      (notes[id] ??= []).push({ id: `note-${id}-${n.row}-${n.col}`, row: n.row, col: n.col, width: 160, height: 72, note: n.text });
    }
    if (raw) {
      // Links to places in this workbook (ExcelJS reads only links to addresses).
      for (const l of readInternalLinks(raw)) {
        const existing = cellData[l.row]?.[l.col];
        if (existing?.f) continue; // a formula's result cannot also hold a link
        const shown = existing?.v !== undefined && existing.v !== null ? String(existing.v) : (l.display ?? l.location);
        const linked = linkCell(shown, locationToUniver(l.location, sheetIdByName), l.tooltip);
        (cellData[l.row] ??= {})[l.col] = existing?.s ? { ...linked, s: existing.s } : linked;
        if (l.col + 1 > maxCol) maxCol = l.col + 1;
      }
    }

    for (let c = 1; c <= ws.columnCount; c++) {
      const col = ws.getColumn(c);
      const entry: { w?: number; hd?: number } = {};
      if (col.width && Math.abs(col.width - defaultColChars) > 0.01) entry.w = charsToPx(col.width);
      if (col.hidden) entry.hd = 1;
      if (Object.keys(entry).length) columnData[c - 1] = entry;
    }

    const merges = Object.values((ws as unknown as { _merges: Record<string, { model: { top: number; left: number; bottom: number; right: number } }> })._merges ?? {});
    const mergeData = merges.map((m) => ({
      startRow: m.model.top - 1,
      startColumn: m.model.left - 1,
      endRow: m.model.bottom - 1,
      endColumn: m.model.right - 1,
    }));

    const view = (ws.views?.[0] ?? {}) as Partial<ExcelJS.WorksheetViewFrozen & ExcelJS.WorksheetViewCommon & { zoomScale?: number }>;
    const frozen = view.state === 'frozen';
    const xSplit = frozen ? Number(view.xSplit ?? 0) : 0;
    const ySplit = frozen ? Number(view.ySplit ?? 0) : 0;
    const tab = resolveColor(ws.properties.tabColor as ExcelColor | undefined, theme);

    sheets[id] = {
      id,
      name: ws.name,
      tabColor: tab ?? '',
      hidden: ws.state === 'veryHidden' ? 2 : ws.state === 'hidden' ? 1 : 0,
      rowCount: Math.max(ws.rowCount + 100, 1000),
      columnCount: Math.max(ws.columnCount, maxCol) + 10 > 26 ? Math.max(ws.columnCount, maxCol) + 10 : 26,
      zoomRatio: view.zoomScale ? view.zoomScale / 100 : 1,
      freeze: {
        xSplit,
        ySplit,
        startRow: ySplit > 0 ? ySplit : -1,
        startColumn: xSplit > 0 ? xSplit : -1,
      },
      defaultColumnWidth: charsToPx(defaultColChars),
      defaultRowHeight: ptToPx(defaultRowPt),
      showGridlines: view.showGridLines === false ? 0 : 1,
      rightToLeft: view.rightToLeft ? 1 : 0,
      mergeData,
      cellData,
      rowData,
      columnData,
    };
  });

  return {
    data: {
      id: 'greek-workbook',
      name,
      appVersion: '1.3.1',
      locale: locale as IWorkbookData['locale'],
      styles,
      sheetOrder,
      sheets,
      resources: [
        ...(Object.keys(filters).length ? [{ name: FILTER_RESOURCE, data: JSON.stringify(filters) }] : []),
        ...(Object.keys(condFormats).length ? [{ name: CF_RESOURCE, data: JSON.stringify(condFormats) }] : []),
        ...(Object.keys(validations).length ? [{ name: VALIDATION_RESOURCE, data: JSON.stringify(validations) }] : []),
        ...(Object.keys(notes).length ? [{ name: NOTE_RESOURCE, data: notesResource(notes) }] : []),
      ],
    },
    idMap,
    kept,
  };
}

export function blankWorkbook(name: string, locale: string): Partial<IWorkbookData> {
  return {
    id: 'greek-workbook',
    name,
    appVersion: '1.3.1',
    locale: locale as IWorkbookData['locale'],
    styles: {},
    sheetOrder: ['sheet-new-1'],
    sheets: {
      'sheet-new-1': {
        id: 'sheet-new-1',
        name: 'Sheet1',
        rowCount: 1000,
        columnCount: 26,
        defaultColumnWidth: 64,
        defaultRowHeight: 20,
        cellData: {},
      },
    },
  };
}

// ---------- writing ----------

function styleFromUniver(s: IStyleData): Partial<ExcelJS.Style> {
  const out: Partial<ExcelJS.Style> = {};
  const font: Partial<ExcelJS.Font> = {};
  if (s.ff) font.name = s.ff;
  if (s.fs) font.size = s.fs;
  if (s.bl === 1) font.bold = true;
  if (s.it === 1) font.italic = true;
  if (s.ul?.s === 1) font.underline = true;
  if (s.st?.s === 1) font.strike = true;
  const color = toArgb(s.cl?.rgb);
  if (color) font.color = { argb: color };
  if (s.va === 3) font.vertAlign = 'superscript';
  if (s.va === 2) font.vertAlign = 'subscript';
  if (Object.keys(font).length) out.font = font;

  const bg = toArgb(s.bg?.rgb);
  if (bg) out.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: bg } };

  if (s.bd) {
    const side = (d: { s: number; cl?: { rgb?: string | null | void } } | null | undefined | void): Partial<ExcelJS.Border> | undefined =>
      d && d.s && BORDER_FROM_UNIVER[d.s]
        ? { style: BORDER_FROM_UNIVER[d.s], color: { argb: toArgb(d.cl?.rgb) ?? 'FF000000' } }
        : undefined;
    const border: Partial<ExcelJS.Borders> = {};
    const t = side(s.bd.t), r = side(s.bd.r), b = side(s.bd.b), l = side(s.bd.l);
    if (t) border.top = t;
    if (r) border.right = r;
    if (b) border.bottom = b;
    if (l) border.left = l;
    const up = side(s.bd.bl_tr), down = side(s.bd.tl_br);
    if (up || down) border.diagonal = { ...(up ?? down)!, up: !!up, down: !!down } as ExcelJS.BorderDiagonal;
    if (Object.keys(border).length) out.border = border;
  }

  const align: Partial<ExcelJS.Alignment> = {};
  if (s.ht && H_FROM_UNIVER[s.ht]) align.horizontal = H_FROM_UNIVER[s.ht];
  if (s.vt && V_FROM_UNIVER[s.vt]) align.vertical = V_FROM_UNIVER[s.vt];
  if (s.tb === 3) align.wrapText = true;
  if (s.tr) {
    if (s.tr.v === 1) align.textRotation = 'vertical';
    else if (s.tr.a > 0) align.textRotation = Math.min(90, s.tr.a);
    else if (s.tr.a < 0) align.textRotation = Math.min(180, 90 - s.tr.a);
  }
  if (Object.keys(align).length) out.alignment = align;

  if (s.n?.pattern) out.numFmt = s.n.pattern;
  return out;
}

/** Plain text of a rich-text cell (Univer document model). */
function richText(p: ICellData['p']): string | undefined {
  const stream = p?.body?.dataStream;
  if (typeof stream !== 'string') return undefined;
  return stream.replace(/\r\n$/, '').replace(/[\r\n]+$/, '').replace(/\r/g, '\n');
}

function resetWorksheet(ws: ExcelJS.Worksheet) {
  (ws as { autoFilter?: unknown }).autoFilter = undefined;
  const merges = Object.keys((ws as unknown as { _merges: Record<string, unknown> })._merges ?? {});
  for (const addr of merges) ws.unMergeCells(addr);
  ws.eachRow({ includeEmpty: true }, (row) => {
    row.eachCell({ includeEmpty: true }, (cell) => {
      cell.value = null;
      cell.style = {};
      // Notes come back from the editor's own list on save.
      delete (cell as unknown as { _comment?: unknown })._comment;
    });
    (row as { height?: number }).height = undefined;
    row.hidden = false;
  });
  for (let c = 1; c <= ws.columnCount; c++) {
    const col = ws.getColumn(c);
    (col as { width?: number }).width = undefined;
    col.hidden = false;
  }
}

export async function univerToXlsx(
  univerAPI: FUniver,
  base: ExcelJS.Workbook | null,
  idMap: Map<string, number>,
  kept: Map<string, SheetKept> = new Map(),
): Promise<{ bytes: Uint8Array; workbook: ExcelJS.Workbook }> {
  const fwb = univerAPI.getActiveWorkbook();
  if (!fwb) throw new Error('No workbook is open.');
  const snapshot = fwb.save();

  const wb = base ?? new ExcelJS.Workbook();
  if (!base) {
    wb.creator = 'Greek Office';
    wb.created = new Date();
  }
  wb.modified = new Date();
  // Dates were normalised to the 1900 system on import (see EXCEL_EPOCH_MS), so the file must say so.
  wb.properties = { ...(wb.properties ?? {}), date1904: false };
  wb.calcProperties = { ...(wb.calcProperties ?? {}), fullCalcOnLoad: true };

  const styleCache = new Map<string, Partial<ExcelJS.Style>>();
  const resolveStyle = (s: ICellData['s']): Partial<ExcelJS.Style> | undefined => {
    if (!s) return undefined;
    if (typeof s === 'string') {
      if (!styleCache.has(s)) {
        const def = snapshot.styles[s];
        styleCache.set(s, def ? styleFromUniver(def) : {});
      }
      return styleCache.get(s);
    }
    return styleFromUniver(s);
  };

  const keep = new Set<number>();
  const takenNames = new Set<string>();
  const filters = filtersFromResources(snapshot.resources);
  const filtersBySheetName = new Map<string, AutoFilter>();
  const cfRules = cfFromResources(snapshot.resources);
  const dvRules = validationsFromResources(snapshot.resources);
  // Per saved sheet name: what Abakion writes into its XML after ExcelJS.
  const sheetPatches = new Map<string, { cf: CfEntry[]; cfKept: SheetCf['kept']; dv: ValidationRule[]; dvKept: string[] }>();

  const noteLists = notesFromResources(snapshot.resources);
  const internalLinks = new Map<string, { ref: string; location: string }[]>();
  // Final sheet names first: links in one sheet can point at any other.
  const finalNames = new Map<string, string>();
  snapshot.sheetOrder.forEach((sheetId, order) => {
    const sd = snapshot.sheets[sheetId] as Partial<IWorksheetData> | undefined;
    if (sd) finalNames.set(sheetId, safeSheetName(sd.name ?? `Sheet${order + 1}`, takenNames));
  });

  snapshot.sheetOrder.forEach((sheetId, order) => {
    const sd = snapshot.sheets[sheetId] as Partial<IWorksheetData>;
    if (!sd) return;
    const name = finalNames.get(sheetId)!;
    const links: { ref: string; location: string }[] = [];

    const mapped = idMap.get(sheetId);
    let ws = mapped !== undefined ? wb.getWorksheet(mapped) : undefined;
    if (ws) {
      resetWorksheet(ws);
      if (ws.name !== name) ws.name = name;
    } else {
      ws = wb.addWorksheet(name);
      idMap.set(sheetId, ws.id);
    }
    keep.add(ws.id);
    (ws as unknown as { orderNo: number }).orderNo = order;

    // Formulas: ask Univer, which resolves shared formulas into one per cell.
    const cellData = (sd.cellData ?? {}) as Record<string, Record<string, ICellData>>;
    let maxRow = -1;
    let maxCol = -1;
    for (const r of Object.keys(cellData)) {
      maxRow = Math.max(maxRow, Number(r));
      for (const c of Object.keys(cellData[r] ?? {})) maxCol = Math.max(maxCol, Number(c));
    }
    let formulas: string[][] = [];
    if (maxRow >= 0 && maxCol >= 0) {
      const fws = fwb.getSheetBySheetId(sheetId);
      formulas = fws ? fws.getRange(0, 0, maxRow + 1, maxCol + 1).getFormulas() : [];
    }

    for (const [rKey, cols] of Object.entries(cellData)) {
      const r = Number(rKey);
      for (const [cKey, cd] of Object.entries(cols ?? {})) {
        const c = Number(cKey);
        if (!cd) continue;
        const cell = ws.getCell(r + 1, c + 1);
        const style = resolveStyle(cd.s);
        if (style && Object.keys(style).length) cell.style = style;

        const formula = formulas[r]?.[c] || cd.f || '';
        const text = richText(cd.p);
        const v = text ?? cd.v;
        if (formula) {
          cell.value = { formula: formulaOut(formula), result: v === null || v === undefined ? undefined : (v as ExcelJS.CellValue as number) } as ExcelJS.CellFormulaValue;
          continue;
        }
        if (v === null || v === undefined || v === '') continue;
        const rawLink = cellLink(cd);
        const hl = rawLink ? univerToExcelLink(rawLink, finalNames) : null;
        if (cd.t === CELL_NUMBER || (cd.t !== CELL_STRING && typeof v === 'number')) {
          const n = typeof v === 'number' ? v : Number(v);
          cell.value = Number.isFinite(n) ? n : String(v);
        } else if (cd.t === CELL_BOOLEAN || typeof v === 'boolean') {
          cell.value = v === true || v === 1 || v === 'TRUE' || v === 'true';
        } else if (hl?.startsWith('#')) {
          // In-workbook links are written as a location by Abakion (below), not as ExcelJS relationships.
          cell.value = String(v);
          links.push({ ref: `${columnLetters(c)}${r + 1}`, location: hl.slice(1) });
        } else if (hl) {
          cell.value = { text: String(v), hyperlink: hl };
        } else {
          cell.value = String(v);
        }
      }
    }

    if (links.length) internalLinks.set(name, links);
    for (const n of noteLists[sheetId] ?? []) {
      if (n.note.trim() === '') continue;
      const cell = ws.getCell(n.row + 1, n.col + 1);
      if (cell.type === ExcelJS.ValueType.Merge) continue;
      cell.note = n.note;
    }

    for (const m of sd.mergeData ?? []) {
      if (m.endRow > m.startRow || m.endColumn > m.startColumn) {
        try {
          ws.mergeCells(m.startRow + 1, m.startColumn + 1, m.endRow + 1, m.endColumn + 1);
        } catch {
          // Overlapping merges cannot be written; skip rather than fail the whole save.
        }
      }
    }

    const defaultRowPx = sd.defaultRowHeight ?? 20;
    for (const [rKey, rd] of Object.entries((sd.rowData ?? {}) as Record<string, { h?: number; hd?: number; ia?: number }>)) {
      const row = ws.getRow(Number(rKey) + 1);
      const hidden = rd.hd === 1;
      const custom = !!rd.h && rd.ia !== 1 && Math.abs(rd.h - defaultRowPx) > 0.5;
      if (!hidden && !custom) continue;
      if (hidden) row.hidden = true;
      if (custom) row.height = pxToPt(rd.h!);
      // ExcelJS does not write rows without cells; an empty styled cell keeps the row.
      if (!row.hasValues) {
        const anchor = row.getCell(1);
        if (!anchor.style || Object.keys(anchor.style).length === 0) anchor.style = { alignment: {} };
      }
    }
    // Conditional formats and validations are written by Abakion (below), not by ExcelJS.
    (ws as unknown as { conditionalFormattings: unknown[] }).conditionalFormattings = [];
    (ws as unknown as { dataValidations: { model: Record<string, unknown> } }).dataValidations.model = {};
    const k = kept.get(sheetId);
    sheetPatches.set(name, { cf: cfRules[sheetId] ?? [], cfKept: k?.cf ?? [], dv: dvRules[sheetId] ?? [], dvKept: k?.validations ?? [] });

    const filter = filters[sheetId];
    if (filter) {
      ws.autoFilter = formatRange(filter.ref);
      filtersBySheetName.set(name, filter);
      // Excel shows a filtered sheet by its hidden rows, so the rows the filter hides are hidden in the file.
      for (const r of filter.cachedFilteredOut ?? []) {
        if (!Number.isInteger(r) || r <= filter.ref.startRow || r > filter.ref.endRow) continue;
        const row = ws.getRow(r + 1);
        row.hidden = true;
        if (!row.hasValues) {
          const anchor = row.getCell(1);
          if (!anchor.style || Object.keys(anchor.style).length === 0) anchor.style = { alignment: {} };
        }
      }
    }
    const defaultColPx = sd.defaultColumnWidth ?? 64;
    for (const [cKey, cd] of Object.entries((sd.columnData ?? {}) as Record<string, { w?: number; hd?: number }>)) {
      const col = ws.getColumn(Number(cKey) + 1);
      if (cd.hd === 1) col.hidden = true;
      if (cd.w && Math.abs(cd.w - defaultColPx) > 0.5) col.width = pxToChars(cd.w);
    }

    ws.properties.defaultColWidth = pxToChars(defaultColPx);
    ws.properties.defaultRowHeight = pxToPt(defaultRowPx);
    const tab = toArgb(sd.tabColor);
    if (tab) ws.properties.tabColor = { argb: tab };
    else delete (ws.properties as { tabColor?: unknown }).tabColor;
    ws.state = sd.hidden === 2 ? 'veryHidden' : sd.hidden === 1 ? 'hidden' : 'visible';

    const fz = sd.freeze;
    const frozen = !!fz && (fz.xSplit > 0 || fz.ySplit > 0);
    const common = {
      showGridLines: sd.showGridlines !== 0,
      rightToLeft: sd.rightToLeft === 1,
      zoomScale: Math.round((sd.zoomRatio ?? 1) * 100),
    };
    ws.views = frozen
      ? [{ state: 'frozen', xSplit: fz!.xSplit, ySplit: fz!.ySplit, ...common }]
      : [{ state: 'normal', ...common }];
  });

  for (const ws of [...wb.worksheets]) {
    if (!keep.has(ws.id)) wb.removeWorksheet(ws.id);
  }

  const buffer = await wb.xlsx.writeBuffer();
  let bytes: Uint8Array = new Uint8Array(buffer as ArrayBuffer);
  bytes = patchPackage(bytes, (pkg) => {
    const stylesXml = pkg.read('xl/styles.xml');
    const added: string[] = [];
    const base = stylesXml ? dxfCount(stylesXml) : 0;
    const addDxf = (xml: string) => base + added.push(xml) - 1;
    const guid = () => `{${crypto.randomUUID().toUpperCase()}}`;
    for (const [sheetName, part] of pkg.sheets) {
      let xml = pkg.read(part);
      if (xml === undefined) continue;
      const af = filtersBySheetName.get(sheetName);
      if (af) xml = withAutoFilterXml(xml, af);
      const patch = sheetPatches.get(sheetName);
      if (patch) {
        const cf: CfOutput = stylesXml ? conditionalFormatsXml(patch.cf, patch.cfKept, addDxf, guid) : { blocks: [], x14: [] };
        xml = withConditionalFormatsXml(xml, cf);
        xml = withValidationsXml(xml, patch.dv, patch.dvKept);
      }
      xml = withInternalLinksXml(xml, internalLinks.get(sheetName) ?? []);
      pkg.write(part, xml);
    }
    if (stylesXml && added.length) pkg.write('xl/styles.xml', withDxfs(stylesXml, added));
  });
  return { bytes, workbook: wb };
}

type CsvCell = ICellData | null | undefined;
type StyleMap = Record<string, IStyleData | null | undefined | void>;

/** Number format pattern of a cell, from its style (a shared style id or an inline style). */
function patternOf(cd: ICellData, styles: StyleMap): string | undefined {
  const s = (typeof cd.s === 'string' ? styles[cd.s] : cd.s) as IStyleData | null | undefined;
  const pattern = s?.n?.pattern;
  return typeof pattern === 'string' && pattern ? pattern : undefined;
}

/**
 * Text of one cell as it should appear in the CSV, plus whether it is text.
 * Only text can carry CSV injection, so numbers and booleans are never flagged.
 */
function csvValue(cd: CsvCell, styles: StyleMap): { text: string; isText: boolean } {
  if (!cd) return { text: '', isText: false };
  const rich = richText(cd.p);
  if (rich !== undefined) return { text: rich, isText: true };
  const v = cd.v;
  if (v === null || v === undefined) return { text: '', isText: false };

  if (typeof v === 'boolean' || (cd.t === CELL_BOOLEAN && (v === 1 || v === 0 || /^(true|false)$/i.test(String(v))))) {
    return { text: v === true || v === 1 || /^true$/i.test(String(v)) ? 'TRUE' : 'FALSE', isText: false };
  }

  const numeric = typeof v === 'number' || (cd.t === CELL_NUMBER && String(v).trim() !== '' && Number.isFinite(Number(v)));
  if (!numeric) return { text: String(v), isText: true };

  // Univer's FRange.getDisplayValues() is not usable here: in 1.3.1 it returns String(cell.v) without
  // applying the number format. The format engine itself (numfmt, shared with the grid) is pure, so
  // run it directly on the stored pattern: dates become dates, percentages and currencies keep their form.
  const n = Number(v);
  const pattern = patternOf(cd, styles);
  if (pattern && pattern !== 'General') {
    try {
      const shown = numfmt.format(pattern, n, { locale: 'en', throws: false });
      if (typeof shown === 'string' && shown !== '') return { text: shown, isText: false };
    } catch {
      /* unreadable pattern: fall back to the raw number */
    }
  }
  return { text: String(v), isText: false };
}

/** Spreadsheet apps run a cell that starts with one of these characters as a formula (CSV injection). */
const CSV_FORMULA_START = /^[=+\-@\t\r]/;

/**
 * Pure CSV builder (RFC 4180 quoting) over Univer cell data, so it can be tested without a Univer instance.
 * Text that could be run as a formula is prefixed with an apostrophe, per OWASP guidance, before quoting.
 */
export function buildCsv(
  cellData: Record<string, Record<string, ICellData | null | undefined> | undefined>,
  styles: StyleMap = {},
): string {
  let maxRow = -1;
  let maxCol = -1;
  for (const r of Object.keys(cellData)) {
    for (const [c, cd] of Object.entries(cellData[r] ?? {})) {
      const v = richText(cd?.p) ?? cd?.v;
      if (v === null || v === undefined || v === '') continue;
      maxRow = Math.max(maxRow, Number(r));
      maxCol = Math.max(maxCol, Number(c));
    }
  }
  const quote = (s: string) => (/[",\r\n]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s);
  const lines: string[] = [];
  for (let r = 0; r <= maxRow; r++) {
    const cells: string[] = [];
    for (let c = 0; c <= maxCol; c++) {
      const { text, isText } = csvValue(cellData[r]?.[c], styles);
      cells.push(quote(isText && CSV_FORMULA_START.test(text) ? `'${text}` : text));
    }
    lines.push(cells.join(','));
  }
  return lines.join('\r\n');
}

/** CSV of one sheet's displayed values. */
export function sheetToCsv(univerAPI: FUniver): { csv: string; sheetName: string } {
  const fwb = univerAPI.getActiveWorkbook();
  const fws = fwb?.getActiveSheet();
  if (!fwb || !fws) throw new Error('No sheet is open.');
  const snapshot = fwb.save();
  const sd = snapshot.sheets[fws.getSheetId()] as Partial<IWorksheetData>;
  const cellData = (sd.cellData ?? {}) as Record<string, Record<string, ICellData>>;
  return { csv: buildCsv(cellData, snapshot.styles ?? {}), sheetName: sd.name ?? 'Sheet' };
}
