/**
 * Conditional formatting (Start > Conditional formatting) between .xlsx and Univer's
 * conditional-formatting plugin.
 *
 * Read from and written to the file's XML directly (ExcelJS loses formula thresholds, duplicate
 * and unique rules, and the newer icon sets). Highlight rules keep their look in the workbook's
 * differential styles (<dxfs> in styles.xml), so those are read and appended to here as well.
 *
 * Rules Univer cannot show (above/below a number of standard deviations, ...) are kept verbatim
 * with their style and written back unchanged. Icon sets that only exist in Excel 2010+ (stars,
 * triangles, boxes) go into the sheet's x14 extension, as Excel writes them.
 */
import { resolveColor, toArgb, type ExcelColor } from './colors';
import { childrenNamed, escapeXml, formatRange, parseRange, type CellRange } from './sheetxml';

export const CF_RESOURCE = 'SHEET_CONDITIONAL_FORMATTING_PLUGIN';
export const X14_CF_URI = '{78C0D931-6437-407d-A8EE-F0AAD7539E65}';
const NS_X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
const NS_XM = 'http://schemas.microsoft.com/office/excel/2006/main';

// ---------- Univer's model (sheets-conditional-formatting) ----------

export interface CfStyle {
  bl?: number;
  it?: number;
  ul?: { s: number };
  st?: { s: number };
  cl?: { rgb: string };
  bg?: { rgb: string };
}
export interface CfValue {
  type: string; // num | min | max | percent | percentile | formula
  value?: number | string;
}
export interface CfRule {
  type: string; // highlightCell | dataBar | colorScale | iconSet
  subType?: string;
  operator?: string;
  value?: unknown;
  style?: CfStyle;
  isBottom?: boolean;
  isPercent?: boolean;
  isShowValue?: boolean;
  config?: unknown;
}
export interface CfEntry {
  cfId: string;
  ranges: CellRange[];
  stopIfTrue: boolean;
  rule: CfRule;
}

export interface SheetCf {
  rules: CfEntry[];
  /** Rules kept verbatim: the <cfRule> XML (dxfId removed) with its range and differential style. */
  kept: { sqref: string; rule: string; dxf: string | null }[];
}

const NUMBER_OPS = new Set(['greaterThan', 'greaterThanOrEqual', 'lessThan', 'lessThanOrEqual', 'notBetween', 'between', 'equal', 'notEqual']);
const TEXT_TYPES = new Set(['containsText', 'notContainsText', 'beginsWith', 'endsWith', 'containsBlanks', 'notContainsBlanks', 'containsErrors', 'notContainsErrors']);
const PERIODS = new Set(['today', 'yesterday', 'tomorrow', 'last7Days', 'thisMonth', 'lastMonth', 'nextMonth', 'thisWeek', 'lastWeek', 'nextWeek']);
const VALUE_TYPES = new Set(['num', 'min', 'max', 'percent', 'percentile', 'formula']);
const ICON_COUNTS: Record<string, number> = {
  '3Arrows': 3, '3ArrowsGray': 3, '3Flags': 3, '3TrafficLights1': 3, '3TrafficLights2': 3, '3Signs': 3,
  '3Symbols': 3, '3Symbols2': 3, '3Stars': 3, '3Triangles': 3, '4Arrows': 4, '4ArrowsGray': 4,
  '4RedToBlack': 4, '4Rating': 4, '4TrafficLights': 4, '5Arrows': 5, '5ArrowsGray': 5, '5Rating': 5,
  '5Quarters': 5, '5Boxes': 5,
};
const X14_ONLY_ICONS = new Set(['3Stars', '3Triangles', '5Boxes']);

const truthy = (v: string | null) => v !== null && /^(1|true)$/i.test(v);
const isNumber = (s: string) => /^[-+]?(\d+\.?\d*|\.\d+)(e[-+]?\d+)?$/i.test(s.trim());

// ---------- colours and differential styles ----------

function colorOf(el: Element | undefined, theme: string[]): string | undefined {
  if (!el) return undefined;
  const c: ExcelColor = {};
  const rgb = el.getAttribute('rgb');
  if (rgb) c.argb = rgb;
  const th = el.getAttribute('theme');
  if (th !== null && th !== '') c.theme = Number(th);
  const tint = el.getAttribute('tint');
  if (tint) c.tint = Number(tint);
  const idx = el.getAttribute('indexed');
  if (idx !== null && idx !== '') c.indexed = Number(idx);
  return resolveColor(c, theme);
}

/** Differential styles (<dxfs>) of styles.xml: Univer's style for each, and the original XML. */
export function readDxfs(stylesDoc: Document | null, theme: string[]): { style: CfStyle; xml: string }[] {
  if (!stylesDoc) return [];
  const box = childrenNamed(stylesDoc.documentElement, 'dxfs')[0];
  if (!box) return [];
  const ser = new XMLSerializer();
  return childrenNamed(box, 'dxf').map((dxf) => {
    const style: CfStyle = {};
    const font = childrenNamed(dxf, 'font')[0];
    if (font) {
      const on = (n: string) => {
        const e = childrenNamed(font, n)[0];
        return !!e && (e.getAttribute('val') === null || truthy(e.getAttribute('val')));
      };
      if (on('b')) style.bl = 1;
      if (on('i')) style.it = 1;
      if (on('strike')) style.st = { s: 1 };
      const u = childrenNamed(font, 'u')[0];
      if (u && u.getAttribute('val') !== 'none') style.ul = { s: 1 };
      const cl = colorOf(childrenNamed(font, 'color')[0], theme);
      if (cl) style.cl = { rgb: cl };
    }
    const pf = childrenNamed(childrenNamed(dxf, 'fill')[0] ?? dxf, 'patternFill')[0];
    if (pf) {
      // In a dxf a solid fill's colour is bgColor (fgColor in files from some other tools).
      const bg = colorOf(childrenNamed(pf, 'bgColor')[0], theme) ?? colorOf(childrenNamed(pf, 'fgColor')[0], theme);
      if (bg) style.bg = { rgb: bg };
    }
    return { style, xml: ser.serializeToString(dxf).replace(/ xmlns(:\w+)?="[^"]*"/g, '').replace(/<(\/?)\w+:/g, '<$1') };
  });
}

/** Univer style -> a <dxf> element. */
export function dxfXml(style: CfStyle | undefined): string {
  const s = style ?? {};
  let font = '';
  if (s.bl) font += '<b/>';
  if (s.it) font += '<i/>';
  if (s.st?.s) font += '<strike/>';
  if (s.ul?.s) font += '<u/>';
  const cl = toArgb(s.cl?.rgb);
  if (cl) font += `<color rgb="${cl}"/>`;
  const bg = toArgb(s.bg?.rgb);
  const fill = bg ? `<fill><patternFill patternType="solid"><bgColor rgb="${bg}"/></patternFill></fill>` : '';
  return `<dxf>${font ? `<font>${font}</font>` : ''}${fill}</dxf>`;
}

// ---------- reading ----------

function cfvoIn(el: Element): CfValue | null {
  const type = el.getAttribute('type') ?? '';
  const valAttr = el.getAttribute('val');
  // x14 keeps the value in <xm:f>.
  const f = Array.from(el.children).find((c) => c.localName === 'f')?.textContent ?? null;
  const raw = valAttr ?? f;
  if (type === 'autoMin') return { type: 'min' };
  if (type === 'autoMax') return { type: 'max' };
  if (!VALUE_TYPES.has(type)) return null;
  if (type === 'min' || type === 'max') return { type };
  if (raw === null || raw.trim() === '') return { type, value: type === 'formula' ? '=0' : 0 };
  if (type === 'formula') return { type, value: `=${raw.replace(/^=/, '')}` };
  if (isNumber(raw)) return { type, value: Number(raw) };
  // A reference or formula where a number belongs: keep it working as a formula.
  return { type: 'formula', value: `=${raw.replace(/^=/, '')}` };
}

function cfvoOut(v: CfValue | undefined, x14 = false): string {
  const type = v && VALUE_TYPES.has(v.type) ? v.type : 'min';
  let val = '';
  if (type !== 'min' && type !== 'max') {
    const raw = v?.value ?? 0;
    val = type === 'formula' ? String(raw).replace(/^=/, '') : String(Number(raw) || 0);
  }
  if (x14) return `<x14:cfvo type="${type}">${type === 'min' || type === 'max' ? '' : `<xm:f>${escapeXml(val)}</xm:f>`}</x14:cfvo>`;
  return `<cfvo type="${type}"${type === 'min' || type === 'max' ? '' : ` val="${escapeXml(val)}"`}/>`;
}

/** Top-left cell of the first range, which relative references in rule formulas count from. */
function anchor(ranges: CellRange[]): string {
  return formatRange({ startRow: ranges[0].startRow, startColumn: ranges[0].startColumn, endRow: ranges[0].startRow, endColumn: ranges[0].startColumn });
}

function readIconSet(el: Element, theme: string[]): CfRule | null {
  void theme;
  const name = el.getAttribute('iconSet') ?? '3TrafficLights1';
  const n = ICON_COUNTS[name];
  if (!n) return null;
  const cfvos = childrenNamed(el, 'cfvo');
  if (cfvos.length !== n) return null;
  const reverse = truthy(el.getAttribute('reverse'));
  const values = cfvos.map((c) => ({ v: cfvoIn(c), gte: c.getAttribute('gte') === null || truthy(c.getAttribute('gte')) }));
  if (values.some((v) => !v.v)) return null;
  // Excel lists thresholds lowest first, icon 0 being the lowest; Univer lists the top icon first.
  const config = [];
  for (let i = 0; i < n; i++) {
    const excelIcon = n - 1 - i;
    const iconId = String(reverse ? n - 1 - i : i);
    if (i < n - 1) {
      config.push({ operator: values[excelIcon].gte ? 'greaterThanOrEqual' : 'greaterThan', value: values[excelIcon].v!, iconType: name, iconId });
    } else {
      config.push({ operator: 'lessThanOrEqual', value: { type: 'percent', value: Number.MAX_SAFE_INTEGER }, iconType: name, iconId });
    }
  }
  return { type: 'iconSet', isShowValue: el.getAttribute('showValue') === null || truthy(el.getAttribute('showValue')), config };
}

function readRule(el: Element, ranges: CellRange[], dxfs: { style: CfStyle }[], theme: string[]): CfRule | null {
  const type = el.getAttribute('type') ?? '';
  const dxfId = el.getAttribute('dxfId');
  const style = dxfId !== null && dxfs[Number(dxfId)] ? { ...dxfs[Number(dxfId)].style } : {};
  const formulas = childrenNamed(el, 'formula').map((f) => (f.textContent ?? '').trim());
  const hl = (subType: string, extra: Partial<CfRule> = {}): CfRule => ({ type: 'highlightCell', subType, style, ...extra });
  switch (type) {
    case 'cellIs': {
      const op = el.getAttribute('operator') ?? 'equal';
      if (!NUMBER_OPS.has(op)) return null;
      const two = op === 'between' || op === 'notBetween';
      if (formulas.length < (two ? 2 : 1)) return null;
      if (formulas.slice(0, two ? 2 : 1).every(isNumber)) {
        const nums = formulas.map(Number);
        return hl('number', { operator: op, value: two ? [nums[0], nums[1]] : nums[0] });
      }
      // A quoted text compared for (in)equality is Univer's text rule.
      const q = /^"([\s\S]*)"$/.exec(formulas[0]);
      if (q && (op === 'equal' || op === 'notEqual')) return hl('text', { operator: op, value: q[1].replace(/""/g, '"') });
      // Anything else compares against formulas: the same test as a formula rule.
      const a = anchor(ranges);
      const cmp: Record<string, string> = { equal: '=', notEqual: '<>', greaterThan: '>', greaterThanOrEqual: '>=', lessThan: '<', lessThanOrEqual: '<=' };
      const value = two
        ? `=${op === 'notBetween' ? 'NOT(' : ''}AND(${a}>=MIN(${formulas[0]},${formulas[1]}),${a}<=MAX(${formulas[0]},${formulas[1]}))${op === 'notBetween' ? ')' : ''}`
        : `=${a}${cmp[op]}(${formulas[0]})`;
      return hl('formula', { value });
    }
    case 'expression':
      return formulas[0] ? hl('formula', { value: `=${formulas[0]}` }) : null;
    case 'top10': {
      const rank = Number(el.getAttribute('rank') ?? 10);
      if (!Number.isFinite(rank) || rank < 1) return null;
      return hl('rank', { isBottom: truthy(el.getAttribute('bottom')), isPercent: truthy(el.getAttribute('percent')), value: rank });
    }
    case 'aboveAverage': {
      if (el.getAttribute('stdDev')) return null; // "n standard deviations above": no Univer equivalent
      const above = el.getAttribute('aboveAverage') === null || truthy(el.getAttribute('aboveAverage'));
      const eq = truthy(el.getAttribute('equalAverage'));
      return hl('average', { operator: above ? (eq ? 'greaterThanOrEqual' : 'greaterThan') : eq ? 'lessThanOrEqual' : 'lessThan' });
    }
    case 'duplicateValues':
      return hl('duplicateValues');
    case 'uniqueValues':
      return hl('uniqueValues');
    case 'timePeriod': {
      const p = el.getAttribute('timePeriod') ?? '';
      return PERIODS.has(p) ? hl('timePeriod', { operator: p }) : null;
    }
    case 'colorScale': {
      const cs = childrenNamed(el, 'colorScale')[0];
      if (!cs) return null;
      const cfvos = childrenNamed(cs, 'cfvo').map(cfvoIn);
      const colors = childrenNamed(cs, 'color').map((c) => colorOf(c, theme));
      if (cfvos.length < 2 || cfvos.length > 3 || cfvos.length !== colors.length || cfvos.some((c) => !c) || colors.some((c) => !c)) return null;
      return { type: 'colorScale', config: cfvos.map((v, index) => ({ index, color: colors[index]!, value: v! })) };
    }
    case 'dataBar': {
      const db = childrenNamed(el, 'dataBar')[0];
      if (!db) return null;
      const cfvos = childrenNamed(db, 'cfvo').map(cfvoIn);
      const color = colorOf(childrenNamed(db, 'color')[0], theme) ?? '#638EC6';
      if (cfvos.length !== 2 || !cfvos[0] || !cfvos[1]) return null;
      return {
        type: 'dataBar',
        isShowValue: db.getAttribute('showValue') === null || truthy(db.getAttribute('showValue')),
        config: { min: cfvos[0], max: cfvos[1], isGradient: true, positiveColor: color, nativeColor: '#FF0000' },
      };
    }
    case 'iconSet': {
      const is = childrenNamed(el, 'iconSet')[0];
      return is ? readIconSet(is, theme) : null;
    }
    default:
      if (TEXT_TYPES.has(type)) {
        const op = type === 'containsText' ? 'containsText' : type;
        const needsText = ['containsText', 'notContainsText', 'beginsWith', 'endsWith'].includes(op);
        const text = el.getAttribute('text');
        if (needsText && text === null) return null;
        return hl('text', needsText ? { operator: op, value: text ?? '' } : { operator: op });
      }
      return null;
  }
}

/** Conditional formats of one parsed worksheet (both the main ones and the x14 icon sets). */
export function readConditionalFormats(doc: Document, sheetKey: string, dxfs: { style: CfStyle; xml: string }[], theme: string[]): SheetCf {
  const out: SheetCf = { rules: [], kept: [] };
  const ser = new XMLSerializer();
  const found: { priority: number; entry?: CfEntry; kept?: SheetCf['kept'][number] }[] = [];
  let n = 0;
  for (const block of childrenNamed(doc.documentElement, 'conditionalFormatting')) {
    const sqref = block.getAttribute('sqref') ?? '';
    const ranges = sqref.split(/\s+/).map((r) => parseRange(r)).filter((r): r is CellRange => !!r);
    if (!ranges.length) continue;
    for (const el of childrenNamed(block, 'cfRule')) {
      const priority = Number(el.getAttribute('priority') ?? 1e9);
      const type = el.getAttribute('type') ?? '';
      // A data bar or icon set whose real definition lives in the x14 extension is read from there.
      if (type === 'iconSet' && childrenNamed(el, 'extLst').length && !childrenNamed(el, 'iconSet').length) continue;
      const rule = readRule(el, ranges, dxfs, theme);
      if (rule) {
        found.push({ priority, entry: { cfId: `${sheetKey}-cf${++n}`, ranges, stopIfTrue: truthy(el.getAttribute('stopIfTrue')), rule } });
      } else {
        const dxfId = el.getAttribute('dxfId');
        const xml = ser.serializeToString(el).replace(/ xmlns(:\w+)?="[^"]*"/g, '').replace(/<(\/?)\w+:/g, '<$1').replace(/\s(dxfId|priority)="[^"]*"/g, '');
        found.push({ priority, kept: { sqref: ranges.map(formatRange).join(' '), rule: xml, dxf: dxfId !== null ? (dxfs[Number(dxfId)]?.xml ?? null) : null } });
      }
    }
  }
  // Excel 2010+ icon sets (stars, triangles, boxes) are only in the x14 extension.
  for (const ext of doc.getElementsByTagNameNS(NS_X14, 'conditionalFormatting')) {
    const sqref = Array.from(ext.children).find((c) => c.localName === 'sqref')?.textContent ?? '';
    const ranges = sqref.split(/\s+/).map((r) => parseRange(r)).filter((r): r is CellRange => !!r);
    if (!ranges.length) continue;
    for (const el of childrenNamed(ext, 'cfRule')) {
      if (el.getAttribute('type') !== 'iconSet') continue;
      const is = childrenNamed(el, 'iconSet')[0];
      if (!is || childrenNamed(is, 'cfIcon').length) continue; // custom per-icon choices: not carried over
      const rule = readIconSet(is, theme);
      if (rule) found.push({ priority: Number(el.getAttribute('priority') ?? 1e9), entry: { cfId: `${sheetKey}-cf${++n}`, ranges, stopIfTrue: false, rule } });
    }
  }
  found.sort((a, b) => a.priority - b.priority);
  for (const f of found) {
    if (f.entry) out.rules.push(f.entry);
    else if (f.kept) out.kept.push(f.kept);
  }
  return out;
}

// ---------- writing ----------

const TEXT_FORMULA: Record<string, (a: string, t: string) => string> = {
  containsText: (a, t) => `NOT(ISERROR(SEARCH(${t},${a})))`,
  notContainsText: (a, t) => `ISERROR(SEARCH(${t},${a}))`,
  beginsWith: (a, t) => `LEFT(${a},LEN(${t}))=${t}`,
  endsWith: (a, t) => `RIGHT(${a},LEN(${t}))=${t}`,
  containsBlanks: (a) => `LEN(TRIM(${a}))=0`,
  notContainsBlanks: (a) => `LEN(TRIM(${a}))>0`,
  containsErrors: (a) => `ISERROR(${a})`,
  notContainsErrors: (a) => `NOT(ISERROR(${a}))`,
};
// The formulas Excel itself writes for "A date occurring...".
const PERIOD_FORMULA: Record<string, (a: string) => string> = {
  today: (a) => `FLOOR(${a},1)=TODAY()`,
  yesterday: (a) => `FLOOR(${a},1)=TODAY()-1`,
  tomorrow: (a) => `FLOOR(${a},1)=TODAY()+1`,
  last7Days: (a) => `AND(TODAY()-FLOOR(${a},1)<=6,FLOOR(${a},1)<=TODAY())`,
  thisMonth: (a) => `AND(MONTH(${a})=MONTH(TODAY()),YEAR(${a})=YEAR(TODAY()))`,
  lastMonth: (a) => `AND(MONTH(${a})=MONTH(EDATE(TODAY(),0-1)),YEAR(${a})=YEAR(EDATE(TODAY(),0-1)))`,
  nextMonth: (a) => `AND(MONTH(${a})=MONTH(EDATE(TODAY(),0+1)),YEAR(${a})=YEAR(EDATE(TODAY(),0+1)))`,
  thisWeek: (a) => `AND(TODAY()-ROUNDDOWN(${a},0)<=WEEKDAY(TODAY())-1,ROUNDDOWN(${a},0)-TODAY()<=7-WEEKDAY(TODAY()))`,
  lastWeek: (a) => `AND(TODAY()-ROUNDDOWN(${a},0)>=(WEEKDAY(TODAY())),TODAY()-ROUNDDOWN(${a},0)<(WEEKDAY(TODAY())+7))`,
  nextWeek: (a) => `AND(ROUNDDOWN(${a},0)-TODAY()>(7-WEEKDAY(TODAY())),ROUNDDOWN(${a},0)-TODAY()<(15-WEEKDAY(TODAY())))`,
};

const f = (s: string) => `<formula>${escapeXml(s)}</formula>`;
const quote = (s: string) => `"${s.replace(/"/g, '""')}"`;

export interface CfOutput {
  /** <conditionalFormatting> blocks for the sheet (main schema). */
  blocks: string[];
  /** x14 <x14:conditionalFormatting> blocks (icon sets the main schema cannot hold). */
  x14: string[];
}

/**
 * The sheet's conditional formatting XML. `addDxf` appends a differential style to the workbook
 * and returns its id. Priorities follow the order of `rules`, then the kept rules.
 */
export function conditionalFormatsXml(rules: CfEntry[], kept: SheetCf['kept'], addDxf: (xml: string) => number, newGuid: () => string): CfOutput {
  const out: CfOutput = { blocks: [], x14: [] };
  let priority = 0;
  for (const e of rules) {
    const ranges = (e.ranges ?? []).filter((r) => r && r.endRow >= r.startRow && r.endColumn >= r.startColumn);
    if (!ranges.length || !e.rule) continue;
    const sqref = ranges.map(formatRange).join(' ');
    const a = anchor(ranges);
    const r = e.rule;
    const stop = e.stopIfTrue ? ' stopIfTrue="1"' : '';
    const p = () => ++priority;
    const dx = () => addDxf(dxfXml(r.style));
    let rule = '';
    if (r.type === 'highlightCell') {
      const v = r.value;
      switch (r.subType) {
        case 'number': {
          const op = r.operator && NUMBER_OPS.has(r.operator) ? r.operator : 'equal';
          const two = op === 'between' || op === 'notBetween';
          const vals = two ? (Array.isArray(v) ? v : []) : [v];
          if (vals.length !== (two ? 2 : 1) || vals.some((x) => !Number.isFinite(Number(x)))) continue;
          rule = `<cfRule type="cellIs" dxfId="${dx()}" priority="${p()}"${stop} operator="${op}">${vals.map((x) => f(String(Number(x)))).join('')}</cfRule>`;
          break;
        }
        case 'text': {
          const op = r.operator ?? 'containsText';
          const text = String(v ?? '');
          if (op === 'equal' || op === 'notEqual') {
            rule = `<cfRule type="cellIs" dxfId="${dx()}" priority="${p()}"${stop} operator="${op}">${f(quote(text))}</cfRule>`;
          } else if (TEXT_FORMULA[op]) {
            const needsText = ['containsText', 'notContainsText', 'beginsWith', 'endsWith'].includes(op);
            const opAttr = needsText ? ` operator="${op === 'notContainsText' ? 'notContains' : op}" text="${escapeXml(text)}"` : '';
            rule = `<cfRule type="${op}" dxfId="${dx()}" priority="${p()}"${stop}${opAttr}>${f(TEXT_FORMULA[op](a, quote(text)))}</cfRule>`;
          } else continue;
          break;
        }
        case 'timePeriod': {
          const op = r.operator ?? '';
          if (!PERIOD_FORMULA[op]) continue;
          rule = `<cfRule type="timePeriod" dxfId="${dx()}" priority="${p()}"${stop} timePeriod="${op}">${f(PERIOD_FORMULA[op](a))}</cfRule>`;
          break;
        }
        case 'average': {
          const op = r.operator ?? 'greaterThan';
          const above = op === 'greaterThan' || op === 'greaterThanOrEqual';
          const eq = op === 'greaterThanOrEqual' || op === 'lessThanOrEqual';
          if (!['greaterThan', 'greaterThanOrEqual', 'lessThan', 'lessThanOrEqual'].includes(op)) continue;
          rule = `<cfRule type="aboveAverage" dxfId="${dx()}" priority="${p()}"${stop}${above ? '' : ' aboveAverage="0"'}${eq ? ' equalAverage="1"' : ''}/>`;
          break;
        }
        case 'rank': {
          const rank = Math.max(1, Math.min(1000, Math.round(Number(v) || 10)));
          rule = `<cfRule type="top10" dxfId="${dx()}" priority="${p()}"${stop}${r.isPercent ? ' percent="1"' : ''}${r.isBottom ? ' bottom="1"' : ''} rank="${rank}"/>`;
          break;
        }
        case 'duplicateValues':
        case 'uniqueValues':
          rule = `<cfRule type="${r.subType}" dxfId="${dx()}" priority="${p()}"${stop}/>`;
          break;
        case 'formula': {
          const text = String(v ?? '').replace(/^=/, '').trim();
          if (!text) continue;
          rule = `<cfRule type="expression" dxfId="${dx()}" priority="${p()}"${stop}>${f(text)}</cfRule>`;
          break;
        }
        default:
          continue;
      }
    } else if (r.type === 'colorScale') {
      const cfg = (Array.isArray(r.config) ? r.config : []) as { index: number; color: string; value: CfValue }[];
      const sorted = [...cfg].sort((x, y) => x.index - y.index).filter((c) => toArgb(c.color));
      if (sorted.length < 2 || sorted.length > 3) continue;
      rule = `<cfRule type="colorScale" priority="${p()}"><colorScale>${sorted.map((c) => cfvoOut(c.value)).join('')}${sorted.map((c) => `<color rgb="${toArgb(c.color)}"/>`).join('')}</colorScale></cfRule>`;
    } else if (r.type === 'dataBar') {
      const cfg = (r.config ?? {}) as { min?: CfValue; max?: CfValue; positiveColor?: string };
      const color = toArgb(cfg.positiveColor) ?? 'FF638EC6';
      rule = `<cfRule type="dataBar" priority="${p()}"><dataBar${r.isShowValue === false ? ' showValue="0"' : ''}>${cfvoOut(cfg.min ?? { type: 'min' })}${cfvoOut(cfg.max ?? { type: 'max' })}<color rgb="${color}"/></dataBar></cfRule>`;
    } else if (r.type === 'iconSet') {
      const cfg = (Array.isArray(r.config) ? r.config : []) as { operator: string; value: CfValue; iconType: string; iconId: string }[];
      const name = cfg[0]?.iconType;
      const n = name ? ICON_COUNTS[name] : 0;
      if (!n || cfg.length !== n || cfg.some((c) => c.iconType !== name)) continue; // mixed icons: Excel cannot hold them in a standard set
      const ids = cfg.map((c) => Number(c.iconId));
      const reverse = ids.every((id, i) => id === n - 1 - i) && n > 1;
      // Excel: thresholds lowest first; cfvo 0 is always the minimum.
      const thresholds = cfg.slice(0, n - 1).reverse();
      const cfvos = [{ v: { type: 'percent', value: 0 }, gte: true }, ...thresholds.map((c) => ({ v: c.value, gte: c.operator !== 'greaterThan' }))];
      const showValue = r.isShowValue === false ? ' showValue="0"' : '';
      if (X14_ONLY_ICONS.has(name!)) {
        const body = cfvos.map((c) => cfvoOut(c.v, true).replace('<x14:cfvo ', c.gte ? '<x14:cfvo ' : '<x14:cfvo gte="0" ')).join('');
        out.x14.push(
          `<x14:conditionalFormatting xmlns:xm="${NS_XM}"><x14:cfRule type="iconSet" priority="${p()}" id="${newGuid()}"><x14:iconSet iconSet="${name}"${showValue}${reverse ? ' reverse="1"' : ''}>${body}</x14:iconSet></x14:cfRule><xm:sqref>${sqref}</xm:sqref></x14:conditionalFormatting>`,
        );
        continue;
      }
      const body = cfvos.map((c) => cfvoOut(c.v).replace('<cfvo ', c.gte ? '<cfvo ' : '<cfvo gte="0" ')).join('');
      rule = `<cfRule type="iconSet" priority="${p()}"><iconSet iconSet="${name}"${showValue}${reverse ? ' reverse="1"' : ''}>${body}</iconSet></cfRule>`;
    } else continue;
    out.blocks.push(`<conditionalFormatting sqref="${sqref}">${rule}</conditionalFormatting>`);
  }
  for (const k of kept) {
    const dxfAttr = k.dxf ? ` dxfId="${addDxf(k.dxf)}"` : '';
    const rule = k.rule.replace(/^<cfRule\b/, `<cfRule${dxfAttr} priority="${++priority}"`);
    out.blocks.push(`<conditionalFormatting sqref="${escapeXml(k.sqref)}">${rule}</conditionalFormatting>`);
  }
  return out;
}

// Elements that come after <conditionalFormatting> in a worksheet (CT_Worksheet order).
const AFTER_CF = [
  'dataValidations', 'hyperlinks', 'printOptions', 'pageMargins', 'pageSetup', 'headerFooter', 'rowBreaks', 'colBreaks',
  'customProperties', 'cellWatches', 'ignoredErrors', 'smartTags', 'drawing', 'legacyDrawing', 'legacyDrawingHF',
  'drawingHF', 'picture', 'oleObjects', 'controls', 'webPublishItems', 'tableParts', 'extLst',
];

/** Replace a saved sheet's conditional formatting (main and x14) with `cf`. */
export function withConditionalFormatsXml(xml: string, cf: CfOutput): string {
  // Drop what is there: main blocks and the x14 conditional-formatting extension.
  let out = xml.replace(/<conditionalFormatting\b[^>]*?(?:\/>|>[\s\S]*?<\/conditionalFormatting>)/g, '');
  out = out.replace(new RegExp(`<ext\\b[^>]*uri="${X14_CF_URI.replace(/[{}]/g, '\\$&')}"[^>]*>[\\s\\S]*?</ext>`), '');
  out = out.replace(/<extLst>\s*<\/extLst>/, '');
  if (cf.blocks.length) {
    let at = -1;
    for (const name of AFTER_CF) {
      const m = new RegExp(`<${name}\\b`).exec(out);
      if (m) {
        at = m.index;
        break;
      }
    }
    if (at < 0) at = out.search(/<\/worksheet>\s*$/);
    if (at >= 0) out = out.slice(0, at) + cf.blocks.join('') + out.slice(at);
  }
  if (cf.x14.length) {
    const ext = `<ext uri="${X14_CF_URI}" xmlns:x14="${NS_X14}"><x14:conditionalFormattings>${cf.x14.join('')}</x14:conditionalFormattings></ext>`;
    if (/<extLst>/.test(out)) out = out.replace(/<extLst>/, `<extLst>${ext}`);
    else out = out.replace(/(<\/worksheet>\s*)$/, `<extLst>${ext}</extLst>$1`);
  }
  return out;
}

/** Append differential styles to styles.xml; returns the new XML. */
export function withDxfs(stylesXml: string, added: string[]): string {
  if (!added.length) return stylesXml;
  const full = /<dxfs\b[^>]*>([\s\S]*?)<\/dxfs>/.exec(stylesXml);
  if (full) {
    const count = (full[1].match(/<dxf\b/g) ?? []).length + added.length;
    return stylesXml.replace(full[0], `<dxfs count="${count}">${full[1]}${added.join('')}</dxfs>`);
  }
  const empty = /<dxfs\b[^>]*\/>/.exec(stylesXml);
  const block = `<dxfs count="${added.length}">${added.join('')}</dxfs>`;
  if (empty) return stylesXml.replace(empty[0], block);
  // dxfs sits after cellStyles in CT_Stylesheet.
  for (const next of ['<tableStyles', '<colors', '<extLst', '</styleSheet>']) {
    const i = stylesXml.indexOf(next);
    if (i >= 0) return stylesXml.slice(0, i) + block + stylesXml.slice(i);
  }
  return stylesXml;
}

/** Number of differential styles already in styles.xml (new ones are numbered after them). */
export function dxfCount(stylesXml: string): number {
  const full = /<dxfs\b[^>]*>([\s\S]*?)<\/dxfs>/.exec(stylesXml);
  return full ? (full[1].match(/<dxf\b/g) ?? []).length : 0;
}

/** Univer's conditional-formatting resource ({ sheetId: rules }) from a snapshot. Never throws. */
export function cfFromResources(resources: { name: string; data: string }[] | undefined): Record<string, CfEntry[]> {
  const res = resources?.find((r) => r.name === CF_RESOURCE);
  if (!res?.data) return {};
  try {
    const parsed = JSON.parse(res.data) as Record<string, CfEntry[]>;
    const out: Record<string, CfEntry[]> = {};
    for (const [id, rules] of Object.entries(parsed ?? {})) if (Array.isArray(rules)) out[id] = rules.filter((r) => r && Array.isArray(r.ranges) && r.rule);
    return out;
  } catch {
    return {};
  }
}
