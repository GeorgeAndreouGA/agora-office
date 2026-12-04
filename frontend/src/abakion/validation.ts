/**
 * Data validation (Data > Data validation: drop-down lists, number/date/length limits, custom
 * formulas) between .xlsx and Univer's data-validation plugin.
 *
 * Read from and written to the sheet XML directly: ExcelJS expands every rule into one entry per
 * cell (a whole-column list becomes a million entries) and turns formula limits into numbers.
 * Rules Univer has no editor for (time limits) are kept as they were, verbatim.
 */
import { childrenNamed, escapeXml, formatRange, parseRange, type CellRange } from './sheetxml';

export const VALIDATION_RESOURCE = 'SHEET_DATA_VALIDATION_PLUGIN';

const TYPES = new Set(['list', 'whole', 'decimal', 'date', 'textLength', 'custom', 'none']);
const OPERATORS = new Set(['between', 'notBetween', 'equal', 'notEqual', 'greaterThan', 'greaterThanOrEqual', 'lessThan', 'lessThanOrEqual']);
const ERROR_STYLE_IN: Record<string, number> = { information: 0, stop: 1, warning: 2 };
const ERROR_STYLE_OUT: Record<number, string> = { 0: 'information', 1: 'stop', 2: 'warning' };
const EXCEL_EPOCH_MS = Date.UTC(1899, 11, 30);
// Excel's own limit for an explicit list (the text between the quotes).
const MAX_LIST_CHARS = 255;

export interface ValidationRule {
  uid: string;
  type: string;
  ranges: CellRange[];
  operator?: string;
  formula1?: string;
  formula2?: string;
  allowBlank?: boolean;
  /**
   * Excel's own "Ignore blank". Univer marks empty cells invalid unless allowBlank is on, which
   * Excel never does (blank cells are not checked), so the editor always gets allowBlank on and
   * the file's setting rides along here to be written back.
   */
  xlsxAllowBlank?: boolean;
  showDropDown?: boolean;
  /** Univer's cell look for lists: 0 plain text (Excel's hidden arrow), 1 arrow, 2 chips. */
  renderMode?: number;
  showErrorMessage?: boolean;
  error?: string;
  errorTitle?: string;
  errorStyle?: number;
  showInputMessage?: boolean;
  prompt?: string;
  promptTitle?: string;
}

export interface SheetValidations {
  rules: ValidationRule[];
  /** <dataValidation> elements Univer cannot edit, written back unchanged. */
  kept: string[];
}

const truthy = (v: string | null) => v !== null && /^(1|true)$/i.test(v);

function serialToIso(serial: number): string | null {
  if (!Number.isFinite(serial) || serial < 1 || serial > 2_958_465) return null; // 1900-01-01 .. 9999-12-31
  const d = new Date(EXCEL_EPOCH_MS + Math.floor(serial) * 86_400_000);
  return d.toISOString().slice(0, 10);
}

function isoToSerial(iso: string): number | null {
  const m = /^(\d{4})-(\d{1,2})-(\d{1,2})$/.exec(iso.trim());
  if (!m) return null;
  const t = Date.UTC(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
  const d = new Date(t);
  if (d.getUTCFullYear() !== Number(m[1]) || d.getUTCMonth() !== Number(m[2]) - 1) return null; // 2024-02-31
  return Math.round((t - EXCEL_EPOCH_MS) / 86_400_000);
}

/** Excel formula text -> Univer's form: numbers stay numbers, anything else is a "=" formula. */
function formulaIn(type: string, f: string | undefined): string | undefined {
  if (f === undefined) return undefined;
  const text = f.trim();
  if (text === '') return undefined;
  if (type === 'list') {
    // An explicit list: "a,b,c" (quotes doubled inside). Otherwise a range or name.
    const m = /^"([\s\S]*)"$/.exec(text);
    return m ? m[1].replace(/""/g, '"') : `=${text}`;
  }
  if (type === 'custom') return `=${text}`;
  if (/^[-+]?(\d+\.?\d*|\.\d+)(e[-+]?\d+)?$/i.test(text)) {
    if (type === 'date') return serialToIso(Number(text)) ?? text;
    return String(Number(text));
  }
  return `=${text}`;
}

/** Univer formula -> Excel formula text. Returns null when it cannot be written. */
function formulaOut(type: string, f: string | undefined): string | null {
  if (f === undefined || f === null) return null;
  const text = String(f).trim();
  if (text === '') return null;
  if (text.startsWith('=')) return text.slice(1) || null;
  if (type === 'list' || type === 'listMultiple' || type === 'checkbox') {
    const quoted = text.replace(/"/g, '""');
    return quoted.length > MAX_LIST_CHARS ? null : `"${quoted}"`;
  }
  if (type === 'date') {
    const serial = isoToSerial(text);
    if (serial !== null) return String(serial);
  }
  return Number.isFinite(Number(text)) ? String(Number(text)) : `"${text.replace(/"/g, '""')}"`;
}

function textOf(el: Element, local: string): string | undefined {
  const c = childrenNamed(el, local)[0];
  return c ? (c.textContent ?? '') : undefined;
}

/** The <dataValidations> of one parsed worksheet. */
export function readValidations(doc: Document, sheetKey: string): SheetValidations {
  const out: SheetValidations = { rules: [], kept: [] };
  const box = childrenNamed(doc.documentElement, 'dataValidations')[0];
  if (!box) return out;
  const ser = new XMLSerializer();
  childrenNamed(box, 'dataValidation').forEach((el, i) => {
    const type = el.getAttribute('type') ?? 'none';
    const ranges = (el.getAttribute('sqref') ?? '')
      .split(/\s+/)
      .map((r) => parseRange(r))
      .filter((r): r is CellRange => !!r);
    if (!ranges.length) return;
    if (!TYPES.has(type)) {
      // Stored without namespace declarations or prefixes: it goes back into an unprefixed sheet.
      out.kept.push(ser.serializeToString(el).replace(/ xmlns(:\w+)?="[^"]*"/g, '').replace(/<(\/?)\w+:/g, '<$1'));
      return;
    }
    const rule: ValidationRule = { uid: `${sheetKey}-dv${i + 1}`, type, ranges };
    const op = el.getAttribute('operator');
    if (type !== 'list' && type !== 'custom' && type !== 'none') rule.operator = op && OPERATORS.has(op) ? op : 'between';
    const f1 = formulaIn(type, textOf(el, 'formula1'));
    const f2 = formulaIn(type, textOf(el, 'formula2'));
    if (f1 !== undefined) rule.formula1 = f1;
    if (f2 !== undefined && (rule.operator === 'between' || rule.operator === 'notBetween')) rule.formula2 = f2;
    rule.allowBlank = true;
    rule.xlsxAllowBlank = truthy(el.getAttribute('allowBlank'));
    // Excel's showDropDown="1" means the in-cell arrow is HIDDEN.
    if (type === 'list' && truthy(el.getAttribute('showDropDown'))) {
      rule.showDropDown = false;
      rule.renderMode = 0;
    }
    rule.showErrorMessage = truthy(el.getAttribute('showErrorMessage'));
    rule.showInputMessage = truthy(el.getAttribute('showInputMessage'));
    rule.errorStyle = ERROR_STYLE_IN[el.getAttribute('errorStyle') ?? 'stop'] ?? 1;
    for (const k of ['error', 'errorTitle', 'prompt', 'promptTitle'] as const) {
      const v = el.getAttribute(k);
      if (v) rule[k] = v;
    }
    out.rules.push(rule);
  });
  return out;
}

/** One rule as a <dataValidation> element, or '' when it cannot be written as Excel validation. */
export function validationXml(rule: ValidationRule, prefix = ''): string {
  const ranges = (rule.ranges ?? []).filter((r) => r && r.endRow >= r.startRow && r.endColumn >= r.startColumn);
  if (!ranges.length) return '';
  let type = rule.type;
  let f1 = formulaOut(type, rule.formula1);
  let f2 = formulaOut(type, rule.formula2);
  if (type === 'listMultiple') type = 'list';
  if (type === 'checkbox') {
    // Excel has no tick boxes in validation: allow the two values as a list.
    const on = rule.formula1 ?? 'TRUE';
    const off = rule.formula2 ?? 'FALSE';
    f1 = formulaOut('list', `${on},${off}`);
    f2 = null;
    type = 'list';
  }
  if (type === 'any') type = 'none';
  if (!TYPES.has(type)) return '';
  if (type === 'list' && f1 === null) return '';
  if (type === 'custom' && f1 === null) return '';
  const ranged = type !== 'list' && type !== 'custom' && type !== 'none';
  if (ranged && f1 === null) return '';
  const op = ranged && rule.operator && OPERATORS.has(rule.operator) ? rule.operator : ranged ? 'between' : '';
  const two = op === 'between' || op === 'notBetween';
  if (two && f2 === null) return '';
  const attrs: string[] = [];
  if (type !== 'none') attrs.push(`type="${type}"`);
  if (rule.errorStyle !== undefined && rule.errorStyle !== 1 && ERROR_STYLE_OUT[rule.errorStyle]) attrs.push(`errorStyle="${ERROR_STYLE_OUT[rule.errorStyle]}"`);
  if (op && op !== 'between') attrs.push(`operator="${op}"`);
  if (typeof rule.xlsxAllowBlank === 'boolean' ? rule.xlsxAllowBlank : rule.allowBlank) attrs.push('allowBlank="1"');
  if (type === 'list' && (rule.showDropDown === false || rule.renderMode === 0)) attrs.push('showDropDown="1"');
  if (rule.showInputMessage) attrs.push('showInputMessage="1"');
  if (rule.showErrorMessage) attrs.push('showErrorMessage="1"');
  // Excel limits: titles 32 characters, messages 255.
  if (rule.errorTitle) attrs.push(`errorTitle="${escapeXml(rule.errorTitle.slice(0, 32))}"`);
  if (rule.error) attrs.push(`error="${escapeXml(rule.error.slice(0, 255))}"`);
  if (rule.promptTitle) attrs.push(`promptTitle="${escapeXml(rule.promptTitle.slice(0, 32))}"`);
  if (rule.prompt) attrs.push(`prompt="${escapeXml(rule.prompt.slice(0, 255))}"`);
  attrs.push(`sqref="${ranges.map(formatRange).join(' ')}"`);
  const t = (n: string) => `${prefix}${n}`;
  let inner = '';
  if (f1 !== null && type !== 'none') inner += `<${t('formula1')}>${escapeXml(f1)}</${t('formula1')}>`;
  if (two && f2 !== null) inner += `<${t('formula2')}>${escapeXml(f2)}</${t('formula2')}>`;
  return `<${t('dataValidation')} ${attrs.join(' ')}>${inner}</${t('dataValidation')}>`;
}

// Elements that come after <dataValidations> in a worksheet (CT_Worksheet order).
const AFTER_VALIDATIONS = [
  'hyperlinks', 'printOptions', 'pageMargins', 'pageSetup', 'headerFooter', 'rowBreaks', 'colBreaks',
  'customProperties', 'cellWatches', 'ignoredErrors', 'smartTags', 'drawing', 'legacyDrawing',
  'legacyDrawingHF', 'drawingHF', 'picture', 'oleObjects', 'controls', 'webPublishItems', 'tableParts', 'extLst',
];

/**
 * Replace a saved sheet's <dataValidations> with these rules (plus the kept ones), or remove it
 * when there are none. Inserted at the place the schema requires.
 */
export function withValidationsXml(xml: string, rules: ValidationRule[], kept: string[] = []): string {
  const root = /<((?:[\w.-]+:)?)worksheet\b/.exec(xml);
  const prefix = root?.[1] ?? '';
  const body = [...rules.map((r) => validationXml(r, prefix)).filter(Boolean), ...kept.map((k) => (prefix ? k.replace(/<(\/?)(?!\w+:)/g, `<$1${prefix}`) : k))];
  const existing = new RegExp(`<${prefix}dataValidations\\b[^>]*?(?:/>|>[\\s\\S]*?</${prefix}dataValidations>)`);
  const block = body.length ? `<${prefix}dataValidations count="${body.length}">${body.join('')}</${prefix}dataValidations>` : '';
  if (existing.test(xml)) return xml.replace(existing, () => block);
  if (!block) return xml;
  for (const name of AFTER_VALIDATIONS) {
    const m = new RegExp(`<${prefix}${name}\\b`).exec(xml);
    if (m) return xml.slice(0, m.index) + block + xml.slice(m.index);
  }
  const end = new RegExp(`</${prefix}worksheet>\\s*$`).exec(xml);
  return end ? xml.slice(0, end.index) + block + xml.slice(end.index) : xml;
}

/** Univer's validation resource ({ sheetId: rules }) from a snapshot. Never throws. */
export function validationsFromResources(resources: { name: string; data: string }[] | undefined): Record<string, ValidationRule[]> {
  const res = resources?.find((r) => r.name === VALIDATION_RESOURCE);
  if (!res?.data) return {};
  try {
    const parsed = JSON.parse(res.data) as Record<string, ValidationRule[]>;
    const out: Record<string, ValidationRule[]> = {};
    for (const [id, rules] of Object.entries(parsed ?? {})) if (Array.isArray(rules)) out[id] = rules.filter((r) => r && Array.isArray(r.ranges));
    return out;
  } catch {
    return {};
  }
}
