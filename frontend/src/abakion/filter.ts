/**
 * AutoFilter (Data > Filter) between .xlsx and Univer's filter plugin.
 *
 * ExcelJS keeps only the filter's range, so the criteria (<filterColumn>) are read from the
 * opened file's XML and written into the saved file's XML here. Rows the filter hides are marked
 * hidden on save, as Excel does, so the sheet opens in Excel already filtered.
 *
 * Column numbers differ: Excel's colId counts from the filter's first column, Univer's is the
 * sheet column. Colour filters (Excel keeps them as a differential style id) are not carried over.
 */
import { childrenNamed, escapeXml, formatRange, parseRange, type CellRange } from './sheetxml';

export const FILTER_RESOURCE = 'SHEET_FILTER_PLUGIN';

const OPERATORS = new Set(['equal', 'greaterThan', 'greaterThanOrEqual', 'lessThan', 'lessThanOrEqual', 'notEqual']);

export interface CustomFilter {
  val: string | number;
  operator?: string;
}

export interface FilterColumn {
  colId: number;
  filters?: { blank?: true; filters?: string[] };
  customFilters?: { and?: 1; customFilters: CustomFilter[] };
}

export interface AutoFilter {
  ref: CellRange;
  filterColumns?: FilterColumn[];
  cachedFilteredOut?: number[];
}

/** The <autoFilter> of one parsed worksheet, as Univer's filter model. Null when there is none or it is unreadable. */
export function readAutoFilter(doc: Document): AutoFilter | null {
  const el = childrenNamed(doc.documentElement, 'autoFilter')[0];
  if (!el) return null;
  const ref = parseRange(el.getAttribute('ref'));
  if (!ref) return null;
  const width = ref.endColumn - ref.startColumn + 1;
  const columns: FilterColumn[] = [];
  const seen = new Set<number>();
  for (const fc of childrenNamed(el, 'filterColumn')) {
    const offset = Number(fc.getAttribute('colId'));
    if (!Number.isInteger(offset) || offset < 0 || offset >= width || seen.has(offset)) continue;
    const col: FilterColumn = { colId: ref.startColumn + offset };
    const filters = childrenNamed(fc, 'filters')[0];
    if (filters) {
      const values = childrenNamed(filters, 'filter')
        .map((f) => f.getAttribute('val'))
        .filter((v): v is string => v !== null);
      const blank = /^(1|true)$/i.test(filters.getAttribute('blank') ?? '');
      if (values.length || blank) {
        col.filters = {};
        if (values.length) col.filters.filters = values;
        if (blank) col.filters.blank = true;
      }
    }
    const custom = childrenNamed(fc, 'customFilters')[0];
    if (custom) {
      const list = childrenNamed(custom, 'customFilter')
        .slice(0, 2)
        .map((cf): CustomFilter | null => {
          const raw = cf.getAttribute('val');
          if (raw === null) return null;
          const op = cf.getAttribute('operator') ?? 'equal';
          if (!OPERATORS.has(op)) return null;
          const n = Number(raw);
          // Wildcards ("*abc*") and text stay strings; plain numbers compare as numbers.
          const val = raw.trim() !== '' && Number.isFinite(n) ? n : raw;
          return op === 'equal' ? { val } : { val, operator: op };
        })
        .filter((cf): cf is CustomFilter => !!cf);
      if (list.length) {
        col.customFilters = { customFilters: list };
        if (/^(1|true)$/i.test(custom.getAttribute('and') ?? '')) col.customFilters.and = 1;
      }
    }
    if (col.filters || col.customFilters) {
      columns.push(col);
      seen.add(offset);
    }
  }
  return columns.length ? { ref, filterColumns: columns } : { ref };
}

/** The <autoFilter> element for a filter model, or '' when the model has no usable range. */
export function autoFilterXml(af: AutoFilter, prefix = ''): string {
  const ref = af.ref;
  if (!ref || ref.endRow < ref.startRow || ref.endColumn < ref.startColumn) return '';
  const t = (name: string) => `${prefix}${name}`;
  const cols = (af.filterColumns ?? [])
    .filter((c) => c.colId >= ref.startColumn && c.colId <= ref.endColumn)
    .sort((a, b) => a.colId - b.colId)
    .map((c) => {
      let inner = '';
      if (c.filters && (c.filters.blank || c.filters.filters?.length)) {
        const vals = (c.filters.filters ?? []).map((v) => `<${t('filter')} val="${escapeXml(String(v))}"/>`).join('');
        inner += `<${t('filters')}${c.filters.blank ? ' blank="1"' : ''}>${vals}</${t('filters')}>`;
      }
      const list = (c.customFilters?.customFilters ?? []).slice(0, 2);
      if (list.length) {
        const items = list
          .map((cf) => {
            const op = cf.operator && cf.operator !== 'equal' && OPERATORS.has(cf.operator) ? ` operator="${cf.operator}"` : '';
            return `<${t('customFilter')}${op} val="${escapeXml(String(cf.val))}"/>`;
          })
          .join('');
        inner += `<${t('customFilters')}${c.customFilters?.and ? ' and="1"' : ''}>${items}</${t('customFilters')}>`;
      }
      return inner ? `<${t('filterColumn')} colId="${c.colId - ref.startColumn}">${inner}</${t('filterColumn')}>` : '';
    })
    .join('');
  const refText = formatRange(ref);
  return cols ? `<${t('autoFilter')} ref="${refText}">${cols}</${t('autoFilter')}>` : `<${t('autoFilter')} ref="${refText}"/>`;
}

/**
 * Put a filter's criteria into a saved sheet's XML, replacing the bare <autoFilter> ExcelJS wrote.
 * The sheet is returned unchanged when it has no <autoFilter> to replace.
 */
export function withAutoFilterXml(xml: string, af: AutoFilter): string {
  const m = /<((?:[\w.-]+:)?)autoFilter\b[^>]*?(?:\/>|>[\s\S]*?<\/\1autoFilter>)/.exec(xml);
  if (!m) return xml;
  const next = autoFilterXml(af, m[1]);
  if (!next) return xml;
  return xml.slice(0, m.index) + next + xml.slice(m.index + m[0].length);
}

/** Univer's filter resource ({ sheetId: model }) from a snapshot's resources. Never throws. */
export function filtersFromResources(resources: { name: string; data: string }[] | undefined): Record<string, AutoFilter> {
  const res = resources?.find((r) => r.name === FILTER_RESOURCE);
  if (!res?.data) return {};
  try {
    const parsed = JSON.parse(res.data) as Record<string, AutoFilter>;
    const out: Record<string, AutoFilter> = {};
    for (const [id, af] of Object.entries(parsed ?? {})) {
      if (af && af.ref && Number.isInteger(af.ref.startRow) && Number.isInteger(af.ref.startColumn)) out[id] = af;
    }
    return out;
  } catch {
    return {};
  }
}
