/**
 * Charts (DrawingML c:chartSpace): read for display, written for charts made or edited in Pinax.
 *
 * Pinax understands the common kinds: column and bar (clustered, stacked, 100% stacked), line,
 * area, pie, doughnut and scatter. A chart of another kind (radar, stock, combination charts,
 * the 2016 kinds such as waterfall) is still shown from its saved picture or as a labelled box,
 * and is never rewritten.
 *
 * Editing the data of a chart from the file keeps its formatting: only the series, categories,
 * values and title are replaced, in the same XML. Every edited or new chart gets a small embedded
 * workbook with its data, so PowerPoint's Edit Data opens the numbers that are shown.
 */
import { strToU8, zipSync } from 'fflate';

export const NS_C = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
const NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

export type ChartKind = 'column' | 'bar' | 'line' | 'area' | 'pie' | 'doughnut' | 'scatter';
export type Grouping = 'clustered' | 'stacked' | 'percentStacked';
export type LegendPos = 'r' | 'l' | 't' | 'b' | 'tr';

export interface ChartSeries {
  name: string;
  values: (number | null)[];
  /** Scatter: x values (categories are ignored). */
  x?: (number | null)[];
  /** Hex colour of the series, when the file sets one. */
  color: string | null;
  /** Pie and doughnut: per-slice colours from the file, by point index. */
  pointColors?: Record<number, string>;
  /** Line: the points have markers. */
  markers?: boolean;
}

export interface ChartData {
  kind: ChartKind;
  grouping: Grouping;
  title: string | null;
  categories: string[];
  series: ChartSeries[];
  legend: LegendPos | null;
  /** Value labels on the points. */
  labels: boolean;
  /** The file draws more than one kind of chart in one plot (a combination chart): shown, not edited. */
  combo?: boolean;
}

export const CHART_KINDS: { kind: ChartKind; label: string }[] = [
  { kind: 'column', label: 'Column' },
  { kind: 'bar', label: 'Bar' },
  { kind: 'line', label: 'Line' },
  { kind: 'area', label: 'Area' },
  { kind: 'pie', label: 'Pie' },
  { kind: 'doughnut', label: 'Doughnut' },
  { kind: 'scatter', label: 'Scatter' },
];

/** PowerPoint's sample data for a new chart. */
export function sampleChart(kind: ChartKind): ChartData {
  if (kind === 'pie' || kind === 'doughnut') {
    return {
      kind,
      grouping: 'clustered',
      title: 'Sales',
      categories: ['1st Qtr', '2nd Qtr', '3rd Qtr', '4th Qtr'],
      series: [{ name: 'Sales', values: [8.2, 3.2, 1.4, 1.2], color: null }],
      legend: 'b',
      labels: false,
    };
  }
  if (kind === 'scatter') {
    return {
      kind,
      grouping: 'clustered',
      title: null,
      categories: [],
      series: [{ name: 'Y-Values', x: [0.7, 1.8, 2.6], values: [2.7, 3.2, 0.8], color: null }],
      legend: null,
      labels: false,
    };
  }
  return {
    kind,
    grouping: 'clustered',
    title: null,
    categories: ['Category 1', 'Category 2', 'Category 3', 'Category 4'],
    series: [
      { name: 'Series 1', values: [4.3, 2.5, 3.5, 4.5], color: null },
      { name: 'Series 2', values: [2.4, 4.4, 1.8, 2.8], color: null },
      { name: 'Series 3', values: [2, 2, 3, 5], color: null },
    ],
    legend: 'b',
    labels: false,
  };
}

// ---------------------------------------------------------------- reading

const kidC = (el: Element | null | undefined, local: string): Element | null =>
  el ? (Array.from(el.children).find((k) => k.namespaceURI === NS_C && k.localName === local) ?? null) : null;
const kidsC = (el: Element | null | undefined, local: string): Element[] =>
  el ? Array.from(el.children).filter((k) => k.namespaceURI === NS_C && k.localName === local) : [];
const val = (el: Element | null | undefined) => el?.getAttribute('val') ?? null;

const PLOTS = ['barChart', 'bar3DChart', 'lineChart', 'line3DChart', 'areaChart', 'area3DChart', 'pieChart', 'pie3DChart', 'doughnutChart', 'scatterChart'];
const OTHER_PLOTS = ['radarChart', 'bubbleChart', 'stockChart', 'surfaceChart', 'surface3DChart', 'ofPieChart'];

/** The plot elements of a chart, first to last. */
export function plotsOf(doc: Document): Element[] {
  const area = kidC(kidC(doc.documentElement, 'chart'), 'plotArea');
  return area ? Array.from(area.children).filter((k) => k.namespaceURI === NS_C && (PLOTS.includes(k.localName) || OTHER_PLOTS.includes(k.localName))) : [];
}

/** Points of a c:strCache / c:numCache / c:strLit / c:numLit, by index, as text. */
function points(cache: Element | null): string[] {
  if (!cache) return [];
  const count = Number(val(kidC(cache, 'ptCount'))) || 0;
  const out: string[] = new Array(count).fill('');
  for (const pt of kidsC(cache, 'pt')) {
    const i = Number(pt.getAttribute('idx'));
    if (!Number.isInteger(i) || i < 0 || i > 100000) continue;
    out[i] = kidC(pt, 'v')?.textContent ?? '';
  }
  return out;
}

/** The cached values of a data source (c:cat, c:val, c:xVal, c:yVal, c:tx). */
function sourceTexts(src: Element | null): string[] {
  if (!src) return [];
  const ref = kidC(src, 'strRef') ?? kidC(src, 'numRef');
  if (ref) return points(kidC(ref, 'strCache') ?? kidC(ref, 'numCache'));
  const lit = kidC(src, 'strLit') ?? kidC(src, 'numLit');
  if (lit) return points(lit);
  const multi = kidC(src, 'multiLvlStrRef');
  if (multi) {
    // Several levels of labels: the innermost (first) level names each point.
    const lvl = kidC(kidC(multi, 'multiLvlStrCache'), 'lvl');
    const count = Number(val(kidC(kidC(multi, 'multiLvlStrCache'), 'ptCount'))) || 0;
    const out = new Array(count).fill('');
    for (const pt of kidsC(lvl, 'pt')) out[Number(pt.getAttribute('idx'))] = kidC(pt, 'v')?.textContent ?? '';
    return out;
  }
  const v = kidC(src, 'v');
  return v ? [v.textContent ?? ''] : [];
}

const toNum = (s: string): number | null => {
  if (s.trim() === '') return null;
  const n = Number(s);
  return Number.isFinite(n) ? n : null;
};

function richText(el: Element | null): string {
  if (!el) return '';
  return Array.from(el.getElementsByTagNameNS(NS_A, 'p'))
    .map((p) => Array.from(p.getElementsByTagNameNS(NS_A, 't')).map((t) => t.textContent ?? '').join(''))
    .join('\n');
}

/**
 * The chart's data, or null for a kind Pinax does not draw. `colorOf` turns a DrawingML fill
 * (a:solidFill and friends) into a hex colour, with the slide's theme.
 */
export function readChart(doc: Document, colorOf: (fillParent: Element | null) => string | null): ChartData | null {
  const root = doc.documentElement;
  if (root.namespaceURI !== NS_C || root.localName !== 'chartSpace') return null;
  const chart = kidC(root, 'chart');
  const plots = plotsOf(doc);
  const plot = plots[0];
  if (!plot || OTHER_PLOTS.includes(plot.localName)) return null;
  const name = plot.localName.replace('3D', '');
  let kind: ChartKind;
  if (name === 'barChart') kind = val(kidC(plot, 'barDir')) === 'bar' ? 'bar' : 'column';
  else if (name === 'lineChart') kind = 'line';
  else if (name === 'areaChart') kind = 'area';
  else if (name === 'pieChart') kind = 'pie';
  else if (name === 'doughnutChart') kind = 'doughnut';
  else kind = 'scatter';
  const g = val(kidC(plot, 'grouping'));
  const grouping: Grouping = g === 'stacked' ? 'stacked' : g === 'percentStacked' ? 'percentStacked' : 'clustered';

  let categories: string[] = [];
  const series: ChartSeries[] = kidsC(plot, 'ser').map((ser, i) => {
    const tx = sourceTexts(kidC(ser, 'tx'));
    const cats = sourceTexts(kidC(ser, 'cat'));
    if (cats.length > categories.length) categories = cats;
    const values = sourceTexts(kidC(ser, kind === 'scatter' ? 'yVal' : 'val')).map(toNum);
    const s: ChartSeries = { name: tx[0] || `Series ${i + 1}`, values, color: colorOf(kidC(ser, 'spPr')) };
    if (kind === 'scatter') s.x = sourceTexts(kidC(ser, 'xVal')).map(toNum);
    if (kind === 'line') {
      // A series' own symbol wins; without one, the chart-wide "show markers" decides.
      const sym = val(kidC(kidC(ser, 'marker'), 'symbol'));
      if (sym ? sym !== 'none' : val(kidC(plot, 'marker')) !== '0') s.markers = true;
    }
    const pc: Record<number, string> = {};
    for (const dpt of kidsC(ser, 'dPt')) {
      const c = colorOf(kidC(dpt, 'spPr'));
      if (c) pc[Number(val(kidC(dpt, 'idx')))] = c;
    }
    if (Object.keys(pc).length) s.pointColors = pc;
    return s;
  });
  const n = Math.max(categories.length, ...series.map((s) => s.values.length));
  if (kind !== 'scatter') {
    for (let i = categories.length; i < n; i++) categories.push(String(i + 1));
    for (const s of series) while (s.values.length < n) s.values.push(null);
  }

  const titleEl = kidC(chart, 'title');
  let title: string | null = titleEl ? richText(kidC(kidC(titleEl, 'tx'), 'rich')) || sourceTexts(kidC(titleEl, 'tx'))[0] || null : null;
  // An automatic title (no text of its own) is the series name, when there is one series.
  if (titleEl && !title && series.length === 1) title = series[0].name;
  if (!titleEl && val(kidC(chart, 'autoTitleDeleted')) !== '1' && series.length === 1 && (kind === 'pie' || kind === 'doughnut')) title = series[0].name;

  const legendEl = kidC(chart, 'legend');
  const lp = val(kidC(legendEl, 'legendPos')) ?? 'r';
  const legend: LegendPos | null = legendEl ? ((['r', 'l', 't', 'b', 'tr'].includes(lp) ? lp : 'r') as LegendPos) : null;
  const showVal = (el: Element | null) => val(kidC(kidC(el, 'dLbls'), 'showVal')) === '1' || val(kidC(kidC(el, 'dLbls'), 'showPercent')) === '1';
  const labels = showVal(plot) || kidsC(plot, 'ser').some(showVal);
  return { kind, grouping, title, categories, series, legend, labels, combo: plots.length > 1 || undefined };
}

// ---------------------------------------------------------------- the data as a worksheet

/** Column letters for 0-based index. */
const col = (i: number) => {
  let s = '';
  for (let n = i + 1; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
  return s;
};
const SHEET = 'Sheet1';

/** Where each piece of data sits in the embedded worksheet, as chart formulas. */
export function chartRefs(data: ChartData) {
  const rows = data.kind === 'scatter' ? Math.max(0, ...data.series.map((s) => Math.max(s.values.length, s.x?.length ?? 0))) : data.categories.length;
  const last = rows + 1;
  if (data.kind === 'scatter') {
    // A: x values of the first series; then one y column per series.
    return {
      cat: `${SHEET}!$A$2:$A$${last}`,
      name: (k: number) => `${SHEET}!$${col(k + 1)}$1`,
      values: (k: number) => `${SHEET}!$${col(k + 1)}$2:$${col(k + 1)}$${last}`,
      rows,
    };
  }
  return {
    cat: `${SHEET}!$A$2:$A$${last}`,
    name: (k: number) => `${SHEET}!$${col(k + 1)}$1`,
    values: (k: number) => `${SHEET}!$${col(k + 1)}$2:$${col(k + 1)}$${last}`,
    rows,
  };
}

const xesc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

/** A minimal .xlsx holding the chart's data, laid out as PowerPoint lays it out. */
export function chartWorkbook(data: ChartData): Uint8Array {
  const refs = chartRefs(data);
  const cell = (r: number, c: number, v: string | number | null) => {
    const ref = `${col(c)}${r}`;
    if (v === null || v === '') return '';
    if (typeof v === 'number') return `<c r="${ref}"><v>${v}</v></c>`;
    return `<c r="${ref}" t="inlineStr"><is><t xml:space="preserve">${xesc(v)}</t></is></c>`;
  };
  const rows: string[] = [];
  const head = [cell(1, 0, data.kind === 'scatter' ? 'X-Values' : ''), ...data.series.map((s, k) => cell(1, k + 1, s.name))].join('');
  rows.push(`<row r="1">${head}</row>`);
  for (let i = 0; i < refs.rows; i++) {
    const first = data.kind === 'scatter' ? (data.series[0]?.x?.[i] ?? null) : (data.categories[i] ?? '');
    const cells = [cell(i + 2, 0, first), ...data.series.map((s, k) => cell(i + 2, k + 1, s.values[i] ?? null))].join('');
    rows.push(`<row r="${i + 2}">${cells}</row>`);
  }
  const head1 = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
  const files = {
    '[Content_Types].xml': strToU8(
      `${head1}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>`,
    ),
    '_rels/.rels': strToU8(
      `${head1}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
    ),
    'xl/workbook.xml': strToU8(
      `${head1}<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="${NS_R}"><sheets><sheet name="${SHEET}" sheetId="1" r:id="rId1"/></sheets></workbook>`,
    ),
    'xl/_rels/workbook.xml.rels': strToU8(
      `${head1}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`,
    ),
    'xl/worksheets/sheet1.xml': strToU8(
      `${head1}<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>${rows.join('')}</sheetData></worksheet>`,
    ),
  };
  return zipSync(files, { level: 6 });
}

// ---------------------------------------------------------------- writing

const numCache = (vals: (number | null)[], fmt = 'General') =>
  `<c:numCache><c:formatCode>${fmt}</c:formatCode><c:ptCount val="${vals.length}"/>${vals
    .map((v, i) => (v === null || !Number.isFinite(v) ? '' : `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`))
    .join('')}</c:numCache>`;
const strCache = (vals: string[]) =>
  `<c:strCache><c:ptCount val="${vals.length}"/>${vals.map((v, i) => `<c:pt idx="${i}"><c:v>${xesc(v)}</c:v></c:pt>`).join('')}</c:strCache>`;

function serParts(data: ChartData, k: number) {
  const refs = chartRefs(data);
  const s = data.series[k];
  const tx = `<c:tx><c:strRef><c:f>${refs.name(k)}</c:f>${strCache([s.name])}</c:strRef></c:tx>`;
  if (data.kind === 'scatter') {
    const xs = Array.from({ length: refs.rows }, (_, i) => data.series[0]?.x?.[i] ?? null);
    const ys = Array.from({ length: refs.rows }, (_, i) => s.values[i] ?? null);
    return {
      tx,
      cat: `<c:xVal><c:numRef><c:f>${refs.cat}</c:f>${numCache(xs)}</c:numRef></c:xVal>`,
      val: `<c:yVal><c:numRef><c:f>${refs.values(k)}</c:f>${numCache(ys)}</c:numRef></c:yVal>`,
    };
  }
  const vals = data.categories.map((_, i) => s.values[i] ?? null);
  return {
    tx,
    cat: `<c:cat><c:strRef><c:f>${refs.cat}</c:f>${strCache(data.categories)}</c:strRef></c:cat>`,
    val: `<c:val><c:numRef><c:f>${refs.values(k)}</c:f>${numCache(vals)}</c:numRef></c:val>`,
  };
}

const fillXml = (k: number, color: string | null) =>
  color ? `<a:solidFill><a:srgbClr val="${color}"/></a:solidFill>` : `<a:solidFill><a:schemeClr val="accent${(k % 6) + 1}"/></a:solidFill>`;

function titleXml(title: string) {
  return `<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/>${title
    .split('\n')
    .map((line) => `<a:p><a:pPr><a:defRPr sz="1862" b="0"/></a:pPr><a:r><a:rPr lang="en-US"/><a:t>${xesc(line)}</a:t></a:r></a:p>`)
    .join('')}</c:rich></c:tx><c:overlay val="0"/></c:title>`;
}

/** A complete chart part for a chart made in Pinax. `rId` points at the embedded workbook. */
/** Value labels on every point (percentages on a pie), as PowerPoint's Data Labels button adds them. */
function dLblsXml(kind: ChartKind): string {
  const pieLike = kind === 'pie' || kind === 'doughnut';
  return `<c:dLbls><c:showLegendKey val="0"/><c:showVal val="${pieLike ? 0 : 1}"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="${pieLike ? 1 : 0}"/><c:showBubbleSize val="0"/></c:dLbls>`;
}

export function chartXml(data: ChartData, rId: string): string {
  const pieLike = data.kind === 'pie' || data.kind === 'doughnut';
  const sers = data.series
    .map((s, k) => {
      const p = serParts(data, k);
      const sp =
        data.kind === 'line' || data.kind === 'scatter'
          ? `<c:spPr><a:ln w="28575" cap="rnd">${fillXml(k, s.color)}<a:round/></a:ln></c:spPr>`
          : pieLike
            ? `<c:spPr><a:ln w="19050"><a:solidFill><a:schemeClr val="lt1"/></a:solidFill></a:ln></c:spPr>`
            : `<c:spPr>${fillXml(k, s.color)}</c:spPr>`;
      const dpts = pieLike
        ? data.categories
            .map((_, i) => `<c:dPt><c:idx val="${i}"/><c:bubble3D val="0"/><c:spPr>${fillXml(i, s.pointColors?.[i] ?? null)}<a:ln w="19050"><a:solidFill><a:schemeClr val="lt1"/></a:solidFill></a:ln></c:spPr></c:dPt>`)
            .join('')
        : '';
      const extra =
        data.kind === 'column' || data.kind === 'bar'
          ? '<c:invertIfNegative val="0"/>'
          : data.kind === 'line'
            ? ''
            : '';
      const marker = data.kind === 'line' || data.kind === 'scatter' ? '<c:marker><c:symbol val="none"/></c:marker>' : '';
      const tail = data.kind === 'line' || data.kind === 'scatter' ? '<c:smooth val="0"/>' : '';
      return `<c:ser><c:idx val="${k}"/><c:order val="${k}"/>${p.tx}${sp}${extra}${marker}${dpts}${p.cat}${p.val}${tail}</c:ser>`;
    })
    .join('');
  const dLbls = data.labels ? dLblsXml(data.kind) : '';
  const axes = '<c:axId val="111111111"/><c:axId val="222222222"/>';
  let plot: string;
  if (data.kind === 'column' || data.kind === 'bar') {
    const grouping = data.grouping === 'clustered' ? 'clustered' : data.grouping;
    plot = `<c:barChart><c:barDir val="${data.kind === 'bar' ? 'bar' : 'col'}"/><c:grouping val="${grouping}"/><c:varyColors val="0"/>${sers}${dLbls}<c:gapWidth val="${data.grouping === 'clustered' ? 219 : 150}"/>${data.grouping !== 'clustered' ? '<c:overlap val="100"/>' : '<c:overlap val="-27"/>'}${axes}</c:barChart>`;
  } else if (data.kind === 'line') {
    plot = `<c:lineChart><c:grouping val="${data.grouping === 'clustered' ? 'standard' : data.grouping}"/><c:varyColors val="0"/>${sers}${dLbls}<c:marker val="1"/>${axes}</c:lineChart>`;
  } else if (data.kind === 'area') {
    plot = `<c:areaChart><c:grouping val="${data.grouping === 'clustered' ? 'standard' : data.grouping}"/><c:varyColors val="0"/>${sers}${dLbls}${axes}</c:areaChart>`;
  } else if (data.kind === 'scatter') {
    plot = `<c:scatterChart><c:scatterStyle val="lineMarker"/><c:varyColors val="0"/>${sers.replace(/<c:marker><c:symbol val="none"\/><\/c:marker>/g, '<c:marker><c:symbol val="circle"/><c:size val="5"/></c:marker>').replace(/<a:ln w="28575" cap="rnd">(.*?)<a:round\/><\/a:ln>/g, '<a:ln w="25400" cap="rnd"><a:noFill/><a:round/></a:ln>')}${dLbls}${axes}</c:scatterChart>`;
  } else if (data.kind === 'pie') {
    plot = `<c:pieChart><c:varyColors val="1"/>${sers}${dLbls}<c:firstSliceAng val="0"/></c:pieChart>`;
  } else {
    plot = `<c:doughnutChart><c:varyColors val="1"/>${sers}${dLbls}<c:firstSliceAng val="0"/><c:holeSize val="75"/></c:doughnutChart>`;
  }
  const gridAxis = (id: string, cross: string, pos: string, kindTag: 'catAx' | 'valAx', deleteIt = false, grid = false) =>
    `<c:${kindTag}><c:axId val="${id}"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="${deleteIt ? 1 : 0}"/><c:axPos val="${pos}"/>${grid ? '<c:majorGridlines><c:spPr><a:ln w="9525"><a:solidFill><a:schemeClr val="tx1"><a:lumMod val="15000"/><a:lumOff val="85000"/></a:schemeClr></a:solidFill></a:ln></c:spPr></c:majorGridlines>' : ''}${kindTag === 'valAx' ? `<c:numFmt formatCode="${data.grouping === 'percentStacked' ? '0%' : 'General'}" sourceLinked="1"/>` : ''}<c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="${cross}"/><c:crosses val="autoZero"/>${kindTag === 'catAx' ? '<c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/>' : '<c:crossBetween val="between"/>'}</c:${kindTag}>`;
  let axXml = '';
  if (!pieLike) {
    const horizontal = data.kind === 'bar';
    if (data.kind === 'scatter') {
      axXml = gridAxis('111111111', '222222222', 'b', 'valAx') + gridAxis('222222222', '111111111', 'l', 'valAx', false, true);
    } else {
      axXml = gridAxis('111111111', '222222222', horizontal ? 'l' : 'b', 'catAx') + gridAxis('222222222', '111111111', horizontal ? 'b' : 'l', 'valAx', false, true);
    }
  }
  const legend = data.legend ? `<c:legend><c:legendPos val="${data.legend}"/><c:overlay val="0"/></c:legend>` : '';
  return (
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n` +
    `<c:chartSpace xmlns:c="${NS_C}" xmlns:a="${NS_A}" xmlns:r="${NS_R}"><c:date1904 val="0"/><c:roundedCorners val="0"/>` +
    `<c:chart>${data.title ? titleXml(data.title) : ''}<c:autoTitleDeleted val="${data.title ? 0 : 1}"/><c:plotArea><c:layout/>${plot}${axXml}</c:plotArea>${legend}<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart>` +
    `<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="1197"/></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr>` +
    `<c:externalData r:id="${rId}"><c:autoUpdate val="0"/></c:externalData></c:chartSpace>`
  );
}

function fragment(doc: Document, xml: string): Element {
  const wrapped = `<w xmlns:c="${NS_C}" xmlns:a="${NS_A}" xmlns:r="${NS_R}">${xml}</w>`;
  const el = new DOMParser().parseFromString(wrapped, 'application/xml').documentElement.firstElementChild!;
  return doc.importNode(el, true) as Element;
}

// Child order of a series, enough to put tx / cat / val back in their places.
const SER_ORDER = ['idx', 'order', 'tx', 'spPr', 'invertIfNegative', 'pictureOptions', 'marker', 'dPt', 'dLbls', 'trendline', 'errBars', 'cat', 'val', 'xVal', 'yVal', 'smooth', 'shape', 'bubbleSize', 'bubble3D', 'explosion', 'extLst'];

function put(ser: Element, local: string, node: Element) {
  const old = kidC(ser, local);
  if (old) {
    ser.replaceChild(node, old);
    return;
  }
  const rank = SER_ORDER.indexOf(local);
  const after = Array.from(ser.children).find((k) => SER_ORDER.indexOf(k.localName) > rank);
  ser.insertBefore(node, after ?? null);
}

/**
 * The chart part of a chart from the file with new data: same formatting, new series, categories,
 * values and title. Series past the old count copy the last one's look with the next theme colour.
 */
export function patchChartXml(original: Document, data: ChartData, rId: string): Document {
  const doc = original.cloneNode(true) as Document;
  const root = doc.documentElement;
  const chart = kidC(root, 'chart')!;
  const plot = plotsOf(doc)[0];
  const sers = kidsC(plot, 'ser');
  const maxIdx = Math.max(-1, ...sers.map((s) => Number(val(kidC(s, 'idx'))) || 0), ...sers.map((s) => Number(val(kidC(s, 'order'))) || 0));
  let nextIdx = maxIdx + 1;
  data.series.forEach((_, k) => {
    let ser = sers[k];
    if (!ser) {
      const tpl = sers[sers.length - 1];
      ser = tpl ? (tpl.cloneNode(true) as Element) : fragment(doc, `<c:ser><c:idx val="0"/><c:order val="0"/></c:ser>`);
      kidC(ser, 'idx')?.setAttribute('val', String(nextIdx));
      kidC(ser, 'order')?.setAttribute('val', String(nextIdx));
      nextIdx++;
      const sp = kidC(ser, 'spPr');
      if (sp) {
        // A copied series takes the next theme colour, as PowerPoint's Edit Data does.
        const fill = fragment(doc, fillXml(k, null));
        const solid = Array.from(sp.children).find((c) => c.namespaceURI === NS_A && c.localName === 'solidFill');
        const line = Array.from(sp.children).find((c) => c.namespaceURI === NS_A && c.localName === 'ln');
        if (solid) sp.replaceChild(fill, solid);
        const lnFill = line && Array.from(line.children).find((c) => c.namespaceURI === NS_A && c.localName === 'solidFill');
        if (lnFill && (data.kind === 'line' || data.kind === 'scatter')) line!.replaceChild(fragment(doc, fillXml(k, null)), lnFill);
      }
      for (const d of kidsC(ser, 'dPt')) if (data.kind !== 'pie' && data.kind !== 'doughnut') ser.removeChild(d);
      const after = sers[sers.length - 1] ?? kidC(plot, 'varyColors') ?? kidC(plot, 'grouping');
      plot.insertBefore(ser, after ? after.nextSibling : plot.firstChild);
      sers.push(ser);
    }
    const p = serParts(data, k);
    put(ser, 'tx', fragment(doc, p.tx));
    put(ser, data.kind === 'scatter' ? 'xVal' : 'cat', fragment(doc, p.cat));
    put(ser, data.kind === 'scatter' ? 'yVal' : 'val', fragment(doc, p.val));
    // Points past the new end lose their own formatting entries.
    const n = data.kind === 'scatter' ? chartRefs(data).rows : data.categories.length;
    for (const d of kidsC(ser, 'dPt')) if (Number(val(kidC(d, 'idx'))) >= n) ser.removeChild(d);
  });
  for (const extra of sers.slice(data.series.length)) plot.removeChild(extra);

  // Title: replaced only when it changed, so its formatting stays otherwise.
  const current = readChart(original, () => null)?.title ?? null;
  if ((data.title ?? null) !== current) {
    const old = kidC(chart, 'title');
    const atd = kidC(chart, 'autoTitleDeleted');
    if (old) chart.removeChild(old);
    if (data.title) chart.insertBefore(fragment(doc, titleXml(data.title)), chart.firstChild);
    if (atd) atd.setAttribute('val', data.title ? '0' : '1');
    else chart.insertBefore(fragment(doc, `<c:autoTitleDeleted val="${data.title ? 0 : 1}"/>`), kidC(chart, 'plotArea'));
  }

  // Legend: kept as it is unless it was turned on or off.
  const before = readChart(original, () => null);
  const legend = kidC(chart, 'legend');
  if (!data.legend && legend) chart.removeChild(legend);
  else if (data.legend && !legend) {
    const plotArea = kidC(chart, 'plotArea');
    chart.insertBefore(fragment(doc, `<c:legend><c:legendPos val="${data.legend}"/><c:overlay val="0"/></c:legend>`), plotArea ? plotArea.nextSibling : null);
  }

  // Data labels: when switched, every label setting in the plot gives way to one plot-wide choice.
  if (before && before.labels !== data.labels) {
    for (const ser of kidsC(plot, 'ser')) for (const d of kidsC(ser, 'dLbls')) ser.removeChild(d);
    for (const d of kidsC(plot, 'dLbls')) plot.removeChild(d);
    if (data.labels) {
      const last = kidsC(plot, 'ser').pop();
      plot.insertBefore(fragment(doc, dLblsXml(data.kind)), last ? last.nextSibling : null);
    }
  }

  // The embedded workbook is the new one.
  const ext = kidC(root, 'externalData');
  if (ext) ext.setAttributeNS(NS_R, 'r:id', rId);
  else {
    const node = fragment(doc, `<c:externalData r:id="${rId}"><c:autoUpdate val="0"/></c:externalData>`);
    const userShapes = kidC(root, 'userShapes') ?? kidC(root, 'extLst');
    root.insertBefore(node, userShapes);
  }
  return doc;
}

/** Problems that keep the data from being saved: no series, a series without values... */
export function chartProblem(data: ChartData): string | null {
  if (!data.series.length) return 'A chart needs at least one series.';
  if (data.kind !== 'scatter' && !data.categories.length) return 'A chart needs at least one category.';
  if (data.series.length > 255) return 'A chart can have at most 255 series.';
  if (data.categories.length > 4000) return 'A chart can have at most 4,000 categories here.';
  return null;
}
