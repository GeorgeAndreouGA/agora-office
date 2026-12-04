import { createElement } from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { strFromU8, unzipSync } from 'fflate';
import { describe, expect, it } from 'vitest';
import { ChartSvg, fmtNum, niceScale } from '../ChartView';
import { CHART_KINDS, chartProblem, chartWorkbook, chartXml, patchChartXml, readChart, sampleChart, type ChartData } from '../pptx/chart';

const C = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

const parse = (xml: string) => new DOMParser().parseFromString(xml, 'application/xml');
const ser = (xml: Document) => new XMLSerializer().serializeToString(xml);
// The colour of an a:solidFill/a:srgbClr under spPr, which is all these tests need.
const colorOf = (spPr: Element | null) => spPr?.getElementsByTagNameNS(A, 'srgbClr')[0]?.getAttribute('val') ?? null;
const read = (xml: string | Document) => readChart(typeof xml === 'string' ? parse(xml) : xml, colorOf);

const strCache = (vals: string[]) => `<c:strCache><c:ptCount val="${vals.length}"/>${vals.map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join('')}</c:strCache>`;
const numCache = (vals: (number | null)[]) =>
  `<c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="${vals.length}"/>${vals.map((v, i) => (v === null ? '' : `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`)).join('')}</c:numCache>`;
const series = (k: number, name: string, cats: string[], vals: (number | null)[], extra = '') =>
  `<c:ser><c:idx val="${k}"/><c:order val="${k}"/><c:tx><c:strRef><c:f>Sheet1!$${'BCD'[k]}$1</c:f>${strCache([name])}</c:strRef></c:tx>${extra}<c:cat><c:strRef><c:f>Sheet1!$A$2:$A$${cats.length + 1}</c:f>${strCache(cats)}</c:strRef></c:cat><c:val><c:numRef><c:f>Sheet1!$${'BCD'[k]}$2:$${'BCD'[k]}$${vals.length + 1}</c:f>${numCache(vals)}</c:numRef></c:val></c:ser>`;
const space = (plot: string, chartExtra = '', rootExtra = '') =>
  `<c:chartSpace xmlns:c="${C}" xmlns:a="${A}" xmlns:r="${R}"><c:chart>${chartExtra}<c:plotArea><c:layout/>${plot}</c:plotArea><c:plotVisOnly val="1"/></c:chart>${rootExtra}</c:chartSpace>`;

const COLUMN = space(
  `<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>${series(0, '2023', ['North', 'South'], [10, 20])}${series(
    1,
    '2024',
    ['North', 'South'],
    [15, 25],
    '<c:spPr><a:solidFill><a:srgbClr val="2E8B57"/></a:solidFill></c:spPr>',
  )}<c:gapWidth val="150"/><c:axId val="1"/><c:axId val="2"/></c:barChart>`,
  '<c:title><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:t>Sales</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title><c:autoTitleDeleted val="0"/>',
  '<c:externalData r:id="rId1"><c:autoUpdate val="0"/></c:externalData>',
);

describe('readChart', () => {
  it('reads a clustered column chart with its title, series colour and no legend', () => {
    expect(read(COLUMN)).toEqual({
      kind: 'column',
      grouping: 'clustered',
      title: 'Sales',
      categories: ['North', 'South'],
      series: [
        { name: '2023', values: [10, 20], color: null },
        { name: '2024', values: [15, 25], color: '2E8B57' },
      ],
      legend: null,
      labels: false,
      combo: undefined,
    });
  });
  it('reads a bar chart, stacked grouping and the legend position', () => {
    const d = read(space(`<c:barChart><c:barDir val="bar"/><c:grouping val="percentStacked"/>${series(0, 'A', ['x'], [1])}</c:barChart>`, '', '').replace('</c:plotArea>', '</c:plotArea><c:legend><c:legendPos val="t"/></c:legend>'));
    expect(d).toMatchObject({ kind: 'bar', grouping: 'percentStacked', legend: 't' });
  });
  it('keeps empty cells as gaps and pads short series to the categories', () => {
    const d = read(space(`<c:lineChart><c:grouping val="standard"/>${series(0, 'A', ['a', 'b', 'c', 'd'], [1, null, 3])}<c:marker val="1"/></c:lineChart>`))!;
    expect(d.series[0].values).toEqual([1, null, 3, null]);
    expect(d.series[0].markers).toBe(true);
  });
  it('reads a line without markers when the series turns them off', () => {
    const d = read(space(`<c:lineChart>${series(0, 'A', ['a'], [1], '<c:marker><c:symbol val="none"/></c:marker>')}<c:marker val="1"/></c:lineChart>`))!;
    expect(d.series[0].markers).toBeUndefined();
  });
  it('treats text in a number cache as an empty cell', () => {
    const d = read(space(`<c:barChart>${series(0, 'A', ['a', 'b'], [1, 2]).replace('<c:v>2</c:v>', '<c:v>#N/A</c:v>')}</c:barChart>`))!;
    expect(d.series[0].values).toEqual([1, null]);
  });
  it('names categories 1, 2, 3 when the file has none', () => {
    const d = read(space(`<c:barChart><c:ser><c:idx val="0"/><c:order val="0"/><c:val><c:numLit><c:ptCount val="3"/><c:pt idx="0"><c:v>4</c:v></c:pt><c:pt idx="2"><c:v>6</c:v></c:pt></c:numLit></c:val></c:ser></c:barChart>`))!;
    expect(d.categories).toEqual(['1', '2', '3']);
    expect(d.series[0]).toMatchObject({ name: 'Series 1', values: [4, null, 6] });
  });
  it('reads pie slice colours and uses the series name as the automatic title', () => {
    const dpt = '<c:dPt><c:idx val="1"/><c:spPr><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></c:spPr></c:dPt>';
    const d = read(space(`<c:pieChart><c:varyColors val="1"/>${series(0, 'Budget', ['a', 'b'], [1, 2], dpt)}</c:pieChart>`))!;
    expect(d.kind).toBe('pie');
    expect(d.title).toBe('Budget');
    expect(d.series[0].pointColors).toEqual({ 1: 'FF0000' });
  });
  it('does not invent a title when the automatic one was deleted', () => {
    const d = read(space(`<c:pieChart>${series(0, 'Budget', ['a'], [1])}</c:pieChart>`, '<c:autoTitleDeleted val="1"/>'))!;
    expect(d.title).toBeNull();
  });
  it('reads scatter x and y values', () => {
    const xy = `<c:ser><c:idx val="0"/><c:order val="0"/><c:xVal><c:numRef><c:f>Sheet1!$A$2:$A$3</c:f>${numCache([1, 5])}</c:numRef></c:xVal><c:yVal><c:numRef><c:f>Sheet1!$B$2:$B$3</c:f>${numCache([2, 8])}</c:numRef></c:yVal></c:ser>`;
    const d = read(space(`<c:scatterChart><c:scatterStyle val="lineMarker"/>${xy}</c:scatterChart>`))!;
    expect(d.kind).toBe('scatter');
    expect(d.series[0]).toMatchObject({ x: [1, 5], values: [2, 8] });
  });
  it('reads data labels set on a series', () => {
    const d = read(space(`<c:barChart>${series(0, 'A', ['a'], [1], '<c:dLbls><c:showVal val="1"/></c:dLbls>')}</c:barChart>`))!;
    expect(d.labels).toBe(true);
  });
  it('marks a chart that mixes kinds as a combination', () => {
    const d = read(space(`<c:barChart>${series(0, 'A', ['a'], [1])}</c:barChart><c:lineChart>${series(1, 'B', ['a'], [2])}</c:lineChart>`))!;
    expect(d.combo).toBe(true);
  });
  it('returns null for kinds it does not draw', () => {
    expect(read(space(`<c:radarChart>${series(0, 'A', ['a'], [1])}</c:radarChart>`))).toBeNull();
    expect(read(space(`<c:bubbleChart/>`))).toBeNull();
    expect(read(space(''))).toBeNull();
  });
  it('survives a malformed point index', () => {
    const d = read(space(`<c:barChart>${series(0, 'A', ['a'], [1]).replace('<c:pt idx="0"><c:v>1</c:v>', '<c:pt idx="-4"><c:v>1</c:v>')}</c:barChart>`))!;
    expect(d.series[0].values).toEqual([null]);
  });
});

describe('chartXml', () => {
  for (const { kind } of CHART_KINDS) {
    it(`writes a ${kind} chart that reads back as the same data`, () => {
      const data = sampleChart(kind);
      const doc = parse(chartXml(data, 'rId9'));
      expect(doc.getElementsByTagName('parsererror')).toHaveLength(0);
      const back = read(doc)!;
      expect(back.kind).toBe(kind);
      expect(back.series.map((s) => s.values)).toEqual(data.series.map((s) => s.values));
      expect(back.series.map((s) => s.name)).toEqual(data.series.map((s) => s.name));
      if (kind === 'scatter') expect(back.series[0].x).toEqual(data.series[0].x);
      else expect(back.categories).toEqual(data.categories);
      expect(back.title).toBe(data.title);
      expect(back.legend).toBe(data.legend);
      expect(doc.getElementsByTagNameNS(C, 'externalData')[0].getAttributeNS(R, 'id')).toBe('rId9');
    });
  }
  it('escapes names and categories', () => {
    const data: ChartData = { ...sampleChart('column'), title: 'A & B <c>', categories: ['"q"', 'x<y'], series: [{ name: 'S&P', values: [1, 2], color: null }] };
    const back = read(chartXml(data, 'rId1'))!;
    expect(back.title).toBe('A & B <c>');
    expect(back.categories).toEqual(['"q"', 'x<y']);
    expect(back.series[0].name).toBe('S&P');
  });
  it('writes stacked layouts and data labels', () => {
    const back = read(chartXml({ ...sampleChart('area'), grouping: 'stacked', labels: true }, 'rId1'))!;
    expect(back).toMatchObject({ kind: 'area', grouping: 'stacked', labels: true });
    const pie = parse(chartXml({ ...sampleChart('pie'), labels: true }, 'rId1'));
    expect(pie.getElementsByTagNameNS(C, 'showPercent')[0].getAttribute('val')).toBe('1');
  });
  it('writes empty cells as missing points and keeps a series colour', () => {
    const data: ChartData = { ...sampleChart('line'), series: [{ name: 'A', values: [1, null, 3, null], color: 'ABCDEF' }] };
    const back = read(chartXml(data, 'rId1'))!;
    expect(back.series[0].values).toEqual([1, null, 3, null]);
    expect(back.series[0].color).toBe('ABCDEF');
  });
});

describe('patchChartXml', () => {
  const orig = parse(COLUMN);
  const base = read(orig)!;

  it('replaces the values and keeps the formatting', () => {
    const next = structuredClone(base);
    next.series[0].values = [11, 21];
    const out = patchChartXml(orig, next, 'rId7');
    const back = read(out)!;
    expect(back.series[0].values).toEqual([11, 21]);
    expect(back.series[1].color).toBe('2E8B57');
    expect(out.getElementsByTagNameNS(C, 'gapWidth')[0].getAttribute('val')).toBe('150');
    expect(out.getElementsByTagNameNS(C, 'externalData')[0].getAttributeNS(R, 'id')).toBe('rId7');
    // The original is left alone.
    expect(read(orig)!.series[0].values).toEqual([10, 20]);
  });
  it('adds a category and updates every formula', () => {
    const next = structuredClone(base);
    next.categories.push('East');
    next.series.forEach((s, k) => s.values.push(30 + k));
    const out = patchChartXml(orig, next, 'rId1');
    expect(read(out)!.categories).toEqual(['North', 'South', 'East']);
    const fs = Array.from(out.getElementsByTagNameNS(C, 'f'), (f) => f.textContent);
    expect(fs).toContain('Sheet1!$A$2:$A$4');
    expect(fs).toContain('Sheet1!$C$2:$C$4');
  });
  it('adds a series by copying the last one, with a new index and the next theme colour', () => {
    const next = structuredClone(base);
    next.series.push({ name: '2025', values: [1, 2], color: null });
    const out = patchChartXml(orig, next, 'rId1');
    const sers = out.getElementsByTagNameNS(C, 'ser');
    expect(sers).toHaveLength(3);
    expect(sers[2].getElementsByTagNameNS(C, 'idx')[0].getAttribute('val')).toBe('2');
    expect(sers[2].getElementsByTagNameNS(A, 'schemeClr')[0]?.getAttribute('val')).toBe('accent3');
    expect(read(out)!.series[2]).toMatchObject({ name: '2025', values: [1, 2] });
    // Series stay before the plot's other settings.
    const kids = Array.from(out.getElementsByTagNameNS(C, 'barChart')[0].children, (c) => c.localName);
    expect(kids.lastIndexOf('ser')).toBeLessThan(kids.indexOf('gapWidth'));
  });
  it('removes series and categories', () => {
    const next: ChartData = { ...structuredClone(base), categories: ['North'], series: [{ name: '2024', values: [15], color: null }] };
    const out = patchChartXml(orig, next, 'rId1');
    const back = read(out)!;
    expect(back.series).toHaveLength(1);
    expect(back.categories).toEqual(['North']);
  });
  it('drops slice formatting past the new end', () => {
    const dpt = (i: number) => `<c:dPt><c:idx val="${i}"/><c:spPr><a:solidFill><a:srgbClr val="00000${i}"/></a:solidFill></c:spPr></c:dPt>`;
    const pie = parse(space(`<c:pieChart>${series(0, 'P', ['a', 'b', 'c'], [1, 2, 3], dpt(0) + dpt(2))}</c:pieChart>`));
    const next = { ...read(pie)!, categories: ['a', 'b'], series: [{ name: 'P', values: [1, 2], color: null }] };
    expect(read(patchChartXml(pie, next, 'rId1'))!.series[0].pointColors).toEqual({ 0: '000000' });
  });
  it('changes the title only when it changed, and can remove it', () => {
    const same = patchChartXml(orig, structuredClone(base), 'rId1');
    expect(ser(same)).toContain('<c:overlay val="0"/></c:title>');
    const none = patchChartXml(orig, { ...structuredClone(base), title: null }, 'rId1');
    expect(read(none)!.title).toBeNull();
    expect(none.getElementsByTagNameNS(C, 'autoTitleDeleted')[0].getAttribute('val')).toBe('1');
    const renamed = patchChartXml(orig, { ...structuredClone(base), title: 'Revenue' }, 'rId1');
    expect(read(renamed)!.title).toBe('Revenue');
  });
  it('turns the legend and data labels on and off', () => {
    const on = patchChartXml(orig, { ...structuredClone(base), legend: 'b', labels: true }, 'rId1');
    expect(read(on)).toMatchObject({ legend: 'b', labels: true });
    const chartKids = Array.from(on.getElementsByTagNameNS(C, 'chart')[0].children, (c) => c.localName);
    expect(chartKids.indexOf('legend')).toBe(chartKids.indexOf('plotArea') + 1);
    const off = patchChartXml(on, { ...read(on)!, legend: null, labels: false }, 'rId1');
    expect(read(off)).toMatchObject({ legend: null, labels: false });
    expect(off.getElementsByTagNameNS(C, 'dLbls')).toHaveLength(0);
  });
  it('adds externalData to a chart without a workbook link', () => {
    const bare = parse(space(`<c:barChart>${series(0, 'A', ['a'], [1])}</c:barChart>`));
    const out = patchChartXml(bare, read(bare)!, 'rId3');
    expect(out.getElementsByTagNameNS(C, 'externalData')[0].getAttributeNS(R, 'id')).toBe('rId3');
  });
});

describe('chartWorkbook', () => {
  const sheet = (bytes: Uint8Array) => strFromU8(unzipSync(bytes)['xl/worksheets/sheet1.xml']);
  it('is a workbook with the data laid out as PowerPoint lays it out', () => {
    const files = unzipSync(chartWorkbook(sampleChart('column')));
    for (const f of ['[Content_Types].xml', 'xl/workbook.xml', 'xl/_rels/workbook.xml.rels', 'xl/worksheets/sheet1.xml', '_rels/.rels']) expect(files[f]).toBeDefined();
    const x = strFromU8(files['xl/worksheets/sheet1.xml']);
    expect(x).toContain('Series 1');
    expect(x).toContain('Category 4');
    expect(x).toMatch(/<c r="B2"[^>]*><v>4.3<\/v>/);
    expect(x).toMatch(/<c r="D5"[^>]*><v>5<\/v>/);
  });
  it('leaves empty cells out and escapes text', () => {
    const x = sheet(chartWorkbook({ ...sampleChart('line'), categories: ['a&b'], series: [{ name: '<s>', values: [null], color: null }] }));
    expect(x).toContain('a&amp;b');
    expect(x).toContain('&lt;s&gt;');
    expect(x).not.toMatch(/r="B2"/);
  });
  it('puts scatter x values in column A', () => {
    const x = sheet(chartWorkbook(sampleChart('scatter')));
    expect(x).toMatch(/<c r="A2"[^>]*><v>0.7<\/v>/);
    expect(x).toMatch(/<c r="B4"[^>]*><v>0.8<\/v>/);
  });
  it('names columns past Z', () => {
    const many: ChartData = { ...sampleChart('column'), categories: ['a'], series: Array.from({ length: 30 }, (_, k) => ({ name: `S${k}`, values: [k], color: null })) };
    expect(sheet(chartWorkbook(many))).toMatch(/r="AE2"/);
  });
});

describe('chartProblem', () => {
  it('accepts the samples', () => {
    for (const { kind } of CHART_KINDS) expect(chartProblem(sampleChart(kind))).toBeNull();
  });
  it('refuses a chart without series or categories, or one too big', () => {
    expect(chartProblem({ ...sampleChart('column'), series: [] })).toMatch(/series/);
    expect(chartProblem({ ...sampleChart('column'), categories: [] })).toMatch(/category/);
    expect(chartProblem({ ...sampleChart('scatter'), categories: [] })).toBeNull();
    expect(chartProblem({ ...sampleChart('column'), series: Array.from({ length: 256 }, () => ({ name: 's', values: [], color: null })) })).toMatch(/255/);
    expect(chartProblem({ ...sampleChart('column'), categories: new Array(4001).fill('c') })).toMatch(/4,000/);
  });
});

describe('niceScale and fmtNum', () => {
  it('rounds the axis to friendly steps', () => {
    expect(niceScale(0, 35)).toEqual({ min: 0, max: 40, step: 10 });
    expect(niceScale(0, 4.5)).toEqual({ min: 0, max: 5, step: 1 });
    expect(niceScale(-12, 30)).toMatchObject({ min: -20, max: 30, step: 10 });
  });
  it('handles a flat or empty range', () => {
    expect(niceScale(0, 0)).toEqual({ min: 0, max: 1, step: 0.2 });
    expect(niceScale(7, 7)).toMatchObject({ min: 0 });
    expect(niceScale(-3, -3)).toMatchObject({ max: 0 });
    expect(niceScale(NaN, Infinity)).toEqual({ min: 0, max: 1, step: 0.2 });
  });
  it('formats labels', () => {
    expect(fmtNum(1200)).toBe('1,200');
    expect(fmtNum(0.1 + 0.2)).toBe('0.3');
    expect(fmtNum(0.256, true)).toBe('26%');
  });
});

describe('ChartSvg', () => {
  const pal = { accents: ['4472C4', 'ED7D31', 'A5A5A5', 'FFC000', '5B9BD5', '70AD47'], text: '#595959', font: 'sans-serif' };
  const parts = (data: ChartData) => {
    const html = renderToStaticMarkup(createElement(ChartSvg, { data, width: 600, height: 400, pal }));
    const m: Record<string, number> = {};
    for (const [, p] of html.matchAll(/data-part="(\w+)"/g)) m[p] = (m[p] ?? 0) + 1;
    expect(html).not.toMatch(/NaN|Infinity/);
    return m;
  };
  it('draws one bar per value, and none for empty cells', () => {
    expect(parts(sampleChart('column')).bar).toBe(12);
    expect(parts({ ...sampleChart('bar'), series: [{ name: 'a', values: [1, null, 3, null], color: null }] }).bar).toBe(2);
  });
  it('draws one slice per value of a pie, skipping zero and negative ones', () => {
    expect(parts(sampleChart('pie')).slice).toBe(4);
    expect(parts({ ...sampleChart('doughnut'), series: [{ name: 'a', values: [0, -1, 2, null], color: null }] }).slice).toBe(1);
  });
  it('draws nothing broken for an all-empty, all-zero or negative chart', () => {
    for (const values of [[null, null], [0, 0], [-5, -2]])
      for (const kind of ['column', 'line', 'area', 'pie', 'scatter'] as const) parts({ ...sampleChart(kind), categories: ['a', 'b'], series: [{ name: 's', values, x: [1, 2], color: null }] });
  });
  it('draws percent-stacked columns, labels and markers', () => {
    const p = parts({ ...sampleChart('column'), grouping: 'percentStacked', labels: true });
    expect(p.bar).toBe(12);
    expect(p.label).toBe(12);
    expect(parts({ ...sampleChart('line'), series: [{ name: 'a', values: [1, 2, null, 4], color: null, markers: true }] }).marker).toBe(3);
  });
  it('draws a point per scatter pair and skips pairs missing a value', () => {
    expect(parts({ ...sampleChart('scatter'), series: [{ name: 'a', x: [1, null, 3], values: [1, 2, null], color: null }] }).point).toBe(1);
  });
  it('draws the title and the legend', () => {
    const p = parts({ ...sampleChart('column'), title: 'T', legend: 'r' });
    expect(p.title).toBe(1);
    expect(p.legend).toBe(3);
  });
});
