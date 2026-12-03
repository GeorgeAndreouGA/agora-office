import { describe, expect, it } from 'vitest';
import {
  cfFromResources,
  CF_RESOURCE,
  conditionalFormatsXml,
  dxfCount,
  dxfXml,
  readConditionalFormats,
  readDxfs,
  withConditionalFormatsXml,
  withDxfs,
  X14_CF_URI,
  type CfEntry,
} from '../condformat';

const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const THEME = ['FFFFFF', '000000', 'E7E6E6', '44546A', '4472C4', 'ED7D31', 'A5A5A5', 'FFC000', '5B9BD5', '70AD47', '0563C1', '954F72'];
const parse = (xml: string) => new DOMParser().parseFromString(xml, 'application/xml');
const styles = (dxfs: string) => parse(`<styleSheet xmlns="${NS}"><dxfs count="9">${dxfs}</dxfs></styleSheet>`);
const sheet = (body: string) => parse(`<worksheet xmlns="${NS}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><sheetData/>${body}</worksheet>`);
const R = (a: string) => ({ A2: { startRow: 1, startColumn: 0, endRow: 5, endColumn: 0 } } as Record<string, unknown>)[a];

const DXFS = readDxfs(
  styles(
    '<dxf><font><b/><i val="0"/><color rgb="FF006100"/></font><fill><patternFill><bgColor rgb="FFC6EFCE"/></patternFill></fill></dxf>' +
      '<dxf><font><u val="none"/><strike/><color theme="4"/></font></dxf>' +
      '<dxf><fill><patternFill patternType="solid"><fgColor indexed="10"/></patternFill></fill></dxf>',
  ),
  THEME,
);
const one = (cf: string) => readConditionalFormats(sheet(`<conditionalFormatting sqref="A2:A6">${cf}</conditionalFormatting>`), 's1', DXFS, THEME);

describe('readDxfs', () => {
  it('reads fonts, fills, theme and indexed colours, and honours val="0" / u="none"', () => {
    expect(DXFS.map((d) => d.style)).toEqual([
      { bl: 1, cl: { rgb: '#006100' }, bg: { rgb: '#C6EFCE' } },
      { st: { s: 1 }, cl: { rgb: '#4472C4' } },
      { bg: { rgb: '#FF0000' } },
    ]);
  });
  it('returns nothing without styles or dxfs', () => {
    expect(readDxfs(null, THEME)).toEqual([]);
    expect(readDxfs(parse(`<styleSheet xmlns="${NS}"/>`), THEME)).toEqual([]);
  });
  it('writes a style back as a dxf', () => {
    expect(dxfXml({ bl: 1, it: 1, ul: { s: 1 }, st: { s: 1 }, cl: { rgb: '#006100' }, bg: { rgb: 'rgb(255,0,0)' } })).toBe(
      '<dxf><font><b/><i/><strike/><u/><color rgb="FF006100"/></font><fill><patternFill patternType="solid"><bgColor rgb="FFFF0000"/></patternFill></fill></dxf>',
    );
    expect(dxfXml(undefined)).toBe('<dxf></dxf>');
  });
});

describe('readConditionalFormats: highlight rules', () => {
  it('reads number comparisons, with their style', () => {
    const { rules } = one('<cfRule type="cellIs" dxfId="0" priority="1" operator="greaterThan"><formula>50</formula></cfRule>');
    expect(rules).toEqual([
      { cfId: 's1-cf1', ranges: [R('A2')], stopIfTrue: false, rule: { type: 'highlightCell', subType: 'number', operator: 'greaterThan', value: 50, style: DXFS[0].style } },
    ]);
  });
  it('reads between as a pair, and stopIfTrue', () => {
    const r = one('<cfRule type="cellIs" dxfId="1" priority="1" stopIfTrue="1" operator="between"><formula>-1.5</formula><formula>2e3</formula></cfRule>').rules[0];
    expect(r.rule).toMatchObject({ subType: 'number', operator: 'between', value: [-1.5, 2000] });
    expect(r.stopIfTrue).toBe(true);
  });
  it('reads a quoted-text equality as a text rule', () => {
    expect(one('<cfRule type="cellIs" dxfId="0" priority="1" operator="equal"><formula>"Say ""hi"""</formula></cfRule>').rules[0].rule).toMatchObject({ subType: 'text', operator: 'equal', value: 'Say "hi"' });
  });
  it('turns a comparison with a cell reference into an equivalent formula rule', () => {
    expect(one('<cfRule type="cellIs" dxfId="0" priority="1" operator="lessThan"><formula>$B$1</formula></cfRule>').rules[0].rule).toMatchObject({ subType: 'formula', value: '=A2<($B$1)' });
    expect(one('<cfRule type="cellIs" dxfId="0" priority="1" operator="notBetween"><formula>$B$1</formula><formula>10</formula></cfRule>').rules[0].rule).toMatchObject({
      subType: 'formula',
      value: '=NOT(AND(A2>=MIN($B$1,10),A2<=MAX($B$1,10)))',
    });
  });
  it('reads expressions, top/bottom, averages, duplicates, uniques and dates', () => {
    const { rules } = one(
      '<cfRule type="expression" dxfId="0" priority="1"><formula>MOD(A2,2)=1</formula></cfRule>' +
        '<cfRule type="top10" dxfId="0" priority="2" bottom="1" percent="1" rank="15"/>' +
        '<cfRule type="aboveAverage" dxfId="0" priority="3" aboveAverage="0" equalAverage="1"/>' +
        '<cfRule type="aboveAverage" dxfId="0" priority="4"/>' +
        '<cfRule type="duplicateValues" dxfId="0" priority="5"/>' +
        '<cfRule type="uniqueValues" dxfId="0" priority="6"/>' +
        '<cfRule type="timePeriod" dxfId="0" priority="7" timePeriod="lastWeek"><formula>x</formula></cfRule>',
    );
    expect(rules.map((r) => r.rule)).toMatchObject([
      { subType: 'formula', value: '=MOD(A2,2)=1' },
      { subType: 'rank', isBottom: true, isPercent: true, value: 15 },
      { subType: 'average', operator: 'lessThanOrEqual' },
      { subType: 'average', operator: 'greaterThan' },
      { subType: 'duplicateValues' },
      { subType: 'uniqueValues' },
      { subType: 'timePeriod', operator: 'lastWeek' },
    ]);
  });
  it('reads the text family, including blanks and errors', () => {
    const { rules } = one(
      ['containsText', 'notContainsText', 'beginsWith', 'endsWith'].map((t, i) => `<cfRule type="${t}" dxfId="0" priority="${i + 1}" text="ab&amp;c"><formula>x</formula></cfRule>`).join('') +
        ['containsBlanks', 'notContainsBlanks', 'containsErrors', 'notContainsErrors'].map((t, i) => `<cfRule type="${t}" dxfId="0" priority="${i + 5}"><formula>x</formula></cfRule>`).join(''),
    );
    expect(rules.map((r) => [r.rule.operator, r.rule.value])).toEqual([
      ['containsText', 'ab&c'], ['notContainsText', 'ab&c'], ['beginsWith', 'ab&c'], ['endsWith', 'ab&c'],
      ['containsBlanks', undefined], ['notContainsBlanks', undefined], ['containsErrors', undefined], ['notContainsErrors', undefined],
    ]);
  });
  it('gives a rule with a missing style an empty style rather than failing', () => {
    expect(one('<cfRule type="duplicateValues" dxfId="99" priority="1"/>').rules[0].rule.style).toEqual({});
  });
});

describe('readConditionalFormats: scales, bars and icons', () => {
  it('reads two- and three-colour scales', () => {
    const r = one('<cfRule type="colorScale" priority="1"><colorScale><cfvo type="min"/><cfvo type="percentile" val="50"/><cfvo type="max"/><color rgb="FFF8696B"/><color theme="9"/><color rgb="FF63BE7B"/></colorScale></cfRule>').rules[0].rule;
    expect(r).toEqual({
      type: 'colorScale',
      config: [
        { index: 0, color: '#F8696B', value: { type: 'min' } },
        { index: 1, color: '#70AD47', value: { type: 'percentile', value: 50 } },
        { index: 2, color: '#63BE7B', value: { type: 'max' } },
      ],
    });
  });
  it('keeps a scale whose colours and stops do not match (not readable) verbatim', () => {
    const cf = one('<cfRule type="colorScale" priority="1"><colorScale><cfvo type="min"/><cfvo type="max"/><color rgb="FFF8696B"/></colorScale></cfRule>');
    expect(cf.rules).toEqual([]);
    expect(cf.kept[0].rule).toContain('<colorScale>');
  });
  it('reads data bars, with formula and reference thresholds', () => {
    const r = one('<cfRule type="dataBar" priority="1"><dataBar showValue="0"><cfvo type="formula" val="$B$1"/><cfvo type="num" val="Q1"/><color rgb="FF638EC6"/></dataBar></cfRule>').rules[0].rule;
    expect(r).toMatchObject({ type: 'dataBar', isShowValue: false, config: { min: { type: 'formula', value: '=$B$1' }, max: { type: 'formula', value: '=Q1' }, positiveColor: '#638EC6' } });
  });
  it('reads icon sets top icon first, honouring reverse and gte', () => {
    const r = one('<cfRule type="iconSet" priority="1"><iconSet iconSet="3Arrows" reverse="1"><cfvo type="percent" val="0"/><cfvo type="percent" val="33" gte="0"/><cfvo type="num" val="67"/></iconSet></cfRule>').rules[0].rule;
    expect(r.config).toEqual([
      { operator: 'greaterThanOrEqual', value: { type: 'num', value: 67 }, iconType: '3Arrows', iconId: '2' },
      { operator: 'greaterThan', value: { type: 'percent', value: 33 }, iconType: '3Arrows', iconId: '1' },
      { operator: 'lessThanOrEqual', value: { type: 'percent', value: Number.MAX_SAFE_INTEGER }, iconType: '3Arrows', iconId: '0' },
    ]);
  });
  it('rejects an icon set whose threshold count does not match its icons', () => {
    expect(one('<cfRule type="iconSet" priority="1"><iconSet iconSet="4Arrows"><cfvo type="percent" val="0"/><cfvo type="percent" val="50"/></iconSet></cfRule>').rules).toEqual([]);
  });
  it('reads Excel 2010 icon sets from the x14 extension', () => {
    const doc = sheet(
      `<extLst><ext uri="${X14_CF_URI}"><x14:conditionalFormattings><x14:conditionalFormatting><x14:cfRule type="iconSet" priority="2" id="{1}"><x14:iconSet iconSet="3Stars"><x14:cfvo type="percent"><xm:f>0</xm:f></x14:cfvo><x14:cfvo type="percent"><xm:f>33</xm:f></x14:cfvo><x14:cfvo type="percent"><xm:f>67</xm:f></x14:cfvo></x14:iconSet></x14:cfRule><xm:sqref>B1:B9</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>`,
    );
    const { rules } = readConditionalFormats(doc, 's', DXFS, THEME);
    expect(rules).toHaveLength(1);
    expect(rules[0].rule).toMatchObject({ type: 'iconSet' });
    expect((rules[0].rule.config as { iconType: string }[])[0].iconType).toBe('3Stars');
  });
});

describe('readConditionalFormats: ordering and kept rules', () => {
  it('orders by priority across blocks, and keeps unreadable rules in that order', () => {
    const cf = readConditionalFormats(
      sheet(
        '<conditionalFormatting sqref="A1"><cfRule type="duplicateValues" dxfId="0" priority="3"/></conditionalFormatting>' +
          '<conditionalFormatting sqref="B1 C1:C3"><cfRule type="aboveAverage" dxfId="1" priority="1" stdDev="2"/><cfRule type="uniqueValues" dxfId="0" priority="2"/></conditionalFormatting>' +
          '<conditionalFormatting sqref="nonsense"><cfRule type="uniqueValues" priority="0"/></conditionalFormatting>',
      ),
      's',
      DXFS,
      THEME,
    );
    expect(cf.rules.map((r) => r.rule.subType)).toEqual(['uniqueValues', 'duplicateValues']);
    expect(cf.rules[0].ranges).toHaveLength(2);
    expect(cf.kept).toEqual([{ sqref: 'B1 C1:C3', rule: '<cfRule type="aboveAverage" stdDev="2"/>', dxf: DXFS[1].xml }]);
  });
});

describe('conditionalFormatsXml', () => {
  const entry = (rule: CfEntry['rule'], extra: Partial<CfEntry> = {}): CfEntry => ({ cfId: 'x', ranges: [{ startRow: 1, startColumn: 0, endRow: 5, endColumn: 0 }], stopIfTrue: false, rule, ...extra });
  const write = (rules: CfEntry[], kept: Parameters<typeof conditionalFormatsXml>[1] = []) => {
    const dxfs: string[] = [];
    const out = conditionalFormatsXml(rules, kept, (x) => dxfs.push(x) - 1 + 3, () => '{G}');
    return { ...out, dxfs };
  };

  it('numbers dxfs after the existing ones and priorities in order', () => {
    const { blocks, dxfs } = write([
      entry({ type: 'highlightCell', subType: 'number', operator: 'greaterThan', value: 5, style: { bl: 1 } }, { stopIfTrue: true }),
      entry({ type: 'highlightCell', subType: 'number', operator: 'between', value: [1, 2], style: {} }),
    ]);
    expect(blocks).toEqual([
      '<conditionalFormatting sqref="A2:A6"><cfRule type="cellIs" dxfId="3" priority="1" stopIfTrue="1" operator="greaterThan"><formula>5</formula></cfRule></conditionalFormatting>',
      '<conditionalFormatting sqref="A2:A6"><cfRule type="cellIs" dxfId="4" priority="2" operator="between"><formula>1</formula><formula>2</formula></cfRule></conditionalFormatting>',
    ]);
    expect(dxfs).toEqual(['<dxf><font><b/></font></dxf>', '<dxf></dxf>']);
  });

  it('skips broken number rules without using up a style', () => {
    const { blocks, dxfs } = write([
      entry({ type: 'highlightCell', subType: 'number', operator: 'between', value: [1] }),
      entry({ type: 'highlightCell', subType: 'number', operator: 'equal', value: 'abc' }),
      entry({ type: 'highlightCell', subType: 'formula', value: '=' }),
      entry({ type: 'mystery' }),
    ]);
    expect(blocks).toEqual([]);
    expect(dxfs).toEqual([]);
  });

  it('writes the formulas Excel needs for text and date rules, relative to the first cell', () => {
    const { blocks } = write([
      entry({ type: 'highlightCell', subType: 'text', operator: 'beginsWith', value: 'a"b', style: {} }),
      entry({ type: 'highlightCell', subType: 'text', operator: 'notContainsText', value: 'z', style: {} }),
      entry({ type: 'highlightCell', subType: 'text', operator: 'containsBlanks', style: {} }),
      entry({ type: 'highlightCell', subType: 'text', operator: 'equal', value: 'yes', style: {} }),
      entry({ type: 'highlightCell', subType: 'timePeriod', operator: 'today', style: {} }),
    ]);
    expect(blocks[0]).toContain('type="beginsWith" dxfId="3" priority="1" operator="beginsWith" text="a&quot;b"><formula>LEFT(A2,LEN(&quot;a&quot;&quot;b&quot;))=&quot;a&quot;&quot;b&quot;</formula>');
    expect(blocks[1]).toContain('type="notContainsText"');
    expect(blocks[1]).toContain('operator="notContains"');
    expect(blocks[2]).toContain('<formula>LEN(TRIM(A2))=0</formula>');
    expect(blocks[3]).toContain('type="cellIs"');
    expect(blocks[3]).toContain('<formula>&quot;yes&quot;</formula>');
    expect(blocks[4]).toContain('timePeriod="today"><formula>FLOOR(A2,1)=TODAY()</formula>');
  });

  it('writes averages, ranks (clamped), duplicates and expressions', () => {
    const { blocks } = write([
      entry({ type: 'highlightCell', subType: 'average', operator: 'lessThanOrEqual', style: {} }),
      entry({ type: 'highlightCell', subType: 'rank', value: 5000, isBottom: true, isPercent: true, style: {} }),
      entry({ type: 'highlightCell', subType: 'uniqueValues', style: {} }),
      entry({ type: 'highlightCell', subType: 'formula', value: '=A2>$B$1', style: {} }),
    ]);
    expect(blocks[0]).toContain('type="aboveAverage" dxfId="3" priority="1" aboveAverage="0" equalAverage="1"/>');
    expect(blocks[1]).toContain('percent="1" bottom="1" rank="1000"');
    expect(blocks[2]).toContain('type="uniqueValues"');
    expect(blocks[3]).toContain('<formula>A2&gt;$B$1</formula>');
  });

  it('writes colour scales sorted by index, data bars and icon sets', () => {
    const { blocks } = write([
      entry({ type: 'colorScale', config: [{ index: 1, color: '#00FF00', value: { type: 'max' } }, { index: 0, color: '#FF0000', value: { type: 'num', value: 3 } }] }),
      entry({ type: 'dataBar', isShowValue: false, config: { min: { type: 'formula', value: '=$B$1' }, max: { type: 'max' }, positiveColor: '#638EC6' } }),
      entry({
        type: 'iconSet',
        isShowValue: true,
        config: [
          { operator: 'greaterThanOrEqual', value: { type: 'percent', value: 67 }, iconType: '3Flags', iconId: '0' },
          { operator: 'greaterThan', value: { type: 'percent', value: 33 }, iconType: '3Flags', iconId: '1' },
          { operator: 'lessThanOrEqual', value: { type: 'percent', value: 0 }, iconType: '3Flags', iconId: '2' },
        ],
      }),
    ]);
    expect(blocks[0]).toContain('<colorScale><cfvo type="num" val="3"/><cfvo type="max"/><color rgb="FFFF0000"/><color rgb="FF00FF00"/></colorScale>');
    expect(blocks[1]).toContain('<dataBar showValue="0"><cfvo type="formula" val="$B$1"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar>');
    expect(blocks[2]).toContain('<iconSet iconSet="3Flags"><cfvo type="percent" val="0"/><cfvo gte="0" type="percent" val="33"/><cfvo type="percent" val="67"/></iconSet>');
  });

  it('detects a reversed icon order and puts Excel 2010 icon sets in x14', () => {
    const icons = (name: string, ids: string[]) =>
      entry({ type: 'iconSet', config: ids.map((iconId, i) => ({ operator: i < ids.length - 1 ? 'greaterThanOrEqual' : 'lessThanOrEqual', value: { type: 'num', value: 10 * (ids.length - i) }, iconType: name, iconId })) });
    const out = write([icons('3Arrows', ['2', '1', '0']), icons('3Stars', ['0', '1', '2'])]);
    expect(out.blocks[0]).toContain('reverse="1"');
    expect(out.blocks).toHaveLength(1);
    expect(out.x14[0]).toContain('<x14:cfRule type="iconSet" priority="2" id="{G}"><x14:iconSet iconSet="3Stars">');
    expect(out.x14[0]).toContain('<xm:sqref>A2:A6</xm:sqref>');
  });

  it('skips icon sets Excel cannot hold (mixed icons, wrong count)', () => {
    const mixed = entry({ type: 'iconSet', config: [{ operator: 'greaterThanOrEqual', value: { type: 'num', value: 1 }, iconType: '3Arrows', iconId: '0' }, { operator: 'greaterThanOrEqual', value: { type: 'num', value: 1 }, iconType: '3Flags', iconId: '1' }, { operator: 'lessThanOrEqual', value: { type: 'num', value: 1 }, iconType: '3Arrows', iconId: '2' }] });
    const short = entry({ type: 'iconSet', config: [{ operator: 'greaterThanOrEqual', value: { type: 'num', value: 1 }, iconType: '3Arrows', iconId: '0' }] });
    expect(write([mixed, short]).blocks).toEqual([]);
  });

  it('writes kept rules after the editable ones with a fresh style id', () => {
    const { blocks, dxfs } = write([], [{ sqref: 'B1 C1:C3', rule: '<cfRule type="aboveAverage" stdDev="2"/>', dxf: '<dxf><font><b/></font></dxf>' }, { sqref: 'D1', rule: '<cfRule type="colorScale"><colorScale/></cfRule>', dxf: null }]);
    expect(blocks).toEqual([
      '<conditionalFormatting sqref="B1 C1:C3"><cfRule dxfId="3" priority="1" type="aboveAverage" stdDev="2"/></conditionalFormatting>',
      '<conditionalFormatting sqref="D1"><cfRule priority="2" type="colorScale"><colorScale/></cfRule></conditionalFormatting>',
    ]);
    expect(dxfs).toHaveLength(1);
  });

  it('round-trips highlight rules through readConditionalFormats', () => {
    const rules = [
      entry({ type: 'highlightCell', subType: 'number', operator: 'notEqual', value: 7, style: { it: 1, cl: { rgb: '#123456' } } }),
      entry({ type: 'highlightCell', subType: 'text', operator: 'endsWith', value: 'ος', style: { bg: { rgb: '#ABCDEF' } } }),
      entry({ type: 'highlightCell', subType: 'rank', isBottom: false, isPercent: false, value: 3, style: {} }),
    ];
    const dxfs: string[] = [];
    const { blocks } = conditionalFormatsXml(rules, [], (x) => dxfs.push(x) - 1, () => '{G}');
    const back = readConditionalFormats(sheet(blocks.join('')), 's', readDxfs(styles(dxfs.join('')), THEME), THEME);
    expect(back.rules.map((r) => r.rule)).toEqual(rules.map((r) => r.rule));
  });
});

describe('withConditionalFormatsXml and dxfs', () => {
  it('replaces old blocks and the x14 extension, inserting before dataValidations', () => {
    const xml = `<worksheet><sheetData/><conditionalFormatting sqref="A1"><cfRule/></conditionalFormatting><dataValidations/><extLst><ext uri="${X14_CF_URI}" xmlns:x14="y"><x/></ext></extLst></worksheet>`;
    expect(withConditionalFormatsXml(xml, { blocks: ['<conditionalFormatting sqref="B1"/>'], x14: [] })).toBe(
      '<worksheet><sheetData/><conditionalFormatting sqref="B1"/><dataValidations/></worksheet>',
    );
  });
  it('keeps other extensions and adds the x14 one into the existing extLst', () => {
    const xml = '<worksheet><sheetData/><extLst><ext uri="{other}"><o/></ext></extLst></worksheet>';
    const out = withConditionalFormatsXml(xml, { blocks: [], x14: ['<x14:conditionalFormatting/>'] });
    expect(out).toContain(`<extLst><ext uri="${X14_CF_URI}"`);
    expect(out).toContain('<ext uri="{other}"><o/></ext></extLst>');
  });
  it('creates an extLst at the end when there is none', () => {
    expect(withConditionalFormatsXml('<worksheet><sheetData/></worksheet>', { blocks: [], x14: ['<q/>'] })).toMatch(/<extLst><ext [^>]*><x14:conditionalFormattings><q\/><\/x14:conditionalFormattings><\/ext><\/extLst><\/worksheet>$/);
  });
  it('appends dxfs to a full, an empty, or a missing <dxfs>', () => {
    expect(withDxfs('<styleSheet><dxfs count="1"><dxf/></dxfs></styleSheet>', ['<dxf><b/></dxf>'])).toBe('<styleSheet><dxfs count="2"><dxf/><dxf><b/></dxf></dxfs></styleSheet>');
    expect(withDxfs('<styleSheet><dxfs count="0"/><tableStyles/></styleSheet>', ['<dxf/>'])).toBe('<styleSheet><dxfs count="1"><dxf/></dxfs><tableStyles/></styleSheet>');
    expect(withDxfs('<styleSheet><cellStyles/><tableStyles/></styleSheet>', ['<dxf/>'])).toBe('<styleSheet><cellStyles/><dxfs count="1"><dxf/></dxfs><tableStyles/></styleSheet>');
    expect(withDxfs('<styleSheet/>', [])).toBe('<styleSheet/>');
    expect(dxfCount('<styleSheet><dxfs count="9"><dxf/><dxf></dxf></dxfs></styleSheet>')).toBe(2);
    expect(dxfCount('<styleSheet/>')).toBe(0);
  });
  it('reads the resource and survives junk', () => {
    expect(cfFromResources([{ name: CF_RESOURCE, data: JSON.stringify({ a: [{ cfId: 'x', ranges: [], rule: { type: 'dataBar' } }, { ranges: [] }], b: 3 }) }])).toEqual({
      a: [{ cfId: 'x', ranges: [], rule: { type: 'dataBar' } }],
    });
    expect(cfFromResources([{ name: CF_RESOURCE, data: '' }])).toEqual({});
  });
});
