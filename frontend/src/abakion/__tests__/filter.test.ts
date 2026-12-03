import { describe, expect, it } from 'vitest';
import { autoFilterXml, filtersFromResources, FILTER_RESOURCE, readAutoFilter, withAutoFilterXml, type AutoFilter } from '../filter';

const doc = (inner: string, prefix = '') => {
  const ns = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  const root = prefix ? `${prefix}:worksheet xmlns:${prefix}="${ns}"` : `worksheet xmlns="${ns}"`;
  const close = prefix ? `${prefix}:worksheet` : 'worksheet';
  return new DOMParser().parseFromString(`<${root}>${inner}</${close}>`, 'application/xml');
};

describe('readAutoFilter', () => {
  it('returns null without an autoFilter or with an unreadable ref', () => {
    expect(readAutoFilter(doc('<sheetData/>'))).toBeNull();
    expect(readAutoFilter(doc('<autoFilter/>'))).toBeNull();
    expect(readAutoFilter(doc('<autoFilter ref="#REF!"/>'))).toBeNull();
  });

  it('reads a bare range with no criteria', () => {
    expect(readAutoFilter(doc('<autoFilter ref="B2:D9"/>'))).toEqual({
      ref: { startRow: 1, startColumn: 1, endRow: 8, endColumn: 3 },
    });
  });

  it('turns Excel column offsets into sheet columns', () => {
    const af = readAutoFilter(doc('<autoFilter ref="C1:E9"><filterColumn colId="1"><filters><filter val="Athens"/></filters></filterColumn></autoFilter>'));
    expect(af?.filterColumns).toEqual([{ colId: 3, filters: { filters: ['Athens'] } }]);
  });

  it('reads value lists, blanks and blank-only filters', () => {
    const af = readAutoFilter(
      doc(
        '<autoFilter ref="A1:C9">' +
          '<filterColumn colId="0"><filters blank="1"><filter val="x"/><filter val=""/></filters></filterColumn>' +
          '<filterColumn colId="1"><filters blank="true"/></filterColumn>' +
          '</autoFilter>',
      ),
    );
    expect(af?.filterColumns).toEqual([
      { colId: 0, filters: { filters: ['x', ''], blank: true } },
      { colId: 1, filters: { blank: true } },
    ]);
  });

  it('reads custom filters: numbers as numbers, wildcards as text, and the "and" flag', () => {
    const af = readAutoFilter(
      doc(
        '<autoFilter ref="A1:C9">' +
          '<filterColumn colId="1"><customFilters and="1"><customFilter operator="greaterThan" val="5"/><customFilter operator="lessThanOrEqual" val="10.5"/></customFilters></filterColumn>' +
          '<filterColumn colId="2"><customFilters><customFilter val="*ens"/></customFilters></filterColumn>' +
          '</autoFilter>',
      ),
    );
    expect(af?.filterColumns).toEqual([
      { colId: 1, customFilters: { and: 1, customFilters: [{ val: 5, operator: 'greaterThan' }, { val: 10.5, operator: 'lessThanOrEqual' }] } },
      { colId: 2, customFilters: { customFilters: [{ val: '*ens' }] } },
    ]);
  });

  it('drops columns outside the range, duplicates, unknown operators, colour and empty criteria', () => {
    const af = readAutoFilter(
      doc(
        '<autoFilter ref="A1:B9">' +
          '<filterColumn colId="5"><filters><filter val="far"/></filters></filterColumn>' +
          '<filterColumn colId="-1"><filters><filter val="neg"/></filters></filterColumn>' +
          '<filterColumn colId="x"><filters><filter val="nan"/></filters></filterColumn>' +
          '<filterColumn colId="0"><filters><filter val="first"/></filters></filterColumn>' +
          '<filterColumn colId="0"><filters><filter val="dupe"/></filters></filterColumn>' +
          '<filterColumn colId="1"><customFilters><customFilter operator="contains" val="a"/></customFilters></filterColumn>' +
          '<filterColumn colId="1"><colorFilter dxfId="0"/></filterColumn>' +
          '</autoFilter>',
      ),
    );
    expect(af?.filterColumns).toEqual([{ colId: 0, filters: { filters: ['first'] } }]);
  });

  it('keeps at most two custom filters, as Excel does', () => {
    const af = readAutoFilter(
      doc('<autoFilter ref="A1:A9"><filterColumn colId="0"><customFilters><customFilter val="1"/><customFilter val="2"/><customFilter val="3"/></customFilters></filterColumn></autoFilter>'),
    );
    expect(af?.filterColumns?.[0].customFilters?.customFilters).toHaveLength(2);
  });

  it('reads a prefixed (x:) worksheet', () => {
    const af = readAutoFilter(doc('<x:autoFilter ref="A1:B3"><x:filterColumn colId="1"><x:filters><x:filter val="v"/></x:filters></x:filterColumn></x:autoFilter>', 'x'));
    expect(af?.filterColumns).toEqual([{ colId: 1, filters: { filters: ['v'] } }]);
  });
});

describe('autoFilterXml', () => {
  const ref = { startRow: 0, startColumn: 2, endRow: 9, endColumn: 4 };

  it('writes a bare range', () => {
    expect(autoFilterXml({ ref })).toBe('<autoFilter ref="C1:E10"/>');
  });

  it('writes offsets, escapes values, and skips columns outside the range', () => {
    const xml = autoFilterXml({
      ref,
      filterColumns: [
        { colId: 4, filters: { filters: ['A & "B" <C>'], blank: true } },
        { colId: 0, filters: { filters: ['outside'] } },
        { colId: 3, customFilters: { and: 1, customFilters: [{ val: 3, operator: 'greaterThan' }, { val: 9 }] } },
      ],
    });
    expect(xml).toBe(
      '<autoFilter ref="C1:E10">' +
        '<filterColumn colId="1"><customFilters and="1"><customFilter operator="greaterThan" val="3"/><customFilter val="9"/></customFilters></filterColumn>' +
        '<filterColumn colId="2"><filters blank="1"><filter val="A &amp; &quot;B&quot; &lt;C&gt;"/></filters></filterColumn>' +
        '</autoFilter>',
    );
  });

  it('leaves out an unknown operator rather than writing an invalid file', () => {
    expect(autoFilterXml({ ref, filterColumns: [{ colId: 2, customFilters: { customFilters: [{ val: 1, operator: 'bogus' }] } }] })).toContain(
      '<customFilter val="1"/>',
    );
  });

  it('writes nothing for an inverted range', () => {
    expect(autoFilterXml({ ref: { startRow: 5, startColumn: 0, endRow: 1, endColumn: 0 } })).toBe('');
  });

  it('round-trips through readAutoFilter', () => {
    const af: AutoFilter = {
      ref,
      filterColumns: [
        { colId: 2, filters: { filters: ['Athens', 'Σπάρτη'] } },
        { colId: 4, customFilters: { customFilters: [{ val: 100, operator: 'lessThan' }] } },
      ],
    };
    expect(readAutoFilter(doc(autoFilterXml(af)))).toEqual(af);
  });
});

describe('withAutoFilterXml', () => {
  const af: AutoFilter = { ref: { startRow: 0, startColumn: 0, endRow: 4, endColumn: 1 }, filterColumns: [{ colId: 1, filters: { filters: ['y'] } }] };

  it('replaces the bare element ExcelJS writes, in place', () => {
    const xml = '<worksheet><sheetData/><autoFilter ref="A1:B5"/><mergeCells/></worksheet>';
    expect(withAutoFilterXml(xml, af)).toBe(
      '<worksheet><sheetData/><autoFilter ref="A1:B5"><filterColumn colId="1"><filters><filter val="y"/></filters></filterColumn></autoFilter><mergeCells/></worksheet>',
    );
  });

  it('replaces an element that already has children, and keeps a prefix', () => {
    const xml = '<x:worksheet><x:autoFilter ref="A1:B5"><x:filterColumn colId="0"/></x:autoFilter></x:worksheet>';
    expect(withAutoFilterXml(xml, af)).toBe(
      '<x:worksheet><x:autoFilter ref="A1:B5"><x:filterColumn colId="1"><x:filters><x:filter val="y"/></x:filters></x:filterColumn></x:autoFilter></x:worksheet>',
    );
  });

  it('leaves a sheet without an autoFilter alone', () => {
    const xml = '<worksheet><sheetData/></worksheet>';
    expect(withAutoFilterXml(xml, af)).toBe(xml);
  });
});

describe('filtersFromResources', () => {
  it('reads the filter resource and ignores everything else', () => {
    const data = { s1: { ref: { startRow: 0, startColumn: 0, endRow: 3, endColumn: 1 } }, s2: { nope: true }, s3: null };
    expect(filtersFromResources([{ name: 'OTHER', data: '{}' }, { name: FILTER_RESOURCE, data: JSON.stringify(data) }])).toEqual({ s1: data.s1 });
  });
  it('survives missing, empty and broken JSON', () => {
    expect(filtersFromResources(undefined)).toEqual({});
    expect(filtersFromResources([{ name: FILTER_RESOURCE, data: '' }])).toEqual({});
    expect(filtersFromResources([{ name: FILTER_RESOURCE, data: '{not json' }])).toEqual({});
    expect(filtersFromResources([{ name: FILTER_RESOURCE, data: 'null' }])).toEqual({});
  });
});
