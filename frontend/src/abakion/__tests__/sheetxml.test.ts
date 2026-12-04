import { describe, expect, it } from 'vitest';
import { strToU8, zipSync, unzipSync, strFromU8 } from 'fflate';
import { columnIndex, columnLetters, formatRange, parseRange, patchSheets, readSheetDocs, sheetParts, escapeXml } from '../sheetxml';

export function workbookZip(sheets: Record<string, string>, opts: { absolute?: boolean } = {}): Uint8Array {
  const names = Object.keys(sheets);
  const files: Record<string, Uint8Array> = {
    '[Content_Types].xml': strToU8('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>'),
    'xl/workbook.xml': strToU8(
      '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>' +
        names.map((n, i) => `<sheet name="${escapeXml(n)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join('') +
        '</sheets></workbook>',
    ),
    'xl/_rels/workbook.xml.rels': strToU8(
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        names
          .map((_, i) => `<Relationship Id="rId${i + 1}" Type="x" Target="${opts.absolute ? '/xl/' : ''}worksheets/sheet${i + 1}.xml"/>`)
          .join('') +
        '</Relationships>',
    ),
  };
  names.forEach((n, i) => (files[`xl/worksheets/sheet${i + 1}.xml`] = strToU8(sheets[n])));
  return zipSync(files);
}

const SHEET = (inner = '') =>
  `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/>${inner}</worksheet>`;

describe('column letters', () => {
  it('round-trips across the one, two and three letter boundaries', () => {
    for (const [i, s] of [[0, 'A'], [25, 'Z'], [26, 'AA'], [51, 'AZ'], [52, 'BA'], [701, 'ZZ'], [702, 'AAA'], [16383, 'XFD']] as const) {
      expect(columnLetters(i)).toBe(s);
      expect(columnIndex(s)).toBe(i);
    }
  });
  it('is case-insensitive and rejects junk', () => {
    expect(columnIndex('ab')).toBe(27);
    for (const bad of ['', 'A1', 'ABCD', '$A', ' A']) expect(columnIndex(bad)).toBe(-1);
  });
});

describe('parseRange', () => {
  it('reads plain, absolute and single-cell refs', () => {
    expect(parseRange('B2:D10')).toEqual({ startRow: 1, startColumn: 1, endRow: 9, endColumn: 3 });
    expect(parseRange('$B$2:$D$10')).toEqual({ startRow: 1, startColumn: 1, endRow: 9, endColumn: 3 });
    expect(parseRange('C5')).toEqual({ startRow: 4, startColumn: 2, endRow: 4, endColumn: 2 });
  });
  it('normalises reversed corners', () => {
    expect(parseRange('D10:B2')).toEqual({ startRow: 1, startColumn: 1, endRow: 9, endColumn: 3 });
  });
  it('reads whole columns and whole rows', () => {
    expect(parseRange('A:C')).toEqual({ startRow: 0, startColumn: 0, endRow: 1_048_575, endColumn: 2 });
    expect(parseRange('2:4')).toEqual({ startRow: 1, startColumn: 0, endRow: 3, endColumn: 16_383 });
  });
  it('rejects malformed and out-of-grid refs', () => {
    for (const bad of [null, undefined, '', 'A0', 'A1:B2:C3', 'XFE1', 'A1048577', 'A1:C', '1:A', 'hello', 'A1;B2', '#REF!', 'bad', 'A', '5']) {
      expect(parseRange(bad as string)).toBeNull();
    }
  });
  it('formats back, collapsing a single cell', () => {
    expect(formatRange({ startRow: 1, startColumn: 1, endRow: 9, endColumn: 3 })).toBe('B2:D10');
    expect(formatRange({ startRow: 4, startColumn: 2, endRow: 4, endColumn: 2 })).toBe('C5');
  });
});

describe('sheet parts', () => {
  it('maps sheet names to parts, with relative and absolute targets', () => {
    for (const absolute of [false, true]) {
      const files = unzipSync(workbookZip({ One: SHEET(), 'Two & <three>': SHEET() }, { absolute }));
      const parts = sheetParts(files);
      expect(parts.get('One')).toBe('xl/worksheets/sheet1.xml');
      expect(parts.get('Two & <three>')).toBe('xl/worksheets/sheet2.xml');
    }
  });
  it('returns nothing for a zip without a workbook', () => {
    expect(sheetParts({}).size).toBe(0);
  });
});

describe('readSheetDocs', () => {
  it('parses each sheet and skips malformed ones', () => {
    const docs = readSheetDocs(workbookZip({ Good: SHEET('<autoFilter ref="A1:B2"/>'), Bad: '<worksheet><unclosed></worksheet>' }));
    expect([...docs.keys()]).toEqual(['Good']);
  });
  it('never throws on bytes that are not a zip', () => {
    expect(readSheetDocs(new Uint8Array([1, 2, 3])).size).toBe(0);
    expect(readSheetDocs(new Uint8Array()).size).toBe(0);
  });
});

describe('patchSheets', () => {
  it('rewrites only the named sheet and keeps [Content_Types].xml first', () => {
    const zip = workbookZip({ A: SHEET(), B: SHEET() });
    const out = patchSheets(zip, (name, xml) => (name === 'B' ? xml.replace('<sheetData/>', '<sheetData><row r="1"/></sheetData>') : xml));
    const files = unzipSync(out);
    expect(Object.keys(files)[0]).toBe('[Content_Types].xml');
    expect(strFromU8(files['xl/worksheets/sheet1.xml'])).toBe(SHEET());
    expect(strFromU8(files['xl/worksheets/sheet2.xml'])).toContain('<row r="1"/>');
  });
  it('returns the very same bytes when nothing changes, or when they are not a zip', () => {
    const zip = workbookZip({ A: SHEET() });
    expect(patchSheets(zip, (_n, x) => x)).toBe(zip);
    const junk = new Uint8Array([9, 9]);
    expect(patchSheets(junk, () => 'x')).toBe(junk);
  });
});
