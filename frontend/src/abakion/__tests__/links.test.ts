import { describe, expect, it } from 'vitest';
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
} from '../links';

const ids = new Map([['Sheet1', 'sheet-1'], ["It's mine", 'sheet-2'], ['Data 2024', 'sheet-3']]);
const names = new Map([...ids].map(([n, i]) => [i, n]));

describe('linkCell / cellLink', () => {
  it('links the whole text and reads the link back', () => {
    const cd = linkCell('Site', 'https://example.com', 'tip');
    expect(cd.v).toBe('Site');
    expect((cd.p as any).body.dataStream).toBe('Site\r\n');
    expect((cd.p as any).body.customRanges[0]).toMatchObject({ startIndex: 0, endIndex: 3, properties: { url: 'https://example.com', tooltip: 'tip' } });
    expect(cellLink(cd)).toBe('https://example.com');
  });
  it('shows the address when the display text is empty', () => {
    expect(linkCell('', '#Sheet1!A1').v).toBe('Sheet1!A1');
  });
  it('falls back to the older custom.hl form and returns nothing for plain cells', () => {
    expect(cellLink({ v: 'x', custom: { hl: 'https://a' } } as any)).toBe('https://a');
    expect(cellLink({ v: 'x' })).toBeUndefined();
    expect(cellLink(null)).toBeUndefined();
    expect(cellLink({ p: { body: { customRanges: [{ rangeType: 1, properties: { url: 'x' } }] } } } as any)).toBeUndefined();
  });
});

describe('locationToUniver', () => {
  it('maps quoted and plain sheet locations to sheet ids', () => {
    expect(locationToUniver("'It''s mine'!B3", ids)).toBe('#gid=sheet-2&range=B3');
    expect(locationToUniver('Sheet1!$A$1:$B$2', ids)).toBe('#gid=sheet-1&range=A1:B2');
    expect(locationToUniver("#'Data 2024'!C9", ids)).toBe('#gid=sheet-3&range=C9');
  });
  it('keeps names, unknown sheets and bad ranges as text', () => {
    expect(locationToUniver('SomeName', ids)).toBe('#SomeName');
    expect(locationToUniver('Gone!A1', ids)).toBe('#Gone!A1');
    expect(locationToUniver('Sheet1!ZZZZ1', ids)).toBe('#Sheet1!ZZZZ1');
  });
});

describe('univerToExcelLink', () => {
  it('writes sheet links as locations, quoting names that need it', () => {
    expect(univerToExcelLink('#gid=sheet-1&range=B2', names)).toBe('#Sheet1!B2');
    expect(univerToExcelLink('#gid=sheet-2&range=A1:B2', names)).toBe("#'It''s mine'!A1:B2");
    expect(univerToExcelLink('#gid=sheet-3', names)).toBe("#'Data 2024'!A1");
  });
  it('drops links to deleted sheets and to Univer name ids', () => {
    expect(univerToExcelLink('#gid=sheet-9&range=A1', names)).toBeNull();
    expect(univerToExcelLink('#rangeid=abc', names)).toBeNull();
    expect(univerToExcelLink('#', names)).toBeNull();
  });
  it('keeps safe addresses, adds a scheme to www., and refuses unsafe ones', () => {
    expect(univerToExcelLink('https://a.b/c?d=1&e=2', names)).toBe('https://a.b/c?d=1&e=2');
    expect(univerToExcelLink('mailto:x@y.z', names)).toBe('mailto:x@y.z');
    expect(univerToExcelLink('www.example.com', names)).toBe('https://www.example.com');
    for (const bad of ['javascript:alert(1)', 'JaVaScRiPt:x', 'data:text/html,x', 'file:///etc/passwd', 'vbscript:x', 'example.com']) {
      expect(univerToExcelLink(bad, names)).toBeNull();
    }
  });
  it('round-trips a sheet link', () => {
    expect(univerToExcelLink(locationToUniver("'It''s mine'!D4", ids), names)).toBe("#'It''s mine'!D4");
  });
});

describe('readInternalLinks', () => {
  const doc = (inner: string) =>
    new DOMParser().parseFromString(
      `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><hyperlinks>${inner}</hyperlinks></worksheet>`,
      'application/xml',
    );
  it('reads location links only, at the first cell of their range', () => {
    const links = readInternalLinks(doc('<hyperlink ref="A1" r:id="rId1"/><hyperlink ref="B2:C3" location="Sheet1!A1" display="Go" tooltip="T"/><hyperlink ref="D1"/><hyperlink ref="A0" location="x"/>'));
    expect(links).toEqual([{ ref: 'B2:C3', row: 1, col: 1, location: 'Sheet1!A1', display: 'Go', tooltip: 'T' }]);
  });
  it('returns nothing without hyperlinks', () => {
    expect(readInternalLinks(new DOMParser().parseFromString('<worksheet/>', 'application/xml'))).toEqual([]);
  });
});

describe('withInternalLinksXml', () => {
  const l = [{ ref: 'A3', location: "'O & P'!B3", tooltip: 't' }];
  it('adds into an existing block, an empty block, or a new block at the right place', () => {
    expect(withInternalLinksXml('<worksheet><hyperlinks><hyperlink ref="A1" r:id="rId1"/></hyperlinks></worksheet>', l)).toBe(
      '<worksheet><hyperlinks><hyperlink ref="A1" r:id="rId1"/><hyperlink ref="A3" location="\'O &amp; P\'!B3" tooltip="t"/></hyperlinks></worksheet>',
    );
    expect(withInternalLinksXml('<worksheet><hyperlinks/></worksheet>', l)).toContain('<hyperlinks><hyperlink ref="A3"');
    expect(withInternalLinksXml('<worksheet><sheetData/><pageMargins/></worksheet>', l)).toMatch(/<\/hyperlinks><pageMargins\/>/);
    expect(withInternalLinksXml('<worksheet><sheetData/></worksheet>', l)).toMatch(/<\/hyperlinks><\/worksheet>$/);
  });
  it('changes nothing without links', () => {
    expect(withInternalLinksXml('<worksheet/>', [])).toBe('<worksheet/>');
  });
});

describe('notes', () => {
  it('reads plain and rich ExcelJS notes', () => {
    expect(noteText('hi')).toBe('hi');
    expect(noteText({ texts: [{ text: 'a' }, { text: 'b' }, { nope: 1 }] })).toBe('ab');
    expect(noteText(undefined)).toBe('');
    expect(noteText(5)).toBe('');
  });
  it('round-trips the note resource and survives junk', () => {
    const n = { id: 'n', row: 3, col: 2, width: 160, height: 72, note: 'x' };
    expect(notesFromResources([{ name: NOTE_RESOURCE, data: notesResource({ s1: [n] }) }])).toEqual({ s1: [n] });
    expect(notesFromResources([{ name: NOTE_RESOURCE, data: JSON.stringify({ s1: { '-1': { 0: n } }, s2: { 1: { a: n } }, s3: { 1: { 1: { note: 5 } } }, s4: null }) }])).toEqual({});
    expect(notesFromResources([{ name: NOTE_RESOURCE, data: '{' }])).toEqual({});
    expect(notesFromResources(undefined)).toEqual({});
  });
});
