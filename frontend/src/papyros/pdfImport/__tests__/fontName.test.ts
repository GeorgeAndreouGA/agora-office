import { describe, expect, it } from 'vitest';
import { fontProgramName, styleFromFontName } from '../fontName';

describe('styleFromFontName', () => {
  it.each([
    ['AAAAAA+Caladea-Bold', 'Cambria', true, false],
    ['AAAAAB+Caladea-Regular', 'Cambria', false, false],
    ['ABCDEF+TimesNewRomanPS-BoldItalicMT', 'Times New Roman', true, true],
    ['ArialMT', 'Arial', false, false],
    ['Arial-BoldMT', 'Arial', true, false],
    ['Calibri,Italic', 'Calibri', false, true],
    ['GFSDidot-Regular', 'GFS Didot', false, false],
    ['LiberationSans-Bold', 'Arial', true, false],
    ['Helvetica-BoldOblique', 'Arial', true, true],
    ['Times-Roman', 'Times New Roman', false, false],
    ['MinionPro-It', 'MinionPro', false, true],
    ['OpenSans-SemiBold', 'Open Sans', true, false],
    ['SegoeUI', 'Segoe UI', false, false],
    ['DejaVuSans-Bold', 'DejaVu Sans', true, false],
    // Full names, as in the fonts PDF.js puts in for Helvetica and Arial when a PDF does not embed them.
    ['Liberation Sans Bold', 'Arial', true, false],
    ['Liberation Sans Bold Italic', 'Arial', true, true],
    ['Liberation Serif Regular', 'Times New Roman', false, false],
    ['Times New Roman', 'Times New Roman', false, false],
    ['Arial Black', 'Arial Black', false, false],
  ])('%s is %s (bold %s, italic %s)', (name, family, bold, italic) => {
    const s = styleFromFontName(name);
    expect(s.family).toBe(family === 'MinionPro' ? 'Minion Pro' : family);
    expect(s.bold).toBe(bold);
    expect(s.italic).toBe(italic);
  });

  it('marks monospaced families', () => {
    expect(styleFromFontName('CourierNewPSMT')).toMatchObject({ family: 'Courier New', mono: true });
    expect(styleFromFontName('Carlito')).toMatchObject({ family: 'Calibri', mono: false });
  });

  it('says nothing when there is no name', () => {
    expect(styleFromFontName(null)).toEqual({ family: null, bold: false, italic: false, mono: false });
    expect(styleFromFontName('ABCDEF+')).toMatchObject({ family: null });
  });
});

/** A minimal font file: an sfnt header and one `name` table with the given records. */
function fakeFont(records: { platform: number; id: number; text: string }[]): Uint8Array {
  const strings: number[] = [];
  const recs: number[][] = [];
  for (const r of records) {
    const bytes =
      r.platform === 1
        ? [...r.text].map((c) => c.charCodeAt(0))
        : [...r.text].flatMap((c) => [c.charCodeAt(0) >> 8, c.charCodeAt(0) & 0xff]);
    recs.push([r.platform, 0, 0, r.id, bytes.length, strings.length]);
    strings.push(...bytes);
  }
  const tableOffset = 12 + 16;
  const table: number[] = [];
  const u16 = (v: number) => table.push(v >> 8, v & 0xff);
  u16(0);
  u16(recs.length);
  u16(6 + recs.length * 12);
  for (const r of recs) r.forEach(u16);
  table.push(...strings);
  const out = new Uint8Array(tableOffset + table.length);
  const dv = new DataView(out.buffer);
  dv.setUint32(0, 0x00010000);
  dv.setUint16(4, 1);
  out.set([...'name'].map((c) => c.charCodeAt(0)), 12);
  dv.setUint32(12 + 8, tableOffset);
  dv.setUint32(12 + 12, table.length);
  out.set(table, tableOffset);
  return out;
}

describe('fontProgramName', () => {
  it('reads the full name, as PDF.js writes it from the PDF font name', () => {
    const font = fakeFont([
      { platform: 3, id: 1, text: 'AAAAAA+Caladea-Bold' },
      { platform: 3, id: 4, text: 'AAAAAA+Caladea-Bold' },
    ]);
    expect(fontProgramName(font)).toBe('AAAAAA+Caladea-Bold');
  });
  it('falls back to the PostScript name, then the family, and reads Mac records', () => {
    expect(fontProgramName(fakeFont([{ platform: 3, id: 6, text: 'Foo-Italic' }]))).toBe('Foo-Italic');
    expect(fontProgramName(fakeFont([{ platform: 1, id: 1, text: 'Bar' }]))).toBe('Bar');
  });
  it('returns null for bytes that are not a font', () => {
    expect(fontProgramName(new Uint8Array([1, 2, 3]))).toBeNull();
    expect(fontProgramName(null)).toBeNull();
    expect(fontProgramName(new Uint8Array(40))).toBeNull();
  });
});
