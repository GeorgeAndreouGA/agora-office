import { describe, expect, it } from 'vitest';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import * as ExcelJS from 'exceljs';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { readNotes, readWorkbookNotes, withCanonicalNoteParts } from '../notesparts';
import { noteText } from '../links';

const FIXTURE = resolve(__dirname, '../../../../tests/fixtures/features_links_notes.xlsx');

async function load(bytes: Uint8Array) {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer);
  return wb;
}

describe('withCanonicalNoteParts', () => {
  it('lets ExcelJS open a workbook whose notes live at openpyxl part names, keeping the notes', async () => {
    const bytes = new Uint8Array(readFileSync(FIXTURE));
    await expect(load(bytes)).rejects.toThrow();
    const fixed = withCanonicalNoteParts(bytes)!;
    expect(fixed).not.toBeNull();
    const files = unzipSync(fixed);
    expect(files['xl/comments1.xml']).toBeDefined();
    expect(files['xl/drawings/vmlDrawing1.vml']).toBeDefined();
    expect(files['xl/comments/comment1.xml']).toBeUndefined();
    const wb = await load(fixed);
    expect(wb.getWorksheet('Links')).toBeDefined();
    // ExcelJS drops plain-<t> note text, so Abakion reads notes itself.
    expect(noteText(wb.getWorksheet('Links')!.getCell('B1').note)).toBe('');
    expect(readWorkbookNotes(bytes)?.get('Links')).toEqual([
      { row: 0, col: 1, text: 'Checked by the treasurer' },
      { row: 4, col: 2, text: 'Empty cell with a note\nsecond line' },
    ]);
  });

  it('leaves a workbook with canonical or no notes alone', () => {
    const plain = zipSync({ 'xl/worksheets/_rels/sheet1.xml.rels': strToU8('<Relationships><Relationship Id="r" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="../comments1.xml"/></Relationships>'), 'xl/comments1.xml': strToU8('<comments/>') });
    expect(withCanonicalNoteParts(plain)).toBeNull();
    expect(withCanonicalNoteParts(zipSync({ 'a.txt': strToU8('x') }))).toBeNull();
    expect(withCanonicalNoteParts(new Uint8Array([1, 2, 3]))).toBeNull();
  });

  it('makes an absolute link to a canonical part relative', () => {
    const z = zipSync({ 'xl/worksheets/_rels/sheet1.xml.rels': strToU8('<Relationships><Relationship Id="r" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="/xl/comments1.xml"/></Relationships>'), 'xl/comments1.xml': strToU8('<comments/>') });
    expect(strFromU8(unzipSync(withCanonicalNoteParts(z)!)['xl/worksheets/_rels/sheet1.xml.rels'])).toContain('Target="../comments1.xml"');
  });

  it('drops a link to a note part that does not exist, and does not overwrite existing parts', () => {
    const z = zipSync({
      'xl/worksheets/_rels/sheet1.xml.rels': strToU8('<Relationships><Relationship Id="a" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="../missing.xml"/><Relationship Id="b" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="notes/n.xml"/></Relationships>'),
      'xl/worksheets/notes/n.xml': strToU8('<comments>moved</comments>'),
      'xl/comments1.xml': strToU8('<comments>other</comments>'),
    });
    const files = unzipSync(withCanonicalNoteParts(z)!);
    const rels = strFromU8(files['xl/worksheets/_rels/sheet1.xml.rels']);
    expect(rels).not.toContain('missing');
    expect(rels).toContain('Target="../comments2.xml"');
    expect(strFromU8(files['xl/comments1.xml'])).toBe('<comments>other</comments>');
    expect(strFromU8(files['xl/comments2.xml'])).toBe('<comments>moved</comments>');
  });
});

describe('readNotes', () => {
  const pkg = (comments: string, target = '../comments1.xml') =>
    zipSync({
      'xl/worksheets/_rels/sheet1.xml.rels': strToU8(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="c" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="${target}"/></Relationships>`),
      'xl/comments1.xml': strToU8(`<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><commentList>${comments}</commentList></comments>`),
    });
  const sheets = new Map([['S', 'xl/worksheets/sheet1.xml']]);

  it('joins rich-text runs, skips phonetic runs and normalises line ends', () => {
    const notes = readNotes(pkg('<comment ref="$B$2"><text><r><rPr><b/></rPr><t>Kleon:</t></r><r><t xml:space="preserve">\r\nPaid</t></r><rPh><t>ignored</t></rPh></text></comment>'), sheets);
    expect(notes.get('S')).toEqual([{ row: 1, col: 1, text: 'Kleon:\nPaid' }]);
  });
  it('skips empty notes, bad refs and notes without text', () => {
    const notes = readNotes(pkg('<comment ref="A1"><text><t>  </t></text></comment><comment ref="nope"><text><t>x</t></text></comment><comment ref="C3"/>'), sheets);
    expect(notes.size).toBe(0);
  });
  it('finds comments through an absolute target and survives a missing part or junk', () => {
    expect(readNotes(pkg('<comment ref="AA10"><text><t>x</t></text></comment>', '/xl/comments1.xml'), sheets).get('S')).toEqual([{ row: 9, col: 26, text: 'x' }]);
    expect(readNotes(pkg('', '../missing.xml'), sheets).size).toBe(0);
    expect(readNotes(new Uint8Array([0]), sheets).size).toBe(0);
    expect(readWorkbookNotes(new Uint8Array([0]))).toBeNull();
  });
});
