import { describe, expect, it } from 'vitest';
import { strToU8, zipSync } from 'fflate';
import { bodyParagraphs, countDocx, countText } from '../wordcount';

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const MC = 'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"';
const doc = (body: string) => `<?xml version="1.0"?><w:document ${W} ${MC}><w:body>${body}<w:sectPr/></w:body></w:document>`;
const p = (...runs: string[]) => `<w:p>${runs.join('')}</w:p>`;
const r = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;

describe('countText', () => {
  it('counts an empty document as all zeros', () => {
    expect(countText([])).toEqual({ words: 0, characters: 0, charactersWithSpaces: 0, paragraphs: 0 });
  });
  it('counts words, characters and paragraphs as Word does', () => {
    expect(countText(['The quick brown fox.', 'Jumps over.'])).toEqual({
      words: 6,
      characters: 27,
      charactersWithSpaces: 31,
      paragraphs: 2,
    });
  });
  it('does not count empty or blank paragraphs', () => {
    expect(countText(['', '   ', 'one']).paragraphs).toBe(1);
    expect(countText(['   ']).charactersWithSpaces).toBe(3);
  });
  it('treats hyphenated words and contractions as one word, and lone punctuation as a word', () => {
    expect(countText(["well-known don't"]).words).toBe(2);
    expect(countText(['a — b']).words).toBe(3);
  });
  it('splits on tabs, line breaks and no-break spaces', () => {
    expect(countText(['a\tb\nc d']).words).toBe(4);
  });
  it('counts Greek and accented words', () => {
    expect(countText(['Καλημέρα κόσμε, café']).words).toBe(3);
  });
  it('counts each Chinese or Japanese character as a word', () => {
    expect(countText(['你好世界']).words).toBe(4);
    expect(countText(['Hello你好']).words).toBe(3);
  });
  it('counts characters outside the Basic Multilingual Plane once', () => {
    expect(countText(['😀 ok']).characters).toBe(3);
  });
});

describe('bodyParagraphs', () => {
  it('joins runs of one paragraph', () => {
    expect(bodyParagraphs(doc(p(r('Hel'), r('lo '), r('world'))))).toEqual(['Hello world']);
  });
  it('reads tabs and breaks as spaces, but not tab stops', () => {
    const x = doc(`<w:p><w:pPr><w:tabs><w:tab w:val="left" w:pos="720"/></w:tabs></w:pPr><w:r><w:t>a</w:t><w:tab/><w:t>b</w:t><w:br/><w:t>c</w:t></w:r></w:p>`);
    expect(bodyParagraphs(x)).toEqual(['a\tb\nc']);
  });
  it('leaves out deleted tracked text but keeps inserted text', () => {
    const x = doc(p(r('keep '), '<w:del w:id="1"><w:r><w:delText>gone</w:delText></w:r></w:del>', '<w:ins w:id="2">' + r('new') + '</w:ins>'));
    expect(bodyParagraphs(x)).toEqual(['keep new']);
  });
  it('counts a field result but not its code', () => {
    const x = doc(
      p(
        r('Page '),
        '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> PAGE </w:instrText></w:r>',
        '<w:r><w:fldChar w:fldCharType="separate"/></w:r>',
        r('3'),
        '<w:r><w:fldChar w:fldCharType="end"/></w:r>',
      ),
    );
    expect(bodyParagraphs(x)).toEqual(['Page 3']);
  });
  it('handles nested fields', () => {
    const x = doc(
      p(
        '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>IF </w:instrText></w:r>',
        '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>PAGE</w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>',
        r('1'),
        '<w:r><w:fldChar w:fldCharType="end"/></w:r>',
        '<w:r><w:fldChar w:fldCharType="separate"/></w:r>',
        r('yes'),
        '<w:r><w:fldChar w:fldCharType="end"/></w:r>',
      ),
    );
    expect(bodyParagraphs(x)).toEqual(['yes']);
  });
  it('leaves out text boxes and the fallback copy of drawings', () => {
    const box = '<w:txbxContent>' + p(r('in a box')) + '</w:txbxContent>';
    const x = doc(p(r('body'), `<w:r><mc:AlternateContent><mc:Choice Requires="wps">${box}</mc:Choice><mc:Fallback>${box}</mc:Fallback></mc:AlternateContent></w:r>`));
    expect(bodyParagraphs(x)).toEqual(['body']);
  });
  it('counts every paragraph inside table cells', () => {
    const x = doc(`<w:tbl><w:tr><w:tc>${p(r('a'))}</w:tc><w:tc>${p(r('b c'))}</w:tc></w:tr></w:tbl>`);
    expect(bodyParagraphs(x)).toEqual(['a', 'b c']);
  });
  it('decodes entities and keeps no-break hyphens', () => {
    const x = doc(p(r('R&amp;D'), '<w:r><w:noBreakHyphen/></w:r>', r('x')));
    expect(bodyParagraphs(x)).toEqual(['R&D-x']);
  });
  it('returns nothing for malformed XML or a missing body', () => {
    expect(bodyParagraphs('<w:document')).toEqual([]);
    expect(bodyParagraphs(`<w:document ${W}/>`)).toEqual([]);
  });
});

describe('countDocx', () => {
  it('counts the main document part of a package', () => {
    const bytes = zipSync({ 'word/document.xml': strToU8(doc(p(r('Two words')) + p(r('three')))) });
    expect(countDocx(bytes)).toEqual({ words: 3, characters: 13, charactersWithSpaces: 14, paragraphs: 2 });
  });
  it('counts a package without a document, or bytes that are not a zip, as empty', () => {
    expect(countDocx(zipSync({ 'a.txt': strToU8('x') })).words).toBe(0);
    expect(countDocx(new Uint8Array([1, 2, 3])).words).toBe(0);
  });
});
