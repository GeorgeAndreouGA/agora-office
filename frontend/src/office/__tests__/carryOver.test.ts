import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';
import { carryOverFonts } from '../carryOver';

const pack = (files: Record<string, string>) =>
  zipSync(Object.fromEntries(Object.entries(files).map(([name, value]) => [name, strToU8(value)])));
const unpack = (bytes: Uint8Array) =>
  Object.fromEntries(Object.entries(unzipSync(bytes)).map(([name, value]) => [name, strFromU8(value)]));

const types = '<Types><Default Extension="xml" ContentType="application/xml"/></Types>';
const rels = (entries: string) => `<Relationships xmlns="x">${entries}</Relationships>`;

const originalDocx = pack({
  '[Content_Types].xml': types,
  'word/fontTable.xml':
    '<w:fonts xmlns:w="w" xmlns:r="r"><w:font w:name="Segoe Script"><w:pitch w:val="variable"/>' +
    '<w:embedRegular r:id="rId1" w:fontKey="{1}"/></w:font><w:font w:name="Only Here"><w:embedBold r:id="rId2" w:fontKey="{2}"/></w:font></w:fonts>',
  'word/_rels/fontTable.xml.rels': rels(
    '<Relationship Id="rId1" Type="f" Target="fonts/font1.odttf"/><Relationship Id="rId2" Type="f" Target="fonts/font2.odttf"/>',
  ),
  'word/fonts/font1.odttf': 'FONT-ONE',
  'word/fonts/font2.odttf': 'FONT-TWO',
});

describe('carryOverFonts', () => {
  it('puts embedded Word fonts back into the saved file', () => {
    const saved = pack({
      '[Content_Types].xml': types,
      'word/fontTable.xml': '<w:fonts xmlns:w="w"><w:font w:name="Segoe Script"><w:pitch w:val="variable"/></w:font></w:fonts>',
    });
    const out = unpack(carryOverFonts(originalDocx, saved, 'docx'));
    const table = out['word/fontTable.xml']!;
    expect(table).toContain('xmlns:r=');
    expect(table).toMatch(/w:name="Segoe Script"><w:pitch w:val="variable"\/><w:embedRegular r:id="rIdFont1" w:fontKey="\{1\}"\/>/);
    expect(table).toMatch(/<w:font w:name="Only Here"><w:embedBold r:id="rIdFont2"/);
    expect(out['word/_rels/fontTable.xml.rels']).toContain('Id="rIdFont2"');
    expect(out['word/fonts/carried1.odttf']).toBe('FONT-ONE');
    expect(out['word/fonts/carried2.odttf']).toBe('FONT-TWO');
    expect(out['[Content_Types].xml']).toContain('Extension="odttf"');
  });

  it('puts the embedded font list back into a presentation, in schema order', () => {
    const original = pack({
      'ppt/presentation.xml':
        '<p:presentation a="1"><p:sldSz/><p:notesSz/><p:embeddedFontLst><p:embeddedFont><p:font typeface="X"/>' +
        '<p:regular r:id="rId9"/></p:embeddedFont></p:embeddedFontLst></p:presentation>',
      'ppt/_rels/presentation.xml.rels': rels('<Relationship Id="rId9" Type="f" Target="fonts/font1.fntdata"/>'),
      'ppt/fonts/font1.fntdata': 'SLIDE-FONT',
    });
    const saved = pack({
      '[Content_Types].xml': types,
      'ppt/presentation.xml': '<p:presentation a="1"><p:sldSz/><p:notesSz/><p:defaultTextStyle/></p:presentation>',
      'ppt/_rels/presentation.xml.rels': rels('<Relationship Id="rId1" Type="t" Target="slides/slide1.xml"/>'),
    });
    const out = unpack(carryOverFonts(original, saved, 'pptx'));
    expect(out['ppt/presentation.xml']).toBe(
      '<p:presentation embedTrueTypeFonts="1" a="1"><p:sldSz/><p:notesSz/><p:embeddedFontLst><p:embeddedFont>' +
        '<p:font typeface="X"/><p:regular r:id="rIdFont1"/></p:embeddedFont></p:embeddedFontLst>' +
        '<p:defaultTextStyle/></p:presentation>',
    );
    expect(out['ppt/fonts/carried1.fntdata']).toBe('SLIDE-FONT');
  });

  it('leaves a file without embedded fonts untouched', () => {
    const plain = pack({ '[Content_Types].xml': types, 'word/fontTable.xml': '<w:fonts/>' });
    expect(carryOverFonts(plain, plain, 'docx')).toBe(plain);
    expect(carryOverFonts(null, plain, 'docx')).toBe(plain);
  });
});
