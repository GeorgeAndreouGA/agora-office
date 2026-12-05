import { describe, expect, it } from 'vitest';
import { strFromU8, unzipSync } from 'fflate';
import { inspectPackage } from '../../../lib/fileGate';
import { countDocx } from '../../wordcount';
import { writeDocx, xmlText } from '../docx';
import { layout } from '../layout';
import type { DocModel, PdfPage, PdfTextItem } from '../model';

const font = (bold = false) => ({ family: 'Cambria', bold, italic: false, mono: false });
const item = (text: string, x: number, baseline: number, o: Partial<PdfTextItem> = {}): PdfTextItem => ({
  text,
  x,
  baseline,
  width: o.width ?? text.length * (o.size ?? 11) * 0.5,
  size: 11,
  font: font(),
  rtl: false,
  spaceBefore: false,
  ...o,
});
const page = (items: PdfTextItem[], o: Partial<PdfPage> = {}): PdfPage => ({ width: 595, height: 842, items, images: [], rotatedItems: 0, ...o });

// A 1x1 transparent PNG.
const PNG = Uint8Array.from(
  atob('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg=='),
  (c) => c.charCodeAt(0),
);

function sampleModel(): DocModel {
  return layout([
    page(
      [
        item('Episode one', 72, 80, { size: 16.5, font: font(true) }),
        item('1.', 72, 110),
        item('First & best <track>', 90, 110),
        item('2.', 72, 124),
        item('Second track', 90, 124),
        item('Name', 72, 160),
        item('Value', 300, 160),
        item('Closing words with a control character \u0007 removed.', 72, 400),
      ],
      { images: [{ x: 200, top: 200, width: 100, height: 50, bytes: PNG, type: 'png', hash: 'x' }] },
    ),
  ]);
}

function parts(bytes: Uint8Array) {
  return unzipSync(bytes);
}

describe('writeDocx', () => {
  it('writes a package the Greek Office gate accepts, with every XML part well formed', () => {
    const bytes = writeDocx(sampleModel(), { title: 'Sample & "test"' });
    expect(() => inspectPackage(bytes, 'docx')).not.toThrow();
    for (const [name, data] of Object.entries(parts(bytes))) {
      if (!/\.(xml|rels)$/.test(name)) continue;
      const doc = new DOMParser().parseFromString(strFromU8(data), 'application/xml');
      expect(doc.getElementsByTagName('parsererror'), name).toHaveLength(0);
    }
  });

  it('writes headings, numbered items, tabs and pictures as Word structures, not positioned boxes', () => {
    const files = parts(writeDocx(sampleModel(), { title: 'Sample' }));
    const doc = strFromU8(files['word/document.xml']);
    expect(doc).not.toContain('txbxContent');
    expect(doc).not.toContain('wp:anchor');
    expect(doc).toContain('<w:pStyle w:val="Heading1"/>');
    expect(doc.match(/<w:numId w:val="1"\/>/g)).toHaveLength(2);
    expect(doc).toContain('First &amp; best &lt;track&gt;');
    expect(doc).not.toContain('1.</w:t>');
    expect(doc).toContain('Name</w:t></w:r>'.replace('</w:r>', '<w:tab/>'));
    expect(doc).not.toContain('\u0007');
    expect(doc).toContain('<wp:inline');
    expect(files['word/media/image1.png']).toEqual(PNG);
    expect(strFromU8(files['[Content_Types].xml'])).toContain('Extension="png"');
    expect(strFromU8(files['word/_rels/document.xml.rels'])).toContain('Target="media/image1.png"');
    const numbering = strFromU8(files['word/numbering.xml']);
    expect(numbering).toContain('<w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/>');
    expect(strFromU8(files['docProps/core.xml'])).toContain('<dc:title>Sample</dc:title>');
  });

  it('counts as body text in Word Count', () => {
    const stats = countDocx(writeDocx(sampleModel(), { title: 'Sample' }));
    expect(stats.words).toBeGreaterThanOrEqual(14);
    expect(stats.paragraphs).toBe(5);
  });

  it('writes an empty but valid document when the PDF had no text', () => {
    const bytes = writeDocx(layout([page([])]), { title: 'Empty' });
    expect(() => inspectPackage(bytes, 'docx')).not.toThrow();
  });
});

describe('xmlText', () => {
  it('escapes markup and drops characters XML cannot hold', () => {
    expect(xmlText('a < b & c > d')).toBe('a &lt; b &amp; c &gt; d');
    expect(xmlText('x\u0000y\uFFFEz')).toBe('xyz');
    expect(xmlText('tab\tkept')).toBe('tab\tkept');
  });
});
