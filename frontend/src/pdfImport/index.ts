/**
 * PDF to Word: read the PDF (extract), rebuild flowing text from it (layout), write a .docx
 * (docx). Loaded only when someone converts a PDF; PDF.js is a large download.
 */
import { writeDocx } from './docx';
import { extractPdf, PdfImportError } from './extract';
import { layout } from './layout';
import type { ConversionStats } from './model';

export { PdfImportError } from './extract';

export interface ConvertedPdf {
  /** The new Word document. */
  bytes: Uint8Array;
  /** "report.pdf" becomes "report.docx". */
  name: string;
  /** What the person should know about the conversion, shown above the document. */
  notice: string;
}

export async function convertPdf(
  bytes: Uint8Array,
  fileName: string,
  onProgress?: (done: number, total: number) => void,
): Promise<ConvertedPdf> {
  const { pages, title, lang } = await extractPdf(bytes, onProgress);
  const model = layout(pages);
  model.lang = lang;
  if (!model.blocks.some((b) => b.kind !== 'image')) {
    throw new PdfImportError(
      model.blocks.length
        ? 'This PDF is made of scanned pages (pictures of text), so there is no text to convert. Papyros cannot read text from pictures.'
        : 'There is no text in this PDF to convert.',
    );
  }
  const base = fileName.replace(/\.pdf$/i, '').trim() || 'Converted PDF';
  return {
    bytes: writeDocx(model, { title: title ?? base }),
    name: `${base}.docx`,
    notice: conversionNotice(fileName, model.stats),
  };
}

export function conversionNotice(fileName: string, stats: ConversionStats): string {
  const parts = [
    `Converted from ${fileName}. The text, headings, lists and pictures are now ordinary Word content you can edit; ` +
      'the exact page layout is not kept. Save writes a new Word file and leaves the PDF unchanged.',
  ];
  if (stats.pagesWithoutText) {
    const n = stats.pagesWithoutText;
    parts.push(`${n} ${n === 1 ? 'page has' : 'pages have'} no text (scanned or pictures only) and came across as ${n === 1 ? 'a picture' : 'pictures'}.`);
  }
  if (stats.headerFooterLines) parts.push('Running headers, footers and page numbers were left out.');
  if (stats.rotatedItems) parts.push('Text set at an angle (such as a watermark) was left out.');
  return parts.join(' ');
}
