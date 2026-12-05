/**
 * The shapes passed between the three steps of PDF to Word:
 *   extract (pdf.js, browser only)  ->  layout (pure)  ->  docx (pure)
 * All lengths are in points, measured from the top-left corner of the page.
 */
import type { FontStyle } from './fontName';

/** One run of text as the PDF draws it. */
export interface PdfTextItem {
  text: string;
  /** Left edge. */
  x: number;
  /** Baseline, from the top of the page. */
  baseline: number;
  width: number;
  /** Font size. */
  size: number;
  font: FontStyle;
  rtl: boolean;
  /** A whitespace item came just before this one in the PDF. */
  spaceBefore: boolean;
}

export interface PdfImage {
  x: number;
  top: number;
  width: number;
  height: number;
  bytes: Uint8Array;
  type: 'png' | 'jpeg';
  /** Cheap fingerprint of the pixels, to recognise a logo repeated on every page. */
  hash: string;
}

export interface PdfPage {
  width: number;
  height: number;
  items: PdfTextItem[];
  images: PdfImage[];
  /** Text drawn at an angle (watermarks, vertical labels), left out. */
  rotatedItems: number;
}

export interface Run {
  text: string;
  bold: boolean;
  italic: boolean;
  /** Font size when it differs from the paragraph's, else null. */
  size: number | null;
  /** Family when it differs from the document's, else null. */
  family: string | null;
  superscript: boolean;
}

export type Align = 'left' | 'center' | 'right' | 'both';

export type Block =
  | { kind: 'heading'; level: 1 | 2 | 3; runs: Run[]; align: Align }
  | { kind: 'paragraph'; runs: Run[]; align: Align; indentLeft: number; firstLine: number; size: number }
  | { kind: 'listItem'; list: number; level: number; runs: Run[]; indentLeft: number; hanging: number; size: number }
  | { kind: 'image'; image: PdfImage; width: number; height: number; align: Align; indentLeft: number };

export type ListFormat = 'bullet' | 'decimal' | 'lowerLetter' | 'upperLetter';

export interface ListLevel {
  format: ListFormat;
  /** Text after the number ("." or ")"), or the bullet character. */
  suffix: string;
  start: number;
  indentLeft: number;
  hanging: number;
}

export interface ListDef {
  id: number;
  levels: ListLevel[];
}

export interface DocModel {
  blocks: Block[];
  lists: ListDef[];
  page: { width: number; height: number; marginTop: number; marginRight: number; marginBottom: number; marginLeft: number };
  body: { size: number; family: string | null };
  /** Heading levels 1..n: size and whether the text was bold. */
  headings: { size: number; bold: boolean }[];
  /** The document's language (BCP 47), when the PDF says. */
  lang?: string | null;
  stats: ConversionStats;
}

export interface ConversionStats {
  pages: number;
  /** Pages with no text at all: scans or pictures only. */
  pagesWithoutText: number;
  images: number;
  headerFooterLines: number;
  rotatedItems: number;
}
