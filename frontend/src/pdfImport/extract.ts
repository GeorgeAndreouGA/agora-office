/**
 * Read a PDF with PDF.js (Mozilla, Apache-2.0) in a worker: every text run with its position,
 * size and font, and every picture with where it is drawn. Nothing is rendered and nothing leaves
 * the tab. PDF.js never runs the PDF's own scripts here: the scripting engine is not loaded.
 */
import { getDocument, OPS, PDFWorker } from 'pdfjs-dist';
import type { PDFPageProxy, TextItem } from 'pdfjs-dist/types/src/display/api';
import { fontProgramName, styleFromFontName, UNKNOWN_FONT, type FontStyle } from './fontName';
import type { PdfImage, PdfPage, PdfTextItem } from './model';

/** Most pages converted in one go. */
export const MAX_PDF_PAGES = 1000;
/** Most pictures kept, and the longest side a picture is stored at. */
const MAX_IMAGES = 400;
const MAX_IMAGE_SIDE = 2000;

export class PdfImportError extends Error {
  constructor(message: string) {
    super(message);
    this.name = 'PdfImportError';
  }
}

// PDF.js asks for these files only when a PDF needs them: CMaps for some Chinese, Japanese and
// Korean text, standard fonts when a PDF does not embed Helvetica or Times, and decoders for
// JPEG 2000 / JBIG2 pictures. They are served from this site like every other asset.
const urlsByName = (m: Record<string, string>) => new Map(Object.entries(m).map(([k, v]) => [k.slice(k.lastIndexOf('/') + 1), v]));
const CMAPS = urlsByName(import.meta.glob('/node_modules/pdfjs-dist/cmaps/*.bcmap', { query: '?url', import: 'default', eager: true }));
const FONTS = urlsByName(
  import.meta.glob(['/node_modules/pdfjs-dist/standard_fonts/*.pfb', '/node_modules/pdfjs-dist/standard_fonts/*.ttf'], {
    query: '?url',
    import: 'default',
    eager: true,
  }),
);
const WASM = urlsByName(
  import.meta.glob(['/node_modules/pdfjs-dist/wasm/openjpeg.wasm', '/node_modules/pdfjs-dist/wasm/jbig2.wasm'], {
    query: '?url',
    import: 'default',
    eager: true,
  }),
);

class BundledDataFactory {
  constructor(_options: unknown) {}
  async fetch({ kind, filename }: { kind: string; filename: string }): Promise<Uint8Array> {
    const table = kind === 'cMapUrl' ? CMAPS : kind === 'standardFontDataUrl' ? FONTS : kind === 'wasmUrl' ? WASM : null;
    const url = table?.get(filename);
    if (!url) throw new Error(`${filename} is not bundled`);
    const res = await fetch(url);
    if (!res.ok) throw new Error(`${filename}: HTTP ${res.status}`);
    return new Uint8Array(await res.arrayBuffer());
  }
}

type Matrix = [number, number, number, number, number, number];
const IDENTITY: Matrix = [1, 0, 0, 1, 0, 0];
/** m1 then m2, as PDF.js Util.transform. */
const mul = (m1: number[], m2: number[]): Matrix => [
  m1[0] * m2[0] + m1[2] * m2[1],
  m1[1] * m2[0] + m1[3] * m2[1],
  m1[0] * m2[2] + m1[2] * m2[3],
  m1[1] * m2[2] + m1[3] * m2[3],
  m1[0] * m2[4] + m1[2] * m2[5] + m1[4],
  m1[1] * m2[4] + m1[3] * m2[5] + m1[5],
];
const apply = (m: number[], x: number, y: number): [number, number] => [m[0] * x + m[2] * y + m[4], m[1] * x + m[3] * y + m[5]];

export interface ExtractedPdf {
  pages: PdfPage[];
  title: string | null;
  lang: string | null;
}

export async function extractPdf(bytes: Uint8Array, onProgress?: (done: number, total: number) => void): Promise<ExtractedPdf> {
  const port = new Worker(new URL('./pdf.worker.ts', import.meta.url), { type: 'module', name: 'papyros-pdf' });
  const worker = PDFWorker.create({ port });
  const task = getDocument({
    // PDF.js takes over the buffer it is given: hand it a copy.
    data: bytes.slice(),
    worker,
    BinaryDataFactory: BundledDataFactory,
    useWorkerFetch: false,
    cMapPacked: true,
    // Only the outlines of the text are needed, never a rendering: no fonts are installed.
    disableFontFace: true,
    useSystemFonts: false,
    // Keeps each font program, whose name table says which face (and so bold or italic) it is.
    fontExtraProperties: true,
    enableXfa: false,
    stopAtErrors: false,
    maxImageSize: 64 * 1024 * 1024,
    verbosity: 0,
  });
  try {
    let doc;
    try {
      doc = await task.promise;
    } catch (err) {
      const name = (err as { name?: string } | null)?.name;
      if (name === 'PasswordException') {
        throw new PdfImportError('This PDF is password-protected. Open it in a PDF reader, save a copy without the password, and try again.');
      }
      if (name === 'InvalidPDFException') throw new PdfImportError('This PDF is damaged and cannot be read.');
      throw new PdfImportError('This PDF could not be read.');
    }
    if (doc.numPages > MAX_PDF_PAGES) {
      throw new PdfImportError(`This PDF has ${doc.numPages} pages. Papyros converts PDFs of up to ${MAX_PDF_PAGES} pages.`);
    }
    const fontCache = new Map<string, FontStyle>();
    const imageBudget = { left: MAX_IMAGES };
    const pages: PdfPage[] = [];
    let lang: string | null = null;
    for (let n = 1; n <= doc.numPages; n++) {
      const page = await doc.getPage(n);
      try {
        const result = await readPage(page, fontCache, imageBudget);
        lang ??= result.lang;
        pages.push(result.page);
      } finally {
        page.cleanup();
      }
      onProgress?.(n, doc.numPages);
    }
    let title: string | null = null;
    try {
      const meta = await doc.getMetadata();
      const t = (meta.info as { Title?: unknown } | null)?.Title;
      if (typeof t === 'string' && t.trim()) title = t.trim().slice(0, 200);
    } catch {
      /* no metadata */
    }
    return { pages, title, lang };
  } finally {
    await task.destroy().catch(() => undefined);
    worker.destroy();
    port.terminate();
  }
}

async function readPage(
  page: PDFPageProxy,
  fontCache: Map<string, FontStyle>,
  imageBudget: { left: number },
): Promise<{ page: PdfPage; lang: string | null }> {
  const viewport = page.getViewport({ scale: 1 });
  const vt = viewport.transform as number[];
  // The operator list makes PDF.js hand over the fonts and pictures the page uses.
  const ops = await page.getOperatorList();
  const content = await page.getTextContent();

  const items: PdfTextItem[] = [];
  let rotatedItems = 0;
  let spaceBefore = false;
  for (const raw of content.items) {
    if (!('str' in raw)) continue;
    const it = raw as TextItem;
    if (!it.str) continue;
    if (!it.str.trim()) {
      spaceBefore = true;
      continue;
    }
    const m = mul(vt, it.transform as number[]);
    // Upright text has no rotation left once the page's own rotation is applied.
    const scaleX = Math.hypot(m[0], m[1]);
    const size = Math.hypot(m[2], m[3]);
    if (size < 1 || scaleX < 0.01 || Math.abs(m[1]) > 0.05 * scaleX || m[0] < 0) {
      rotatedItems++;
      spaceBefore = false;
      continue;
    }
    items.push({
      text: it.str,
      x: m[4],
      baseline: m[5],
      // At scale 1 the viewport only turns or flips the page, so the width is already in points.
      width: it.width,
      size,
      font: fontOf(page, it.fontName, fontCache),
      rtl: it.dir === 'rtl',
      spaceBefore,
    });
    spaceBefore = false;
  }

  const images = await pageImages(page, ops, vt, imageBudget);
  return {
    page: { width: viewport.width, height: viewport.height, items, images, rotatedItems },
    lang: content.lang ?? null,
  };
}

function fontOf(page: PDFPageProxy, id: string, cache: Map<string, FontStyle>): FontStyle {
  const known = cache.get(id);
  if (known) return known;
  let style = UNKNOWN_FONT;
  try {
    if (page.commonObjs.has(id)) {
      const font = page.commonObjs.get(id) as {
        data?: Uint8Array;
        bold?: boolean;
        italic?: boolean;
        fallbackName?: string;
      };
      const fromName = styleFromFontName(fontProgramName(font.data));
      style = {
        family: fromName.family,
        bold: fromName.bold || font.bold === true,
        italic: fromName.italic || font.italic === true,
        mono: fromName.mono || font.fallbackName === 'monospace',
      };
    }
  } catch {
    /* the font did not load; its text still converts */
  }
  cache.set(id, style);
  return style;
}

interface ImageData0 {
  width: number;
  height: number;
  bitmap?: ImageBitmap;
  data?: Uint8Array | Uint8ClampedArray;
  kind?: number;
}

const FILLS = new Set<number>([OPS.fill, OPS.eoFill, OPS.fillStroke, OPS.eoFillStroke, OPS.closeFillStroke, OPS.closeEOFillStroke]);

/** The one picture a tiling pattern paints, if that is what it is. */
function patternPicture(args: unknown[]): string | null {
  if (args[0] !== 'TilingPattern') return null;
  const tile = args[2] as { fnArray: number[]; argsArray: unknown[][] };
  const painted = tile.argsArray.filter((_, k) => tile.fnArray[k] === OPS.paintImageXObject);
  return painted.length === 1 ? (painted[0][0] as string) : null;
}

async function pageImages(
  page: PDFPageProxy,
  ops: { fnArray: number[]; argsArray: unknown[][] },
  vt: number[],
  budget: { left: number },
): Promise<PdfImage[]> {
  const out: PdfImage[] = [];
  let ctm: Matrix = IDENTITY;
  const stack: Matrix[] = [];
  let inAnnotation = 0;
  // Some PDFs (ours from "Download as PDF" among them) place a picture by filling a shape with it.
  let fillPicture: string | null = null;
  const fills: (string | null)[] = [];

  /** Keep the picture drawn over the given corners of the current coordinate space. */
  const keep = async (x0: number, y0: number, x1: number, y1: number, source: () => Promise<ImageData0 | null>) => {
    if (inAnnotation || budget.left <= 0) return;
    const m = mul(vt, ctm);
    const corners = [apply(m, x0, y0), apply(m, x1, y0), apply(m, x0, y1), apply(m, x1, y1)];
    const xs = corners.map((c) => c[0]);
    const ys = corners.map((c) => c[1]);
    const box = { x: Math.min(...xs), top: Math.min(...ys), width: Math.max(...xs) - Math.min(...xs), height: Math.max(...ys) - Math.min(...ys) };
    if (box.width < 6 || box.height < 6) return;
    const data = await source();
    if (!data) return;
    const encoded = await encodeImage(data).catch(() => null);
    if (!encoded) return;
    budget.left--;
    out.push({ ...box, ...encoded });
  };
  for (let k = 0; k < ops.fnArray.length; k++) {
    const fn = ops.fnArray[k];
    const args = ops.argsArray[k] ?? [];
    switch (fn) {
      case OPS.save:
        stack.push(ctm);
        fills.push(fillPicture);
        break;
      case OPS.restore:
        ctm = stack.pop() ?? IDENTITY;
        fillPicture = fills.pop() ?? null;
        break;
      case OPS.transform:
        ctm = mul(ctm, args as number[]);
        break;
      case OPS.paintFormXObjectBegin: {
        stack.push(ctm);
        const matrix = args[0] as number[] | null;
        if (Array.isArray(matrix) && matrix.length === 6) ctm = mul(ctm, matrix);
        break;
      }
      case OPS.paintFormXObjectEnd:
        ctm = stack.pop() ?? IDENTITY;
        break;
      case OPS.beginGroup: {
        stack.push(ctm);
        const matrix = (args[0] as { matrix?: number[] } | null)?.matrix;
        if (Array.isArray(matrix) && matrix.length === 6) ctm = mul(ctm, matrix);
        break;
      }
      case OPS.endGroup:
        ctm = stack.pop() ?? IDENTITY;
        break;
      case OPS.beginAnnotation:
        inAnnotation++;
        stack.push(ctm);
        break;
      case OPS.endAnnotation:
        inAnnotation = Math.max(0, inAnnotation - 1);
        ctm = stack.pop() ?? IDENTITY;
        break;
      case OPS.paintImageXObject:
        await keep(0, 0, 1, 1, () => objectData(page, args[0] as string));
        break;
      case OPS.paintInlineImageXObject:
        await keep(0, 0, 1, 1, () => Promise.resolve(args[0] as ImageData0));
        break;
      case OPS.setFillColorN:
        fillPicture = patternPicture(args);
        break;
      case OPS.setFillRGBColor:
      case OPS.setFillGray:
      case OPS.setFillCMYKColor:
      case OPS.setFillColorSpace:
      case OPS.setFillColor:
      case OPS.setFillTransparent:
        fillPicture = null;
        break;
      case OPS.constructPath: {
        const bounds = args[2] as ArrayLike<number> | null;
        const picture = fillPicture;
        if (picture && bounds && FILLS.has(args[0] as number)) {
          await keep(bounds[0], bounds[1], bounds[2], bounds[3], () => objectData(page, picture));
        }
        break;
      }
      default:
        break;
    }
  }
  return out;
}

function objectData(page: PDFPageProxy, id: string): Promise<ImageData0 | null> {
  const objs = id.startsWith('g_') ? page.commonObjs : page.objs;
  return new Promise((resolve) => {
    try {
      if (objs.has(id)) resolve(objs.get(id) as ImageData0);
      else objs.get(id, (d: ImageData0) => resolve(d ?? null));
    } catch {
      resolve(null);
    }
  });
}

/** Pixels from PDF.js (a bitmap, or raw rows) as a PNG or JPEG file. */
async function encodeImage(img: ImageData0): Promise<Omit<PdfImage, 'x' | 'top' | 'width' | 'height'> | null> {
  const { width, height } = img;
  if (!width || !height) return null;
  const scale = Math.min(1, MAX_IMAGE_SIDE / Math.max(width, height));
  const w = Math.max(1, Math.round(width * scale));
  const h = Math.max(1, Math.round(height * scale));
  const canvas = new OffscreenCanvas(w, h);
  const ctx = canvas.getContext('2d');
  if (!ctx) return null;
  if (img.bitmap) {
    ctx.drawImage(img.bitmap, 0, 0, w, h);
  } else if (img.data) {
    const rgba = toRgba(img.data, width, height, img.kind ?? 0);
    if (!rgba) return null;
    const full = new OffscreenCanvas(width, height);
    full.getContext('2d')!.putImageData(new ImageData(rgba, width, height), 0, 0);
    ctx.drawImage(full, 0, 0, w, h);
  } else {
    return null;
  }
  const pixels = ctx.getImageData(0, 0, w, h).data;
  let opaque = true;
  let hash = 0x811c9dc5;
  for (let i = 0; i < pixels.length; i += 4) {
    if (pixels[i + 3] < 255) opaque = false;
    if (i % 388 === 0) hash = Math.imul(hash ^ (pixels[i] ^ (pixels[i + 1] << 8) ^ (pixels[i + 2] << 16)), 0x01000193);
  }
  // Photos are much smaller as JPEG; anything with transparency stays PNG.
  const type = opaque && w * h > 160_000 ? 'jpeg' : 'png';
  const blob = await canvas.convertToBlob(type === 'jpeg' ? { type: 'image/jpeg', quality: 0.88 } : { type: 'image/png' });
  return { bytes: new Uint8Array(await blob.arrayBuffer()), type, hash: `${w}x${h}:${(hash >>> 0).toString(16)}` };
}

/** PDF.js raw image kinds: 1 = 1-bit grey, 2 = RGB, 3 = RGBA. */
function toRgba(data: Uint8Array | Uint8ClampedArray, width: number, height: number, kind: number): Uint8ClampedArray<ArrayBuffer> | null {
  const out = new Uint8ClampedArray(width * height * 4);
  if (kind === 3) {
    out.set(data.subarray(0, out.length));
  } else if (kind === 2) {
    for (let i = 0, j = 0; i < width * height; i++, j += 3) {
      out[i * 4] = data[j];
      out[i * 4 + 1] = data[j + 1];
      out[i * 4 + 2] = data[j + 2];
      out[i * 4 + 3] = 255;
    }
  } else if (kind === 1) {
    const rowBytes = (width + 7) >> 3;
    for (let y = 0; y < height; y++) {
      for (let x = 0; x < width; x++) {
        const bit = (data[y * rowBytes + (x >> 3)] >> (7 - (x & 7))) & 1;
        const v = bit ? 255 : 0;
        const o = (y * width + x) * 4;
        out[o] = out[o + 1] = out[o + 2] = v;
        out[o + 3] = 255;
      }
    }
  } else {
    return null;
  }
  return out;
}

