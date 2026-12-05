/**
 * What a PDF font name says about the text: its family, and whether it is bold or italic.
 *
 * PDF.js does not report bold or italic for embedded subset fonts, but the font program it hands
 * over carries a `name` table rebuilt from the PDF's own font name ("AAAAAA+Caladea-Bold"). That
 * name is where Word, LibreOffice and Greek Office all write the face, so it is read here.
 */

export interface FontStyle {
  /** Office family name, or null when the PDF does not say. */
  family: string | null;
  bold: boolean;
  italic: boolean;
  mono: boolean;
}

export const UNKNOWN_FONT: FontStyle = Object.freeze({ family: null, bold: false, italic: false, mono: false });

/**
 * Faces that stand in for Office fonts in PDFs made on Linux, LibreOffice or Greek Office
 * (metric-compatible), and PostScript names of the Office fonts themselves. A converted document
 * asks for the Office family, which every Office installation has.
 */
const FAMILY_ALIASES: Record<string, string> = {
  caladea: 'Cambria',
  carlito: 'Calibri',
  'liberation serif': 'Times New Roman',
  'liberation sans': 'Arial',
  'liberation sans narrow': 'Arial Narrow',
  'liberation mono': 'Courier New',
  tinos: 'Times New Roman',
  arimo: 'Arial',
  cousine: 'Courier New',
  'tex gyre adventor': 'Century Gothic',
  helvetica: 'Arial',
  'helvetica neue': 'Arial',
  times: 'Times New Roman',
  'times roman': 'Times New Roman',
  'times new roman ps': 'Times New Roman',
  courier: 'Courier New',
  'courier new ps': 'Courier New',
  'arial ps': 'Arial',
  'arial mt': 'Arial',
  'dejavu sans': 'DejaVu Sans',
  'deja vu sans': 'DejaVu Sans',
  'deja vu serif': 'DejaVu Serif',
  'deja vu sans mono': 'DejaVu Sans Mono',
  'gfs didot': 'GFS Didot',
  symbol: 'Symbol',
  'zapf dingbats': 'Wingdings',
};

const MONO = /mono|courier|consolas|menlo|code|typewriter/i;
const BOLD = /bold|black|heavy|semibold|demibold|demi\b|extrabold|ultrabold|\bbd\b/i;
const ITALIC = /italic|oblique|\bit\b|\bita\b|kursiv/i;
// Words glued to the end of a PostScript name with no separator ("ArialMT", "TimesNewRomanPS",
// "ArialBold"). Only unambiguous ones: "Roman" or "Book" glued on may be part of the family.
const STYLE_WORDS = /(?<=[a-z])(Bold|Italic|Oblique|BoldItalic|BoldOblique|MT|PS|PSMT)+$/;
// Full names put the style after a space ("Liberation Sans Bold", "Times New Roman Bold Italic").
// "Black", "Book", "Light" and "Roman" stay: they are part of names such as "Arial Black" or
// "Times New Roman".
const SPACED_STYLE = /\s+(Bold|Italic|Oblique|Regular|Normal|Semibold|SemiBold|Demibold|DemiBold|Extrabold|ExtraBold)$/;

/** Split "TimesNewRoman" into "Times New Roman" and "GFSDidot" into "GFS Didot". */
function spaceWords(name: string): string {
  return name
    .replace(/(?<=[a-z])(?=[A-Z])/g, ' ')
    .replace(/(?<=[A-Z])(?=[A-Z][a-z])/g, ' ')
    .replace(/[_]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

/** Family, bold and italic from a PDF font name such as "ABCDEF+TimesNewRomanPS-BoldItalicMT". */
export function styleFromFontName(raw: string | null | undefined): FontStyle {
  if (!raw) return UNKNOWN_FONT;
  // A subset tag is six capital letters and a plus sign.
  const name = raw.replace(/^[A-Z]{6}\+/, '').trim();
  if (!name) return UNKNOWN_FONT;
  const cut = name.search(/[-,]/);
  const base = cut > 0 ? name.slice(0, cut) : name;
  const style = cut > 0 ? name.slice(cut + 1) : '';
  // Whatever follows the family: after a separator, or style words glued to the end.
  let family = base;
  let glued = '';
  for (let i = 0; i < 4; i++) {
    const m = STYLE_WORDS.exec(family) ?? (cut < 0 ? SPACED_STYLE.exec(family) : null);
    if (!m || m.index === 0) break;
    glued = family.slice(m.index) + glued;
    family = family.slice(0, m.index).replace(/[-, ]+$/, '');
  }
  const styleText = `${style} ${glued}`;
  const spaced = spaceWords(family);
  const alias = FAMILY_ALIASES[spaced.toLowerCase()];
  const resolved = alias ?? spaced;
  return {
    family: resolved || null,
    bold: BOLD.test(spaceWords(styleText)) || /bold|black|heavy/i.test(glued),
    italic: ITALIC.test(spaceWords(styleText)),
    mono: MONO.test(name),
  };
}

/**
 * The name a font program gives itself (OpenType `name` table: full name, else PostScript name,
 * else family). Returns null when the bytes are not a font or carry no name.
 */
export function fontProgramName(bytes: Uint8Array | null | undefined): string | null {
  if (!bytes || bytes.length < 12) return null;
  try {
    const dv = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    const tables = dv.getUint16(4);
    for (let i = 0; i < tables && 12 + i * 16 + 16 <= bytes.length; i++) {
      const p = 12 + i * 16;
      if (String.fromCharCode(bytes[p], bytes[p + 1], bytes[p + 2], bytes[p + 3]) !== 'name') continue;
      const off = dv.getUint32(p + 8);
      const count = dv.getUint16(off + 2);
      const strings = off + dv.getUint16(off + 4);
      const found = new Map<number, string>();
      for (let r = 0; r < count; r++) {
        const q = off + 6 + r * 12;
        if (q + 12 > bytes.length) break;
        const platform = dv.getUint16(q);
        const id = dv.getUint16(q + 6);
        const len = dv.getUint16(q + 8);
        const at = strings + dv.getUint16(q + 10);
        if (![1, 4, 6].includes(id) || found.has(id) || at + len > bytes.length) continue;
        let s = '';
        if (platform === 0 || platform === 3) {
          for (let k = 0; k + 1 < len; k += 2) s += String.fromCharCode((bytes[at + k] << 8) | bytes[at + k + 1]);
        } else {
          for (let k = 0; k < len; k++) s += String.fromCharCode(bytes[at + k]);
        }
        // eslint-disable-next-line no-control-regex
        s = s.replace(/[\u0000-\u001f]/g, '').trim();
        if (s) found.set(id, s);
      }
      return found.get(4) ?? found.get(6) ?? found.get(1) ?? null;
    }
  } catch {
    /* not a font we can read */
  }
  return null;
}
