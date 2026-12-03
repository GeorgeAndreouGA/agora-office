/**
 * One font map for all three editors: which bundled face stands in for a family the visitor may
 * not have. The bundled faces are the metric-compatible ones shipped with @docx-editor.dev/fonts
 * (Carlito for Calibri, Caladea for Cambria, Liberation for Arial/Times/Courier, TeX Gyre Adventor
 * for Century Gothic).
 *
 * Only what is drawn changes: every editor keeps the family name written in the file, so a file
 * saved here still asks for its own fonts when it is opened in Office.
 */

/** The Office families the bundled faces stand in for. */
export type FontTarget = 'Calibri' | 'Cambria' | 'Arial' | 'Times New Roman' | 'Courier New' | 'Century Gothic';

export const FONT_TARGETS: readonly FontTarget[] = ['Calibri', 'Cambria', 'Arial', 'Times New Roman', 'Courier New', 'Century Gothic'];

const ALIASES: Record<string, FontTarget> = {
  calibri: 'Calibri',
  'calibri light': 'Calibri',
  carlito: 'Calibri',
  aptos: 'Calibri',
  'aptos display': 'Calibri',
  'aptos narrow': 'Calibri',
  'segoe ui': 'Calibri',
  'segoe ui light': 'Calibri',
  'segoe ui semibold': 'Calibri',
  'segoe ui semilight': 'Calibri',
  candara: 'Calibri',
  corbel: 'Calibri',
  'open sans': 'Calibri',
  'noto sans': 'Calibri',
  roboto: 'Calibri',
  'source sans pro': 'Calibri',
  'alegreya sans': 'Calibri',
  cambria: 'Cambria',
  'cambria math': 'Cambria',
  caladea: 'Cambria',
  constantia: 'Cambria',
  'gfs didot': 'Cambria',
  'gfs neohellenic': 'Cambria',
  'noto serif': 'Cambria',
  arial: 'Arial',
  'arial greek': 'Arial',
  'arial unicode ms': 'Arial',
  'arial black': 'Arial',
  'arial narrow': 'Arial',
  helvetica: 'Arial',
  'helvetica neue': 'Arial',
  'liberation sans': 'Arial',
  'dejavu sans': 'Arial',
  'microsoft sans serif': 'Arial',
  tahoma: 'Arial',
  verdana: 'Arial',
  'trebuchet ms': 'Arial',
  'gill sans mt': 'Arial',
  'franklin gothic book': 'Arial',
  'franklin gothic medium': 'Arial',
  'lucida sans': 'Arial',
  'lucida sans unicode': 'Arial',
  'times new roman': 'Times New Roman',
  'times new roman greek': 'Times New Roman',
  times: 'Times New Roman',
  'liberation serif': 'Times New Roman',
  'dejavu serif': 'Times New Roman',
  georgia: 'Times New Roman',
  garamond: 'Times New Roman',
  'book antiqua': 'Times New Roman',
  'palatino linotype': 'Times New Roman',
  'bookman old style': 'Times New Roman',
  'sylfaen': 'Times New Roman',
  'courier new': 'Courier New',
  courier: 'Courier New',
  'liberation mono': 'Courier New',
  'dejavu sans mono': 'Courier New',
  consolas: 'Courier New',
  'lucida console': 'Courier New',
  'cascadia code': 'Courier New',
  'cascadia mono': 'Courier New',
  'century gothic': 'Century Gothic',
  'tex gyre adventor': 'Century Gothic',
  futura: 'Century Gothic',
  avenir: 'Century Gothic',
};

/** Symbol fonts draw pictures in place of letters: no text face can stand in for them. */
export function isSymbolFont(family: string): boolean {
  return /^(symbol|wingdings( 2| 3)?|webdings|marlett|ms outlook|bookshelf symbol 7|mt extra)$/i.test(family.trim());
}

/** The bundled face that stands in for a family named in a file. */
export function fontTarget(family: string): FontTarget {
  const f = family.trim().toLowerCase();
  if (ALIASES[f]) return ALIASES[f];
  if (/mono|code|courier|typewriter/.test(f)) return 'Courier New';
  if (/sans/.test(f)) return /narrow|condensed|arial|helvetica|grotesk/.test(f) ? 'Arial' : 'Calibri';
  if (/serif/.test(f)) return 'Times New Roman';
  if (/roman|garamond|baskerville|didot|bodoni|minion|caslon|book|antiqua|times|georgia/.test(f)) return 'Times New Roman';
  if (/gothic|futura|avenir/.test(f)) return 'Century Gothic';
  if (/arial|helvetica|tahoma|verdana/.test(f)) return 'Arial';
  return 'Calibri';
}

/** True when the family is one of the bundled targets or a name the font package already serves. */
export function isTargetFamily(family: string): boolean {
  const f = family.trim().toLowerCase();
  return FONT_TARGETS.some((t) => t.toLowerCase() === f);
}
