/**
 * The converter writes a fresh package and leaves out fonts embedded in the file. This copies
 * them from the file as it was opened into the file being saved, so the document still looks
 * right on a computer that does not have those fonts.
 */
import { strFromU8, strToU8, unzipSync, zipSync, type Unzipped, type Zippable } from 'fflate';
import type { DocKind } from '../lib/config';

const FONT_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/font';
const REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const OFFICE_REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

const text = (files: Unzipped, path: string) => (files[path] ? strFromU8(files[path]) : '');

function relationships(xml: string): Map<string, string> {
  const map = new Map<string, string>();
  for (const [tag] of xml.matchAll(/<Relationship\b[^>]*>/g)) {
    const id = /\bId="([^"]*)"/.exec(tag)?.[1];
    const target = /\bTarget="([^"]*)"/.exec(tag)?.[1];
    if (id && target) map.set(id, target);
  }
  return map;
}

/** Path of a relationship target, relative to the folder of the part that owns it. */
function resolvePart(folder: string, target: string): string {
  const parts = target.startsWith('/') ? [] : folder.split('/');
  for (const piece of target.replace(/^\//, '').split('/')) {
    if (piece === '..') parts.pop();
    else if (piece && piece !== '.') parts.push(piece);
  }
  return parts.join('/');
}

function addDefaultType(files: Unzipped, extension: string, contentType: string) {
  const types = text(files, '[Content_Types].xml');
  if (new RegExp(`<Default[^>]*Extension="${extension}"`, 'i').test(types)) return;
  files['[Content_Types].xml'] = strToU8(
    types.replace('</Types>', `<Default Extension="${extension}" ContentType="${contentType}"/></Types>`),
  );
}

/**
 * Copies the font a relationship points at into `saved` and returns the id of a new
 * relationship for it in `relsPath`, or null when the original has no such font.
 */
function copyFont(
  original: Unzipped,
  saved: Unzipped,
  folder: string,
  target: string,
  relsPath: string,
): string | null {
  const source = original[resolvePart(folder, target)];
  if (!source) return null;
  const extension = /\.([A-Za-z0-9]+)$/.exec(target)?.[1] ?? 'fntdata';
  let n = 1;
  while (saved[`${folder}/fonts/carried${n}.${extension}`]) n += 1;
  saved[`${folder}/fonts/carried${n}.${extension}`] = source;

  const rels = text(saved, relsPath) || `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${REL_NS}"></Relationships>`;
  const taken = relationships(rels);
  let id = 1;
  while (taken.has(`rIdFont${id}`)) id += 1;
  const entry = `<Relationship Id="rIdFont${id}" Type="${FONT_REL}" Target="fonts/carried${n}.${extension}"/>`;
  saved[relsPath] = strToU8(
    rels.includes('</Relationships>')
      ? rels.replace('</Relationships>', `${entry}</Relationships>`)
      : rels.replace(/<Relationships\b([^>]*)\/>/, `<Relationships$1>${entry}</Relationships>`),
  );
  return `rIdFont${id}`;
}

const EMBED = /<w:embed(?:Regular|Bold|Italic|BoldItalic)\b[^>]*\/>/g;
const WORD_FONT = /<w:font\b[^>]*?(?:\/>|>[\s\S]*?<\/w:font>)/g;
const fontName = (font: string) => /\bw:name="([^"]*)"/.exec(font)?.[1] ?? '';

function carryWordFonts(original: Unzipped, saved: Unzipped): boolean {
  const table = text(original, 'word/fontTable.xml');
  const targets = relationships(text(original, 'word/_rels/fontTable.xml.rels'));
  let out = text(saved, 'word/fontTable.xml');
  if (!out) return false;
  let carried = false;

  for (const [font] of table.matchAll(WORD_FONT)) {
    const name = fontName(font);
    const embeds: string[] = [];
    for (const [embed] of font.matchAll(EMBED)) {
      const oldId = /\br:id="([^"]*)"/.exec(embed)?.[1];
      const target = oldId ? targets.get(oldId) : undefined;
      if (!target) continue;
      const id = copyFont(original, saved, 'word', target, 'word/_rels/fontTable.xml.rels');
      if (id) embeds.push(embed.replace(/\br:id="[^"]*"/, `r:id="${id}"`));
    }
    if (!embeds.length) continue;
    carried = true;
    const current = [...out.matchAll(WORD_FONT)].map((m) => m[0]).find((f) => fontName(f) === name);
    if (current) {
      const stripped = current.replace(EMBED, '');
      const merged = stripped.endsWith('/>')
        ? `${stripped.slice(0, -2)}>${embeds.join('')}</w:font>`
        : stripped.replace(/<\/w:font>$/, `${embeds.join('')}</w:font>`);
      out = out.replace(current, () => merged);
    } else {
      const added = `<w:font w:name="${name}">${embeds.join('')}</w:font>`;
      out = out.replace('</w:fonts>', () => `${added}</w:fonts>`);
    }
  }
  if (!carried) return false;
  if (!/<w:fonts\b[^>]*\bxmlns:r=/.test(out)) out = out.replace('<w:fonts', `<w:fonts xmlns:r="${OFFICE_REL_NS}"`);
  saved['word/fontTable.xml'] = strToU8(out);
  addDefaultType(saved, 'odttf', 'application/vnd.openxmlformats-officedocument.obfuscatedFont');
  return true;
}

function carrySlideFonts(original: Unzipped, saved: Unzipped): boolean {
  const list = /<p:embeddedFontLst>[\s\S]*?<\/p:embeddedFontLst>/.exec(text(original, 'ppt/presentation.xml'))?.[0];
  let out = text(saved, 'ppt/presentation.xml');
  if (!list || !out || out.includes('<p:embeddedFontLst')) return false;
  const targets = relationships(text(original, 'ppt/_rels/presentation.xml.rels'));
  let carried = false;
  const renumbered = list.replace(/<p:(regular|bold|italic|boldItalic)\b[^>]*\br:id="([^"]*)"[^>]*\/>/g, (_, style, oldId) => {
    const target = targets.get(oldId as string);
    const id = target ? copyFont(original, saved, 'ppt', target, 'ppt/_rels/presentation.xml.rels') : null;
    if (!id) return '';
    carried = true;
    return `<p:${style as string} r:id="${id}"/>`;
  });
  if (!carried) return false;
  // Schema order: the list comes after the slide sizes and before everything below.
  const next = /<p:(custShowLst|photoAlbum|custDataLst|kinsoku|defaultTextStyle|modifyVerifier|extLst)\b|<\/p:presentation>/.exec(out);
  if (!next) return false;
  out = out.slice(0, next.index) + renumbered + out.slice(next.index);
  if (!/<p:presentation\b[^>]*\bembedTrueTypeFonts=/.test(out)) {
    out = out.replace('<p:presentation ', '<p:presentation embedTrueTypeFonts="1" ');
  }
  saved['ppt/presentation.xml'] = strToU8(out);
  addDefaultType(saved, 'fntdata', 'application/x-fontdata');
  return true;
}

export function carryOverFonts(originalBytes: Uint8Array | null, savedBytes: Uint8Array, kind: DocKind): Uint8Array {
  if (!originalBytes || kind === 'xlsx') return savedBytes;
  const folder = kind === 'docx' ? 'word' : 'ppt';
  const original = unzipSync(originalBytes, {
    filter: (file) =>
      file.name.startsWith(`${folder}/fonts/`) ||
      (kind === 'docx'
        ? file.name === 'word/fontTable.xml' || file.name === 'word/_rels/fontTable.xml.rels'
        : file.name === 'ppt/presentation.xml' || file.name === 'ppt/_rels/presentation.xml.rels'),
  });
  if (!Object.keys(original).some((name) => name.startsWith(`${folder}/fonts/`))) return savedBytes;

  const saved = unzipSync(savedBytes);
  const carried = kind === 'docx' ? carryWordFonts(original, saved) : carrySlideFonts(original, saved);
  if (!carried) return savedBytes;
  return zipSync(saved as Zippable, { level: 6 });
}
