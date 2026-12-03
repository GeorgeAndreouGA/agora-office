/**
 * Set aside the parts of a .docx that the editor would refuse, and put them back on save.
 *
 * The editor refuses a whole document when any XML part in it is malformed, even a side part it
 * never shows (custom XML data, people lists, web settings...). Word ignores those. So before the
 * editor sees the file, every side part that does not parse is taken out together with the
 * relationships and content-type entry that point at it, and after each save the original bytes
 * are put back, so the saved file carries them exactly as the opened one did.
 *
 * Parts the document's text and formatting live in (body, styles, numbering, headers, notes...)
 * are never set aside: if one of those is damaged, the editor's own refusal stands.
 */
import { strFromU8, strToU8, unzipSync, zipSync, type Zippable } from 'fflate';
import { isSafeProlog } from '../lib/fileGate';

export interface Quarantine {
  /** The package the editor gets: the original, minus the set-aside parts. */
  bytes: Uint8Array;
  /** Set-aside part names, for the notice. Empty when nothing was set aside. */
  parts: string[];
  /** Put the set-aside parts back into a package the editor saved. */
  restore(saved: Uint8Array): Uint8Array;
}

/** Relationship types whose targets hold the document itself. */
const CORE_REL =
  /\/(officeDocument|styles|stylesWithEffects|numbering|settings|fontTable|theme|header|footer|footnotes|endnotes|comments|commentsExtended|commentsIds|commentsExtensible|glossaryDocument|image|chart|diagramData|diagramLayout|diagramColors|diagramQuickStyle|diagramDrawing|hyperlink)$/i;

interface HeldRel {
  /** The .rels part it came from. */
  relsPart: string;
  id: string;
  /** The <Relationship .../> element as it was written. */
  xml: string;
}

const REL_RE = /<(?:[\w.-]+:)?Relationship\b[^>]*?\/>/g;
const attrOf = (tag: string, name: string) => new RegExp(`\\b${name}\\s*=\\s*(?:"([^"]*)"|'([^']*)')`).exec(tag);
const valueOf = (tag: string, name: string) => {
  const m = attrOf(tag, name);
  return m ? (m[1] ?? m[2] ?? '') : '';
};

function dirOf(part: string): string {
  const i = part.lastIndexOf('/');
  return i < 0 ? '' : part.slice(0, i);
}

function resolve(relsPart: string, target: string): string {
  // word/_rels/document.xml.rels -> owner word/document.xml, base word/
  const ownerDir = dirOf(dirOf(relsPart));
  const raw = target.startsWith('/') ? target.slice(1) : `${ownerDir ? ownerDir + '/' : ''}${target}`;
  const out: string[] = [];
  for (const seg of raw.split('/')) {
    if (!seg || seg === '.') continue;
    if (seg === '..') out.pop();
    else out.push(seg);
  }
  return out.join('/');
}

function wellFormed(data: Uint8Array): boolean {
  if (!isSafeProlog(data)) return false;
  try {
    const doc = new DOMParser().parseFromString(strFromU8(data), 'application/xml');
    return doc.getElementsByTagName('parsererror').length === 0;
  } catch {
    return false;
  }
}

const NOTHING = (bytes: Uint8Array): Quarantine => ({ bytes, parts: [], restore: (saved) => saved });

export function quarantine(bytes: Uint8Array): Quarantine {
  let files: Record<string, Uint8Array>;
  try {
    files = unzipSync(bytes);
  } catch {
    return NOTHING(bytes); // the editor reports a damaged package itself
  }

  // Parts reached through a core relationship stay with the editor, whatever their state.
  const core = new Set<string>(['[Content_Types].xml', '_rels/.rels']);
  const rels = Object.keys(files).filter((n) => n.endsWith('.rels'));
  for (const relsPart of rels) {
    for (const tag of strFromU8(files[relsPart]).match(REL_RE) ?? []) {
      if (/^external$/i.test(valueOf(tag, 'TargetMode'))) continue;
      if (CORE_REL.test(valueOf(tag, 'Type'))) core.add(resolve(relsPart, valueOf(tag, 'Target')));
    }
  }

  const bad = Object.keys(files).filter(
    (n) => /\.xml$/i.test(n) && !core.has(n) && !/^word\/(document|styles|numbering|settings)\.xml$/i.test(n) && !wellFormed(files[n]),
  );
  if (!bad.length) return NOTHING(bytes);
  const badSet = new Set(bad);

  const held = new Map<string, Uint8Array>();
  for (const n of bad) {
    held.set(n, files[n]);
    delete files[n];
    // A set-aside part's own relationships go with it.
    const own = `${dirOf(n) ? dirOf(n) + '/' : ''}_rels/${n.slice(dirOf(n).length ? dirOf(n).length + 1 : 0)}.rels`;
    if (files[own]) {
      held.set(own, files[own]);
      delete files[own];
    }
  }

  const heldRels: HeldRel[] = [];
  for (const relsPart of Object.keys(files).filter((n) => n.endsWith('.rels'))) {
    const xml = strFromU8(files[relsPart]);
    let changed = false;
    const next = xml.replace(REL_RE, (tag) => {
      if (/^external$/i.test(valueOf(tag, 'TargetMode'))) return tag;
      if (!badSet.has(resolve(relsPart, valueOf(tag, 'Target')))) return tag;
      heldRels.push({ relsPart, id: valueOf(tag, 'Id'), xml: tag });
      changed = true;
      return '';
    });
    if (changed) files[relsPart] = strToU8(next);
  }

  const heldOverrides: string[] = [];
  const ct = strFromU8(files['[Content_Types].xml'] ?? new Uint8Array());
  const ctNext = ct.replace(/<(?:[\w.-]+:)?Override\b[^>]*?\/>/g, (tag) => {
    if (!badSet.has(valueOf(tag, 'PartName').replace(/^\//, ''))) return tag;
    heldOverrides.push(tag);
    return '';
  });
  if (heldOverrides.length) files['[Content_Types].xml'] = strToU8(ctNext);

  const restore = (saved: Uint8Array): Uint8Array => {
    let out: Record<string, Uint8Array>;
    try {
      out = unzipSync(saved);
    } catch {
      return saved;
    }
    for (const [name, data] of held) if (!(name in out)) out[name] = data;
    for (const r of heldRels) {
      const relsData = out[r.relsPart];
      if (!relsData) continue;
      const xml = strFromU8(relsData);
      const ids = new Set((xml.match(REL_RE) ?? []).map((t) => valueOf(t, 'Id')));
      let tag = r.xml;
      if (ids.has(r.id)) {
        // The editor renumbered its own links: give this one a free id (nothing in the document
        // body refers to a side part's link by id).
        let n = ids.size + 1;
        while (ids.has(`rIdQ${n}`)) n++;
        tag = tag.replace(attrOf(tag, 'Id')![0], `Id="rIdQ${n}"`);
      }
      out[r.relsPart] = strToU8(xml.replace(/<\/(?:[\w.-]+:)?Relationships>\s*$/, (end) => `${tag}${end}`));
    }
    if (heldOverrides.length && out['[Content_Types].xml']) {
      let ctOut = strFromU8(out['[Content_Types].xml']);
      for (const tag of heldOverrides) {
        const name = valueOf(tag, 'PartName');
        if (ctOut.includes(`PartName="${name}"`)) continue;
        ctOut = ctOut.replace(/<\/(?:[\w.-]+:)?Types>\s*$/, (end) => `${tag}${end}`);
      }
      out['[Content_Types].xml'] = strToU8(ctOut);
    }
    const zipped: Zippable = {};
    // [Content_Types].xml first, as Office writes it.
    if (out['[Content_Types].xml']) zipped['[Content_Types].xml'] = out['[Content_Types].xml'];
    for (const [name, data] of Object.entries(out)) if (name !== '[Content_Types].xml') zipped[name] = data;
    return zipSync(zipped, { level: 6 });
  };

  const zipped: Zippable = {};
  if (files['[Content_Types].xml']) zipped['[Content_Types].xml'] = files['[Content_Types].xml'];
  for (const [name, data] of Object.entries(files)) if (name !== '[Content_Types].xml') zipped[name] = data;
  return { bytes: zipSync(zipped, { level: 6 }), parts: bad, restore };
}
