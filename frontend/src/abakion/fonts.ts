/**
 * Fonts for Abakion. The grid draws on a canvas with the family names written in the workbook, so
 * a font the visitor does not have (Calibri, Excel's own default, on most non-Windows machines)
 * fell back to the browser's default serif. Here every family the workbook uses, plus the Office
 * families offered in the font menu, is registered as a FontFace under its own name, backed by
 * the bundled metric-compatible face the shared font map picks. The workbook keeps its names.
 */
import { packagedFonts } from '@docx-editor.dev/fonts';
import { FONT_TARGETS, fontTarget, isSymbolFont } from '../lib/fonts';

/** Offered in Univer's font menu or common in workbooks, so a later pick draws right too. */
const ALWAYS = ['Calibri', 'Cambria', 'Arial', 'Times New Roman', 'Courier New', 'Century Gothic', 'Aptos', 'Tahoma', 'Verdana', 'Georgia', 'Helvetica'];

/** Register the faces; resolves with a function that removes them again. Never rejects. */
export async function registerSheetFonts(families: Iterable<string>): Promise<() => void> {
  const wanted = new Set<string>(ALWAYS);
  for (const f of families) if (f && f.trim() && !isSymbolFont(f)) wanted.add(f.trim());
  const registered: FontFace[] = [];
  try {
    const fragment = await packagedFonts({ onFailure: () => undefined })({
      families: [...FONT_TARGETS],
      defaultFamily: 'Calibri',
    });
    const substitute = new Map<string, string>();
    for (const s of fragment.substitutions) substitute.set(s.from.family.toLowerCase(), s.to.family.toLowerCase());
    for (const family of wanted) {
      const target = fontTarget(family);
      const sub = substitute.get(target.toLowerCase()) ?? target.toLowerCase();
      for (const src of fragment.sources) {
        if (src.request.family.toLowerCase() !== sub) continue;
        try {
          const face = new FontFace(family, src.bytes.slice().buffer, {
            weight: src.request.weight >= 600 ? '700' : '400',
            style: src.request.style,
          });
          document.fonts.add(face);
          registered.push(face);
        } catch {
          /* a face the browser rejects just falls back */
        }
      }
    }
    await Promise.all(registered.map((f) => f.load().catch(() => undefined)));
  } catch {
    /* fonts are a nicety: the grid still works with the browser's own */
  }
  return () => {
    for (const f of registered) document.fonts.delete(f);
  };
}
