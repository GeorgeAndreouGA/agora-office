/**
 * Fonts for Papyros: the packaged substitutes, widened with the shared font map.
 *
 * packagedFonts() serves the six Office families it ships (and a few aliases). Any other family a
 * document names used to be measured with the engine's fixed fallback, so lines broke in different
 * places than in Word. This resolver asks the package for the bundled face the shared map picks
 * for each such family and adds a substitution from the document's name to that face. The name in
 * the file is never changed.
 */
import { defineFontResolver } from '@docx-editor.dev/react';
import { PACKAGED_FAMILY_ALIASES, packagedFonts } from '@docx-editor.dev/fonts';
import { fontTarget, isSymbolFont, isTargetFamily } from '../lib/fonts';

type Request = Parameters<ReturnType<typeof packagedFonts>>[0];

const servedByPackage = (family: string) =>
  isTargetFamily(family) || Object.keys(PACKAGED_FAMILY_ALIASES).some((a) => a.toLowerCase() === family.trim().toLowerCase());

export function papyrosFonts() {
  const packaged = packagedFonts({ onFailure: () => undefined });
  return defineFontResolver(async (request: Request) => {
    const extra = new Map<string, string>(); // document family -> target family
    for (const family of request.families) {
      if (!family || servedByPackage(family) || isSymbolFont(family)) continue;
      extra.set(family, fontTarget(family));
    }
    const fragment = await packaged({
      ...request,
      families: [...new Set([...request.families, ...extra.values()])],
    });
    if (!extra.size) return fragment;
    const substitutions = [...fragment.substitutions];
    for (const [family, target] of extra) {
      for (const s of fragment.substitutions) {
        if (s.from.family.toLowerCase() !== target.toLowerCase()) continue;
        substitutions.push({ from: { ...s.from, family }, to: s.to });
      }
    }
    return { ...fragment, substitutions };
  });
}
