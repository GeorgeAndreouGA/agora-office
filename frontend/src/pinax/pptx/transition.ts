/**
 * Slide transitions (<p:transition>), read and written on the slide's root.
 *
 * Pinax edits the common ones (Fade, Push, Wipe, Cover, Split, Cut) with their direction and
 * speed. Any other transition (the PowerPoint 2010+ ones written inside mc:AlternateContent,
 * such as Vortex or Morph) is shown by name and kept exactly as it is until it is changed.
 */
import { NS } from './xml';

export type TransitionKind = 'none' | 'fade' | 'push' | 'wipe' | 'cover' | 'split' | 'cut' | 'other';
export type Dir = 'l' | 'r' | 'u' | 'd';

export interface Transition {
  kind: TransitionKind;
  /** Push, wipe and cover: the edge the new slide comes from (PowerPoint's "From right" is 'r'). */
  dir: Dir;
  /** Seconds. */
  duration: number;
  /** For 'other': the element name PowerPoint used, such as "vortex". */
  name?: string;
}

export const TRANSITIONS: { kind: Exclude<TransitionKind, 'other'>; label: string; dirs: boolean }[] = [
  { kind: 'none', label: 'None', dirs: false },
  { kind: 'fade', label: 'Fade', dirs: false },
  { kind: 'push', label: 'Push', dirs: true },
  { kind: 'wipe', label: 'Wipe', dirs: true },
  { kind: 'cover', label: 'Cover', dirs: true },
  { kind: 'split', label: 'Split', dirs: false },
  { kind: 'cut', label: 'Cut', dirs: false },
];

const P14 = 'http://schemas.microsoft.com/office/powerpoint/2010/main';
const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const SPEED: Record<string, number> = { slow: 1, med: 0.75, fast: 0.5 };

// In the file, dir is the way the slide travels: PowerPoint's "From Right" is dir="l". Pinax
// names the edge it comes from, the opposite.
const OPP: Record<Dir, Dir> = { l: 'r', r: 'l', u: 'd', d: 'u' };

function transitionEl(root: Element): { el: Element; wrapper: Element | null } | null {
  for (const c of Array.from(root.children)) {
    if (c.namespaceURI === NS.p && c.localName === 'transition') return { el: c, wrapper: null };
    if (c.namespaceURI === MC && c.localName === 'AlternateContent') {
      // The Choice holds the 2010 transition; the Fallback the closest 2007 one.
      const branches = Array.from(c.children);
      for (const b of branches) {
        const t = Array.from(b.children).find((k) => k.namespaceURI === NS.p && k.localName === 'transition');
        if (t) return { el: t, wrapper: c };
      }
    }
  }
  return null;
}

/** The slide's transition, or kind 'none'. */
export function readTransition(root: Element): Transition {
  const found = transitionEl(root);
  if (!found) return { kind: 'none', dir: 'r', duration: 0.75 };
  const t = found.el;
  const dur = Number(t.getAttributeNS(P14, 'dur') ?? t.getAttribute('p14:dur'));
  const duration = dur > 0 ? dur / 1000 : (SPEED[t.getAttribute('spd') ?? 'fast'] ?? 0.5);
  const effect = Array.from(t.children).find((k) => k.localName !== 'sndAc' && k.localName !== 'extLst');
  if (!effect) return { kind: 'none', dir: 'r', duration };
  const name = effect.localName;
  const dirAttr = (effect.getAttribute('dir') ?? '') as Dir;
  const known = effect.namespaceURI === NS.p && ['fade', 'push', 'wipe', 'cover', 'split', 'cut'].includes(name);
  // PowerPoint 2010 wraps even a plain transition to add its duration; anything more is not ours.
  const extra = Array.from(t.attributes).some((a) => a.namespaceURI === P14 && a.localName !== 'dur');
  if (!known || extra) return { kind: 'other', dir: 'r', duration, name };
  const d: Dir = ['l', 'r', 'u', 'd'].includes(dirAttr) ? dirAttr : 'l';
  return { kind: name as TransitionKind, dir: OPP[d], duration };
}

/** Replace the slide's transition with `t` (kind 'none' removes it). A kind 'other' is left alone. */
export function writeTransition(root: Element, t: Transition): void {
  if (t.kind === 'other') return;
  const doc = root.ownerDocument;
  const found = transitionEl(root);
  if (found) root.removeChild(found.wrapper ?? found.el);
  if (t.kind === 'none') return;
  const el = doc.createElementNS(NS.p, 'p:transition');
  const spd = t.duration >= 0.9 ? 'slow' : t.duration >= 0.6 ? 'med' : 'fast';
  el.setAttribute('spd', spd);
  const fx = doc.createElementNS(NS.p, `p:${t.kind}`);
  if (t.kind === 'push' || t.kind === 'wipe' || t.kind === 'cover') fx.setAttribute('dir', OPP[t.dir]);
  if (t.kind === 'split') {
    fx.setAttribute('orient', 'vert');
    fx.setAttribute('dir', 'out');
  }
  el.appendChild(fx);
  // CT_Slide order: cSld, clrMapOvr, transition, timing, extLst.
  const after = Array.from(root.children).find((k) => (k.localName === 'timing' || k.localName === 'extLst') && k.namespaceURI === NS.p);
  root.insertBefore(el, after ?? null);
}

/** CSS keyframes for the slideshow: how the incoming slide enters. */
export function enterAnimation(t: Transition): Keyframe[] | null {
  const from = { l: 'translateX(-100%)', r: 'translateX(100%)', u: 'translateY(-100%)', d: 'translateY(100%)' }[t.dir];
  switch (t.kind) {
    case 'fade':
      return [{ opacity: 0 }, { opacity: 1 }];
    case 'push':
    case 'cover':
      return [{ transform: from }, { transform: 'none' }];
    case 'wipe': {
      const clip = { l: 'inset(0 100% 0 0)', r: 'inset(0 0 0 100%)', u: 'inset(0 0 100% 0)', d: 'inset(100% 0 0 0)' }[t.dir];
      return [{ clipPath: clip }, { clipPath: 'inset(0 0 0 0)' }];
    }
    case 'split':
      return [{ clipPath: 'inset(0 50% 0 50%)' }, { clipPath: 'inset(0 0 0 0)' }];
    case 'other':
      return [{ opacity: 0 }, { opacity: 1 }];
    default:
      return null;
  }
}
