/**
 * Entrance animations (<p:timing>), as PowerPoint's Animations tab makes them.
 *
 * Pinax edits the common entrance effects on whole objects: Appear, Fade, Fly In, Wipe and Zoom,
 * started On Click, With Previous or After Previous, with a duration and a delay. A slide whose
 * timing holds anything else (emphasis, exit or motion path effects, effects by paragraph,
 * triggers, sounds, media) keeps it exactly as it is, and it cannot be edited here. Either way,
 * an effect on an object that was deleted is dropped when saving, so PowerPoint never finds an
 * animation without its object.
 */
import { NS, attr, esc, is, kid, kids } from './xml';

export type AnimEffect = 'appear' | 'fade' | 'fly' | 'wipe' | 'zoom';
/** The edge the object comes from ("From left" is 'l'). */
export type AnimDir = 'l' | 'r' | 't' | 'b';
export type AnimStart = 'click' | 'with' | 'after';

export interface Anim {
  /** The element (its model id). */
  target: string;
  effect: AnimEffect;
  dir: AnimDir;
  /** Seconds. */
  duration: number;
  start: AnimStart;
  /** Seconds after its start. */
  delay: number;
}

export interface SlideTiming {
  list: Anim[];
  /** False when the slide's timing holds more than Pinax can edit; it is then kept as it is. */
  editable: boolean;
}

export const EFFECTS: { effect: AnimEffect; label: string; preset: number; dirs: boolean; duration: number }[] = [
  { effect: 'appear', label: 'Appear', preset: 1, dirs: false, duration: 0 },
  { effect: 'fade', label: 'Fade', preset: 10, dirs: false, duration: 0.5 },
  { effect: 'fly', label: 'Fly In', preset: 2, dirs: true, duration: 0.5 },
  { effect: 'wipe', label: 'Wipe', preset: 22, dirs: true, duration: 0.5 },
  { effect: 'zoom', label: 'Zoom', preset: 53, dirs: false, duration: 0.5 },
];

export const ANIM_DIRS: { dir: AnimDir; label: string }[] = [
  { dir: 'b', label: 'From bottom' },
  { dir: 'l', label: 'From left' },
  { dir: 'r', label: 'From right' },
  { dir: 't', label: 'From top' },
];

/** A new effect as PowerPoint adds it: on click, at its usual speed, Fly In and Wipe from the bottom. */
export function newAnim(target: string, effect: AnimEffect): Anim {
  return { target, effect, dir: 'b', duration: EFFECTS.find((e) => e.effect === effect)!.duration, start: 'click', delay: 0 };
}

// presetSubtype for the four edges.
const SUBTYPE: Record<AnimDir, number> = { t: 1, r: 2, b: 4, l: 8 };
const FROM_SUBTYPE: Record<number, AnimDir> = { 1: 't', 2: 'r', 4: 'b', 8: 'l' };
// Wipe's filter names the way the wipe moves, which is away from the edge it starts at.
const WIPE: Record<AnimDir, string> = { l: 'right', r: 'left', t: 'down', b: 'up' };

const ms = (s: string | null) => (s && /^\d+$/.test(s) ? Number(s) : null);

/** The p:timing of a slide, wrapped or not. */
function timingNodes(root: Element): Element[] {
  return Array.from(root.getElementsByTagNameNS(NS.p, 'timing'));
}

// ---------------------------------------------------------------- reading

/**
 * The slide's entrance effects. `elementOf` maps a shape id (spid) to the model id of a top-level
 * element, or returns null.
 */
export function readTiming(root: Element, elementOf: (spid: string) => string | null): SlideTiming {
  const all = timingNodes(root);
  if (!all.length) return { list: [], editable: true };
  const timing = kid(root, 'p:timing');
  // Only written inside mc:AlternateContent (PowerPoint 2010 effects): kept, not edited.
  if (!timing || all.length > 1) return { list: [], editable: false };
  let editable = true;
  const list: Anim[] = [];
  const rootTn = kid(kid(kid(timing, 'p:tnLst'), 'p:par'), 'p:cTn');
  const top = kids(kid(rootTn, 'p:childTnLst'));
  const main = top.find((s) => is(s, 'p:seq') && attr(kid(s, 'p:cTn'), 'nodeType') === 'mainSeq');
  if (top.length !== (main ? 1 : 0)) editable = false; // triggers (interactive sequences), media
  for (const bld of kids(kid(timing, 'p:bldLst'))) {
    // Effects by paragraph or by chart element.
    if (is(bld, 'p:bldP') && attr(bld, 'build') && attr(bld, 'build') !== 'whole') editable = false;
    if (is(bld, 'p:bldGraphic') && !kid(bld, 'p:bldAsOne')) editable = false;
    if (is(bld, 'p:bldOleChart') || is(bld, 'p:bldDgm')) editable = false;
  }
  for (const click of kids(kid(kid(main, 'p:cTn'), 'p:childTnLst'), 'p:par')) {
    for (const sub of kids(kid(kid(click, 'p:cTn'), 'p:childTnLst'), 'p:par')) {
      for (const fx of kids(kid(kid(sub, 'p:cTn'), 'p:childTnLst'))) {
        const tn = kid(fx, 'p:cTn');
        if (!is(fx, 'p:par') || !tn) {
          editable = false;
          continue;
        }
        const cls = attr(tn, 'presetClass');
        const id = Number(attr(tn, 'presetID'));
        const subtype = Number(attr(tn, 'presetSubtype') ?? 0);
        const node = attr(tn, 'nodeType');
        const targets = Array.from(fx.getElementsByTagNameNS(NS.p, 'spTgt'));
        const spid = targets[0]?.getAttribute('spid') ?? null;
        const el = spid ? elementOf(spid) : null;
        if (cls !== 'entr') {
          editable = false;
          continue;
        }
        if (!el || targets.some((t) => t.getAttribute('spid') !== spid || t.firstElementChild)) {
          // A shape inside a group, a missing shape, or a paragraph of a shape.
          editable = false;
          continue;
        }
        if (fx.getElementsByTagNameNS(NS.p, 'audio').length || fx.getElementsByTagNameNS(NS.p, 'cmd').length) editable = false;
        const known = EFFECTS.find((e) => e.preset === id);
        let effect: AnimEffect = known?.effect ?? 'fade';
        let dir: AnimDir = 'b';
        if (!known) editable = false;
        if (known?.dirs) {
          const d = FROM_SUBTYPE[subtype];
          if (d) dir = d;
          else editable = false; // diagonal directions
        }
        if (effect === 'zoom' && subtype !== 16 && subtype !== 0) editable = false; // zoom out, from the screen centre...
        // The duration of its longest behaviour, other than the one-tick visibility switch.
        let longest = 0;
        for (const b of Array.from(fx.getElementsByTagNameNS(NS.p, 'cBhvr'))) {
          const d = attr(kid(b, 'p:cTn'), 'dur');
          if (d === 'indefinite') editable = false;
          const n = ms(d) ?? 0;
          if (!is(b.parentElement, 'p:set')) longest = Math.max(longest, n);
        }
        if (fx.getElementsByTagNameNS(NS.p, 'iterate').length || attr(tn, 'repeatCount') || attr(tn, 'autoRev')) editable = false;
        if (effect === 'appear') longest = 0;
        if (known && effect !== 'appear' && !longest) effect = 'appear';
        const delay = (ms(attr(kid(kid(tn, 'p:stCondLst'), 'p:cond'), 'delay')) ?? 0) / 1000;
        const start: AnimStart = node === 'clickEffect' ? 'click' : node === 'afterEffect' ? 'after' : 'with';
        list.push({ target: el, effect, dir, duration: longest / 1000, start, delay });
      }
    }
  }
  if (!main && top.length) editable = false;
  return { list, editable };
}

// ---------------------------------------------------------------- writing

/** How an element is built: a shape (with or without text), a graphic frame, or anything else. */
export type BuildKind = 'text' | 'shape' | 'graphic' | 'other';

/**
 * The p:timing XML for these effects (without namespace declarations; it is parsed in the
 * slide's context), or '' when none of them has an element. `spidOf` gives the shape id an
 * element is saved with, or null when it is gone.
 */
export function timingXml(list: readonly Anim[], spidOf: (elId: string) => string | null, buildOf: (elId: string) => BuildKind): string {
  const live = list.map((a) => ({ a, spid: spidOf(a.target) })).filter((x): x is { a: Anim; spid: string } => !!x.spid);
  if (!live.length) return '';
  let id = 2;
  const next = () => ++id;
  const grpIds = new Map<string, number>();
  const builds: { spid: string; grp: number; kind: BuildKind }[] = [];

  // Click groups, each a list of sub-groups that run one after another; With Previous joins the
  // sub-group being built, After Previous starts a new one.
  const clicks: { auto: boolean; subs: { a: Anim; spid: string }[][] }[] = [];
  for (const x of live) {
    const cur = clicks[clicks.length - 1];
    if (!cur || x.a.start === 'click') clicks.push({ auto: !cur && x.a.start !== 'click', subs: [[x]] });
    else if (x.a.start === 'with') cur.subs[cur.subs.length - 1].push(x);
    else cur.subs.push([x]);
  }

  const effect = ({ a, spid }: { a: Anim; spid: string }, node: string) => {
    const grp = grpIds.get(spid) ?? 0;
    grpIds.set(spid, grp + 1);
    const kind = buildOf(a.target);
    if (kind !== 'other') builds.push({ spid, grp, kind });
    const info = EFFECTS.find((e) => e.effect === a.effect)!;
    const sub = info.dirs ? SUBTYPE[a.dir] : a.effect === 'zoom' ? 16 : 0;
    const d = Math.max(1, Math.round(a.duration * 1000));
    const tgt = `<p:tgtEl><p:spTgt spid="${esc(spid)}"/></p:tgtEl>`;
    const set = `<p:set><p:cBhvr><p:cTn id="${next()}" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>${tgt}<p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="visible"/></p:to></p:set>`;
    const anim = (attrName: string, from: string, to: string, additive: boolean) =>
      `<p:anim calcmode="lin" valueType="num"><p:cBhvr${additive ? ' additive="base"' : ''}><p:cTn id="${next()}" dur="${d}" fill="hold"/>${tgt}<p:attrNameLst><p:attrName>${attrName}</p:attrName></p:attrNameLst></p:cBhvr><p:tavLst><p:tav tm="0"><p:val>${from}</p:val></p:tav><p:tav tm="100000"><p:val>${to}</p:val></p:tav></p:tavLst></p:anim>`;
    const filter = (f: string) => `<p:animEffect transition="in" filter="${f}"><p:cBhvr><p:cTn id="${next()}" dur="${d}"/>${tgt}</p:cBhvr></p:animEffect>`;
    const str = (v: string) => `<p:strVal val="${v}"/>`;
    const head = `<p:par><p:cTn id="${next()}" presetID="${info.preset}" presetClass="entr" presetSubtype="${sub}" fill="hold"${kind === 'text' || kind === 'shape' || kind === 'graphic' ? ` grpId="${grp}"` : ''} nodeType="${node}"><p:stCondLst><p:cond delay="${Math.max(0, Math.round(a.delay * 1000))}"/></p:stCondLst><p:childTnLst>`;
    let body = set;
    if (a.effect === 'fade') body += filter('fade');
    else if (a.effect === 'wipe') body += filter(`wipe(${WIPE[a.dir]})`);
    else if (a.effect === 'zoom') body += anim('ppt_w', '<p:fltVal val="0"/>', str('#ppt_w'), false) + anim('ppt_h', '<p:fltVal val="0"/>', str('#ppt_h'), false) + filter('fade');
    else if (a.effect === 'fly') {
      const x = a.dir === 'l' ? '0-#ppt_w/2' : a.dir === 'r' ? '1+#ppt_w/2' : '#ppt_x';
      const y = a.dir === 't' ? '0-#ppt_h/2' : a.dir === 'b' ? '1+#ppt_h/2' : '#ppt_y';
      body += anim('ppt_x', str(x), str('#ppt_x'), true) + anim('ppt_y', str(y), str('#ppt_y'), true);
    }
    return `${head}${body}</p:childTnLst></p:cTn></p:par>`;
  };

  let groups = '';
  for (const click of clicks) {
    const clickId = next();
    let offset = 0;
    let subs = '';
    click.subs.forEach((sub, i) => {
      const subId = next();
      const fx = sub.map((x, k) => effect(x, k === 0 ? (i === 0 ? (x.a.start === 'click' ? 'clickEffect' : x.a.start === 'after' ? 'afterEffect' : 'withEffect') : 'afterEffect') : 'withEffect')).join('');
      subs += `<p:par><p:cTn id="${subId}" fill="hold"><p:stCondLst><p:cond delay="${offset}"/></p:stCondLst><p:childTnLst>${fx}</p:childTnLst></p:cTn></p:par>`;
      offset += Math.max(...sub.map((x) => Math.round((x.a.delay + (x.a.effect === 'appear' ? 0 : x.a.duration)) * 1000)));
    });
    // An effect that does not wait for a click starts with the slide.
    const begin = click.auto ? '<p:cond evt="onBegin" delay="0"><p:tn val="2"/></p:cond>' : '';
    groups += `<p:par><p:cTn id="${clickId}" fill="hold"><p:stCondLst><p:cond delay="indefinite"/>${begin}</p:stCondLst><p:childTnLst>${subs}</p:childTnLst></p:cTn></p:par>`;
  }
  const bld = builds
    .map((b) => (b.kind === 'graphic' ? `<p:bldGraphic spid="${esc(b.spid)}" grpId="${b.grp}"><p:bldAsOne/></p:bldGraphic>` : `<p:bldP spid="${esc(b.spid)}" grpId="${b.grp}"${b.kind === 'shape' ? ' animBg="1"' : ''}/>`))
    .join('');
  return (
    `<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>` +
    `<p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>${groups}</p:childTnLst></p:cTn>` +
    `<p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>` +
    `<p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq>` +
    `</p:childTnLst></p:cTn></p:par></p:tnLst>${bld ? `<p:bldLst>${bld}</p:bldLst>` : ''}</p:timing>`
  );
}

/** Put a timing element in its place on the slide root (after the transition, before extLst), replacing any. */
export function placeTiming(root: Element, timing: Element | null) {
  removeTiming(root);
  if (!timing) return;
  const ext = kid(root, 'p:extLst');
  root.insertBefore(timing, ext);
}

function removeTiming(root: Element) {
  for (const t of timingNodes(root)) {
    const holder = t.parentElement;
    if (holder && (holder.localName === 'Choice' || holder.localName === 'Fallback') && holder.parentElement?.localName === 'AlternateContent') {
      holder.parentElement.parentElement?.removeChild(holder.parentElement);
    } else holder?.removeChild(t);
  }
}

/**
 * Timing kept as it was: effects on shapes that are gone are taken out (with their build
 * entries), and so is a trigger on a shape that is gone. When no effect is left, the timing goes.
 */
export function pruneTiming(root: Element, alive: ReadonlySet<string>) {
  const timings = timingNodes(root);
  if (!timings.length) return;
  for (const t of timings) {
    for (const tgt of Array.from(t.getElementsByTagNameNS(NS.p, 'spTgt'))) {
      if (alive.has(tgt.getAttribute('spid') ?? '') || !tgt.isConnected) continue;
      // The effect (or trigger sequence) it belongs to.
      let n: Element | null = tgt;
      while (n && n !== t) {
        if (is(n, 'p:par') && attr(kid(n, 'p:cTn'), 'presetClass')) break;
        if (is(n, 'p:seq') || is(n, 'p:bldP') || is(n, 'p:bldGraphic') || is(n, 'p:bldOleChart') || is(n, 'p:bldDgm')) break;
        n = n.parentElement;
      }
      if (n && n !== t) n.parentElement?.removeChild(n);
    }
    for (const b of Array.from(t.getElementsByTagNameNS(NS.p, 'bldP')).concat(Array.from(t.getElementsByTagNameNS(NS.p, 'bldGraphic')))) {
      if (!alive.has(b.getAttribute('spid') ?? '')) b.parentElement?.removeChild(b);
    }
    // Click and sub groups left empty go too.
    let again = true;
    while (again) {
      again = false;
      for (const par of Array.from(t.getElementsByTagNameNS(NS.p, 'par'))) {
        const list = kid(kid(par, 'p:cTn'), 'p:childTnLst');
        if (list && !list.firstElementChild && attr(kid(par, 'p:cTn'), 'nodeType') !== 'tmRoot') {
          par.parentElement?.removeChild(par);
          again = true;
        }
      }
    }
    const bl = kid(t, 'p:bldLst');
    if (bl && !bl.firstElementChild) t.removeChild(bl);
  }
  const effects = timingNodes(root).some((t) => Array.from(t.getElementsByTagNameNS(NS.p, 'cTn')).some((c) => c.getAttribute('presetClass') || c.getAttribute('nodeType') === 'interactiveSeq'));
  const media = timingNodes(root).some((t) => t.getElementsByTagNameNS(NS.p, 'video').length || t.getElementsByTagNameNS(NS.p, 'audio').length);
  if (!effects && !media) removeTiming(root);
}

// ---------------------------------------------------------------- playing

export interface PlayStep {
  /** Plays when the slide appears, without a click. */
  auto: boolean;
  effects: { anim: Anim; at: number; ms: number }[];
}

/** The click steps of a slide, each with its effects' start times (ms from the click). */
export function playSteps(list: readonly Anim[]): PlayStep[] {
  const steps: PlayStep[] = [];
  let subStart = 0;
  let subEnd = 0;
  for (const anim of list) {
    let cur = steps[steps.length - 1];
    if (!cur || anim.start === 'click') {
      cur = { auto: !cur && anim.start !== 'click', effects: [] };
      steps.push(cur);
      subStart = 0;
      subEnd = 0;
    } else if (anim.start === 'after') subStart = subEnd;
    const at = subStart + Math.max(0, anim.delay * 1000);
    const len = anim.effect === 'appear' ? 0 : Math.max(0, anim.duration * 1000);
    cur.effects.push({ anim, at, ms: len });
    subEnd = Math.max(subEnd, at + len);
  }
  return steps;
}

/** For each animated element, the step that first shows it: before it, the element is hidden. */
export function firstStep(steps: readonly PlayStep[]): Map<string, number> {
  const m = new Map<string, number>();
  steps.forEach((s, i) => s.effects.forEach((e) => m.has(e.anim.target) || m.set(e.anim.target, i)));
  return m;
}

/**
 * Keyframes for an entrance. `off` is how far the element must move (px) to be just off the
 * slide on the side it flies in from.
 */
export function effectFrames(anim: Anim, off: { l: number; r: number; t: number; b: number }): Keyframe[] {
  switch (anim.effect) {
    case 'appear':
      return [{ opacity: 0 }, { opacity: 0, offset: 0.999 }, { opacity: 1 }];
    case 'fade':
      return [{ opacity: 0 }, { opacity: 1 }];
    case 'zoom':
      return [
        { opacity: 0, scale: '0' },
        { opacity: 1, scale: '1' },
      ];
    case 'wipe': {
      const from = { l: 'inset(0 100% 0 0)', r: 'inset(0 0 0 100%)', t: 'inset(0 0 100% 0)', b: 'inset(100% 0 0 0)' }[anim.dir];
      return [{ clipPath: from }, { clipPath: 'inset(0 0 0 0)' }];
    }
    case 'fly': {
      const from = { l: `${-off.l}px 0px`, r: `${off.r}px 0px`, t: `0px ${-off.t}px`, b: `0px ${off.b}px` }[anim.dir];
      return [{ translate: from }, { translate: '0px 0px' }];
    }
  }
}
