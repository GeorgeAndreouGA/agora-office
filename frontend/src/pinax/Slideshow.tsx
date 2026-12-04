/**
 * Full-screen slideshow. Arrows, space, Page Up/Down and clicks move; Esc leaves. Hidden
 * slides are skipped. Moving forward plays the entering slide's transition (Fade, Push, Wipe,
 * Cover, Split; other transitions fade), unless the viewer asked for reduced motion. Entrance
 * animations play click by click (With Previous and After Previous effects join the click before
 * them); going back shows the previous slide fully built, as PowerPoint does.
 */
import { useCallback, useEffect, useLayoutEffect, useMemo, useRef, useState } from 'react';
import { swipeDirection } from '../lib/mobile';
import type { Slide } from './model';
import { effectFrames, firstStep, playSteps, type PlayStep } from './pptx/animation';
import { enterAnimation } from './pptx/transition';

/** The click steps of a slide, for the elements it still has. */
function stepsOf(slide: Slide | undefined): PlayStep[] {
  if (!slide) return [];
  const ids = new Set(slide.elements.map((e) => e.id));
  return playSteps(slide.animations.filter((a) => ids.has(a.target)));
}
const autoSteps = (steps: PlayStep[]) => (steps[0]?.auto ? 1 : 0);
import { SlideView, slidePx, type RenderEnv } from './render';

export function Slideshow({ env, slides, start, onClose }: { env: RenderEnv; slides: Slide[]; start: number; onClose(): void }) {
  const shown = slides.map((s, i) => ({ s, i })).filter((x) => !x.s.hidden);
  const first = Math.max(0, shown.findIndex((x) => x.i >= start));
  // Where the show is: the slide, how many of its click steps have played, and whether the last
  // one should play now (false when it was reached by going back).
  const [at, setAt] = useState(() => ({ pos: first, step: autoSteps(stepsOf(shown[first]?.s)), play: true }));
  const pos = at.pos;
  const [scale, setScale] = useState(1);
  const root = useRef<HTMLDivElement>(null);
  const { w, h } = slidePx(env.deck);
  const entered = useRef(false);
  const atEnd = pos >= shown.length;

  const shownRef = useRef(shown);
  shownRef.current = shown;
  const goSlide = useCallback((p: number, built: boolean) => {
    const list = shownRef.current;
    const q = Math.max(0, Math.min(p, list.length));
    const steps = stepsOf(list[q]?.s);
    setAt({ pos: q, step: built ? steps.length : autoSteps(steps), play: !built });
  }, []);
  const next = useCallback(() => {
    const steps = stepsOf(shownRef.current[at.pos]?.s);
    if (at.step < steps.length) setAt({ ...at, step: at.step + 1, play: true });
    else goSlide(at.pos + 1, false);
  }, [at, goSlide]);
  const prev = useCallback(() => {
    const steps = stepsOf(shownRef.current[at.pos]?.s);
    if (at.pos < shownRef.current.length && at.step > autoSteps(steps)) setAt({ ...at, step: at.step - 1, play: false });
    else if (at.pos > 0) goSlide(at.pos - 1, true);
  }, [at, goSlide]);

  useLayoutEffect(() => {
    const fit = () => setScale(Math.min(window.innerWidth / w, window.innerHeight / h));
    fit();
    window.addEventListener('resize', fit);
    return () => window.removeEventListener('resize', fit);
  }, [w, h]);

  useEffect(() => {
    const el = root.current;
    el?.focus();
    el?.requestFullscreen?.()
      .then(() => {
        entered.current = true;
      })
      .catch(() => undefined);
    const onFs = () => {
      if (entered.current && !document.fullscreenElement) onClose();
    };
    document.addEventListener('fullscreenchange', onFs);
    return () => {
      document.removeEventListener('fullscreenchange', onFs);
      if (document.fullscreenElement) void document.exitFullscreen().catch(() => undefined);
    };
  }, [onClose]);

  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      const k = e.key;
      if (k === 'Escape') {
        e.preventDefault();
        onClose();
      } else if (['ArrowRight', 'ArrowDown', 'PageDown', ' ', 'Enter', 'n', 'N'].includes(k)) {
        e.preventDefault();
        if (atEnd) onClose();
        else next();
      } else if (['ArrowLeft', 'ArrowUp', 'PageUp', 'Backspace', 'p', 'P'].includes(k)) {
        e.preventDefault();
        prev();
      } else if (k === 'Home') {
        e.preventDefault();
        goSlide(0, false);
      } else if (k === 'End') {
        e.preventDefault();
        goSlide(Math.max(0, shown.length - 1), true);
      }
      e.stopPropagation();
    };
    window.addEventListener('keydown', onKey, { capture: true });
    return () => window.removeEventListener('keydown', onKey, { capture: true });
  }, [atEnd, next, prev, onClose, shown.length, goSlide]);

  const cur = shown[pos];
  const swipe = useRef<{ x: number; y: number; t: number } | null>(null);
  const swiped = useRef(false);

  // The slide being left stays underneath while the new one enters.
  const [leaving, setLeaving] = useState<{ slide: Slide; push: string | null; ms: number } | null>(null);
  const lastPos = useRef(pos);
  const layer = useRef<HTMLDivElement>(null);
  const under = useRef<HTMLDivElement>(null);
  const anim = useRef<Animation | null>(null);
  useLayoutEffect(() => {
    const before = lastPos.current;
    lastPos.current = pos;
    anim.current?.finish();
    transitionMs.current = 0;
    const list = shownRef.current;
    const entering = list[pos]?.s;
    if (pos !== before + 1 || !entering) return;
    const t = entering.transition;
    const frames = enterAnimation(t);
    const reduced = typeof window.matchMedia === 'function' && window.matchMedia('(prefers-reduced-motion: reduce)').matches;
    if (!frames || reduced || !layer.current?.animate) return;
    const ms = Math.max(100, t.duration * 1000);
    const push = t.kind === 'push' ? { l: 'translateX(100%)', r: 'translateX(-100%)', u: 'translateY(100%)', d: 'translateY(-100%)' }[t.dir] : null;
    const prevSlide = list[before]?.s;
    if (prevSlide) setLeaving({ slide: prevSlide, push, ms });
    transitionMs.current = ms;
    const a = layer.current.animate(frames, { duration: ms, easing: 'ease-out' });
    a.onfinish = () => setLeaving(null);
    a.oncancel = () => setLeaving(null);
    anim.current = a;
  }, [pos]);
  // Push also moves the old slide out.
  useLayoutEffect(() => {
    if (leaving?.push && under.current?.animate) {
      under.current.animate([{ transform: 'none' }, { transform: leaving.push }], { duration: leaving.ms, easing: 'ease-out', fill: 'forwards' });
    }
  }, [leaving]);
  useEffect(() => () => anim.current?.cancel(), []);

  // Animations: elements whose entrance has not played yet are hidden; the step just reached plays.
  const transitionMs = useRef(0);
  const steps = useMemo(() => stepsOf(cur?.s), [cur?.s]);
  const firsts = useMemo(() => firstStep(steps), [steps]);
  const hiddenCss = [...firsts]
    .filter(([, i]) => i >= at.step)
    .map(([id]) => `.px-show__layer--cur [data-top="${CSS.escape(id)}"]{visibility:hidden}`)
    .join('');
  const running = useRef<Animation[]>([]);
  useLayoutEffect(() => {
    for (const a of running.current) a.finish();
    running.current = [];
    const step = at.play && at.step > 0 ? steps[at.step - 1] : undefined;
    const box = layer.current?.querySelector('.px-slide');
    if (!step || !box) return;
    const reduced = typeof window.matchMedia === 'function' && window.matchMedia('(prefers-reduced-motion: reduce)').matches;
    if (reduced) return;
    // Effects that start with the slide wait for its transition.
    const wait = step.auto ? transitionMs.current : 0;
    const frame = box.getBoundingClientRect();
    for (const fx of step.effects) {
      const node = box.querySelector<HTMLElement>(`[data-top="${CSS.escape(fx.anim.target)}"]`);
      if (!node?.animate) continue;
      const r = node.getBoundingClientRect();
      const off = { l: r.right - frame.left, r: frame.right - r.left, t: r.bottom - frame.top, b: frame.bottom - r.top };
      running.current.push(node.animate(effectFrames(fx.anim, off), { duration: Math.max(1, fx.ms), delay: wait + fx.at, fill: 'backwards', easing: 'ease-out' }));
    }
  }, [at, steps]);
  useEffect(() => () => running.current.forEach((a) => a.cancel()), []);

  return (
    <div
      ref={root}
      className="px-show"
      tabIndex={-1}
      role="dialog"
      aria-modal="true"
      aria-label={atEnd ? 'End of slide show' : `Slide show, slide ${pos + 1} of ${shown.length}`}
      onPointerDown={(e) => {
        if (e.pointerType === 'mouse') return;
        swipe.current = { x: e.clientX, y: e.clientY, t: e.timeStamp };
      }}
      onPointerUp={(e) => {
        const s = swipe.current;
        swipe.current = null;
        if (!s) return;
        // A swipe left goes on, a swipe right goes back; the click that follows is ignored.
        const dir = swipeDirection(e.clientX - s.x, e.clientY - s.y, e.timeStamp - s.t);
        if (!dir) return;
        swiped.current = true;
        if (dir === 'prev') prev();
        else if (atEnd) onClose();
        else next();
      }}
      onPointerCancel={() => {
        swipe.current = null;
      }}
      onClick={() => {
        if (swiped.current) {
          swiped.current = false;
          return;
        }
        if (atEnd) onClose();
        else next();
      }}
      onContextMenu={(e) => {
        e.preventDefault();
        prev();
      }}
    >
      <button
        type="button"
        className="px-show__close"
        aria-label="End the slide show"
        title="End the slide show (Esc)"
        onPointerDown={(e) => e.stopPropagation()}
        onPointerUp={(e) => e.stopPropagation()}
        onClick={(e) => {
          e.stopPropagation();
          onClose();
        }}
      >
        ✕
      </button>
      {cur && !atEnd ? (
        <>
          {leaving && (
            <div className="px-show__layer" ref={under} aria-hidden="true">
              <SlideView env={{ ...env, mode: 'show', editingId: null }} slide={leaving.slide} scale={scale} />
            </div>
          )}
          <div className="px-show__layer px-show__layer--cur" ref={layer} data-transition={cur.s.transition.kind} data-step={at.step} data-steps={steps.length}>
            {hiddenCss && <style>{hiddenCss}</style>}
            <SlideView env={{ ...env, mode: 'show', editingId: null }} slide={cur.s} scale={scale} />
          </div>
        </>
      ) : (
        <p className="px-show__end">End of slide show. Click, tap or press Esc to exit.</p>
      )}
    </div>
  );
}
