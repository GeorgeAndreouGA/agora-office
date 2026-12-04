/**
 * Full-screen slideshow. Arrows, space, Page Up/Down and clicks move; Esc leaves. Hidden
 * slides are skipped. Moving forward plays the entering slide's transition (Fade, Push, Wipe,
 * Cover, Split; other transitions fade), unless the viewer asked for reduced motion. Animations
 * are not played (they are kept in the file).
 */
import { useCallback, useEffect, useLayoutEffect, useRef, useState } from 'react';
import type { Slide } from './model';
import { enterAnimation } from './pptx/transition';
import { SlideView, slidePx, type RenderEnv } from './render';

export function Slideshow({ env, slides, start, onClose }: { env: RenderEnv; slides: Slide[]; start: number; onClose(): void }) {
  const shown = slides.map((s, i) => ({ s, i })).filter((x) => !x.s.hidden);
  const first = Math.max(0, shown.findIndex((x) => x.i >= start));
  const [pos, setPos] = useState(first);
  const [scale, setScale] = useState(1);
  const root = useRef<HTMLDivElement>(null);
  const { w, h } = slidePx(env.deck);
  const entered = useRef(false);
  const atEnd = pos >= shown.length;

  const next = useCallback(() => setPos((p) => Math.min(p + 1, shown.length)), [shown.length]);
  const prev = useCallback(() => setPos((p) => Math.max(p - 1, 0)), []);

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
        setPos(0);
      } else if (k === 'End') {
        e.preventDefault();
        setPos(Math.max(0, shown.length - 1));
      }
      e.stopPropagation();
    };
    window.addEventListener('keydown', onKey, { capture: true });
    return () => window.removeEventListener('keydown', onKey, { capture: true });
  }, [atEnd, next, prev, onClose, shown.length]);

  const cur = shown[pos];

  // The slide being left stays underneath while the new one enters.
  const [leaving, setLeaving] = useState<{ slide: Slide; push: string | null; ms: number } | null>(null);
  const lastPos = useRef(pos);
  const layer = useRef<HTMLDivElement>(null);
  const under = useRef<HTMLDivElement>(null);
  const shownRef = useRef(shown);
  shownRef.current = shown;
  const anim = useRef<Animation | null>(null);
  useLayoutEffect(() => {
    const before = lastPos.current;
    lastPos.current = pos;
    anim.current?.finish();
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

  return (
    <div
      ref={root}
      className="px-show"
      tabIndex={-1}
      role="dialog"
      aria-modal="true"
      aria-label={atEnd ? 'End of slide show' : `Slide show, slide ${pos + 1} of ${shown.length}`}
      onClick={() => (atEnd ? onClose() : next())}
      onContextMenu={(e) => {
        e.preventDefault();
        prev();
      }}
    >
      {cur && !atEnd ? (
        <>
          {leaving && (
            <div className="px-show__layer" ref={under} aria-hidden="true">
              <SlideView env={{ ...env, mode: 'show', editingId: null }} slide={leaving.slide} scale={scale} />
            </div>
          )}
          <div className="px-show__layer" ref={layer} data-transition={cur.s.transition.kind}>
            <SlideView env={{ ...env, mode: 'show', editingId: null }} slide={cur.s} scale={scale} />
          </div>
        </>
      ) : (
        <p className="px-show__end">End of slide show. Click or press Esc to exit.</p>
      )}
    </div>
  );
}
