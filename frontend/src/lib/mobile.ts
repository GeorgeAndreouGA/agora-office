/**
 * Phones and tablets: when the compact layout applies, how much of the screen the on-screen
 * keyboard covers, and touch gestures. The decisions are pure functions so they can be tested
 * without a device; the hooks and listeners below only feed them numbers.
 */
import { useSyncExternalStore } from 'react';

/**
 * The compact layout: narrow screens (phones, small tablets in portrait), and short ones held
 * sideways by touch (a phone in landscape is wide but has no room for a tall header).
 */
export const COMPACT_QUERY = '(max-width: 760px), (max-height: 500px) and (pointer: coarse)';

/** True on devices whose main pointer is a finger (no hover, coarse aim). */
export const TOUCH_QUERY = '(hover: none) and (pointer: coarse)';

function mediaStore(query: string) {
  const mq = () => (typeof window !== 'undefined' && typeof window.matchMedia === 'function' ? window.matchMedia(query) : null);
  return {
    subscribe(cb: () => void) {
      const m = mq();
      if (!m) return () => undefined;
      m.addEventListener?.('change', cb);
      return () => m.removeEventListener?.('change', cb);
    },
    get: () => mq()?.matches ?? false,
  };
}

const compactStore = mediaStore(COMPACT_QUERY);
const touchStore = mediaStore(TOUCH_QUERY);

/** Whether the compact (phone) layout applies now; re-renders when it changes. */
export function useCompact(): boolean {
  return useSyncExternalStore(compactStore.subscribe, compactStore.get, () => false);
}

/** Whether the device is driven by touch; re-renders when it changes. */
export function useTouch(): boolean {
  return useSyncExternalStore(touchStore.subscribe, touchStore.get, () => false);
}

// ---------------------------------------------------------------- the on-screen keyboard

/**
 * Below this many pixels a shrinking visual viewport is the browser's own toolbar sliding
 * away or a pinch zoom settling, not a keyboard.
 */
export const KEYBOARD_MIN_PX = 120;

export interface ViewportBox {
  /** The visual viewport: what the user can see right now. */
  height: number;
  offsetTop: number;
  /** Zoom of the visual viewport (1 when not pinch-zoomed). */
  scale?: number;
}

/**
 * How many CSS pixels at the bottom of the layout viewport the on-screen keyboard hides.
 * 0 when no keyboard is showing, or while the page is pinch-zoomed (then the visual viewport
 * is small because of the zoom, not because of a keyboard).
 */
export function keyboardInset(layoutHeight: number, vv: ViewportBox | null | undefined): number {
  if (!vv || !(layoutHeight > 0) || !(vv.height > 0)) return 0;
  if (vv.scale !== undefined && Math.abs(vv.scale - 1) > 0.01) return 0;
  const hidden = layoutHeight - vv.height - Math.max(0, vv.offsetTop);
  return hidden >= KEYBOARD_MIN_PX ? Math.round(hidden) : 0;
}

/**
 * Height the app should take: the part of the screen left above the keyboard, so toolbars and
 * the text being typed stay visible (iOS Safari lays the keyboard over the page instead of
 * resizing it). Never below a usable minimum.
 */
export function appHeight(layoutHeight: number, vv: ViewportBox | null | undefined, min = 200): number {
  const h = layoutHeight - keyboardInset(layoutHeight, vv);
  return Math.max(Math.min(min, layoutHeight), Math.round(h));
}

/** Text fields that raise the on-screen keyboard. */
export function raisesKeyboard(el: Element | null): boolean {
  if (!el || !(el instanceof HTMLElement)) return false;
  if (el.isContentEditable || el.getAttribute('contenteditable') === 'true') return true;
  if (el instanceof HTMLTextAreaElement) return !el.readOnly && !el.disabled;
  if (el instanceof HTMLInputElement) {
    if (el.readOnly || el.disabled) return false;
    return !/^(button|checkbox|color|file|hidden|image|radio|range|reset|submit)$/i.test(el.type);
  }
  return false;
}

/**
 * Keeps `--app-height` and `--kb-inset` on <html> in step with the visual viewport, marks
 * `data-keyboard="open"` while the keyboard is up, and scrolls a focused text field back into
 * view once the keyboard has opened. Returns a function that undoes it all.
 */
export function trackViewport(win: Window = window): () => void {
  const doc = win.document;
  const root = doc.documentElement;
  const vv = win.visualViewport ?? null;
  let raf = 0;
  const apply = () => {
    raf = 0;
    const layout = win.innerHeight;
    const box = vv ? { height: vv.height, offsetTop: vv.offsetTop, scale: vv.scale } : null;
    const inset = keyboardInset(layout, box);
    root.style.setProperty('--app-height', `${appHeight(layout, box)}px`);
    root.style.setProperty('--kb-inset', `${inset}px`);
    if (inset > 0) root.setAttribute('data-keyboard', 'open');
    else root.removeAttribute('data-keyboard');
    // iOS scrolls the whole page up when a low field is focused; with the app resized to the
    // visible part, put the page back so the header is not stranded off screen.
    if (inset > 0 && (win.scrollY || doc.scrollingElement?.scrollTop)) win.scrollTo(0, 0);
    if (inset > 0) revealFocused();
  };
  const schedule = () => {
    if (!raf) raf = win.requestAnimationFrame(apply);
  };
  const revealFocused = () => {
    const el = doc.activeElement;
    if (!raisesKeyboard(el)) return;
    (el as HTMLElement).scrollIntoView?.({ block: 'nearest', inline: 'nearest' });
  };
  const onFocus = (e: FocusEvent) => {
    if (raisesKeyboard(e.target as Element)) win.setTimeout(schedule, 300);
  };
  apply();
  vv?.addEventListener('resize', schedule);
  vv?.addEventListener('scroll', schedule);
  win.addEventListener('resize', schedule);
  win.addEventListener('orientationchange', schedule);
  doc.addEventListener('focusin', onFocus);
  return () => {
    if (raf) win.cancelAnimationFrame(raf);
    vv?.removeEventListener('resize', schedule);
    vv?.removeEventListener('scroll', schedule);
    win.removeEventListener('resize', schedule);
    win.removeEventListener('orientationchange', schedule);
    doc.removeEventListener('focusin', onFocus);
    root.style.removeProperty('--app-height');
    root.style.removeProperty('--kb-inset');
    root.removeAttribute('data-keyboard');
  };
}

// ---------------------------------------------------------------- gestures

export const SWIPE_MIN_PX = 50;
export const SWIPE_MAX_MS = 800;

/**
 * A horizontal swipe in the slideshow: finger moving left goes to the next slide, right goes
 * back. Mostly-vertical moves, short moves and slow drags are not swipes.
 */
export function swipeDirection(dx: number, dy: number, ms: number): 'next' | 'prev' | null {
  if (![dx, dy, ms].every(Number.isFinite) || ms < 0 || ms > SWIPE_MAX_MS) return null;
  if (Math.abs(dx) < SWIPE_MIN_PX || Math.abs(dx) < Math.abs(dy) * 1.5) return null;
  return dx < 0 ? 'next' : 'prev';
}

/** Movement (CSS px) under which a touch counts as a tap rather than a drag. */
export const TAP_SLOP_PX = 10;

/** Whether a pointer that went down and up counts as a tap. */
export function isTap(dx: number, dy: number, ms: number, maxMs = 500): boolean {
  return Number.isFinite(dx) && Number.isFinite(dy) && ms >= 0 && ms <= maxMs && Math.hypot(dx, dy) <= TAP_SLOP_PX;
}

/**
 * Margin around the slide on the Pinax canvas: generous on a desktop, thin on a phone so the
 * slide uses the width it has.
 */
export function canvasMargin(width: number): number {
  return width < 520 ? 12 : width < 900 ? 24 : 48;
}

/** Scale that fits a slide into the canvas with the margin, clamped to a usable range. */
export function fitScale(boxW: number, boxH: number, slideW: number, slideH: number): number {
  if (!(slideW > 0) || !(slideH > 0)) return 1;
  const m = canvasMargin(boxW);
  const s = Math.min((boxW - m) / slideW, (boxH - m) / slideH);
  if (!Number.isFinite(s)) return 0.1;
  return Math.max(0.1, Math.min(s, 2.5));
}

/** Size in screen pixels of a resize handle: finger-sized on touch screens. */
export function handlePx(touch: boolean): number {
  return touch ? 22 : 9;
}
