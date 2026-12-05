/**
 * Canvas zoom and pan for touch screens: pinch to zoom, drag to pan, and lifting the text being
 * typed above the on-screen keyboard. Pure geometry, so it can be tested without a browser.
 *
 * The slide is drawn at the fit scale times `zoom`, centred in the canvas and then shifted by
 * `pan` (screen px). `zoom` 1 with no pan is the plain fitted slide.
 */

export interface Pt {
  x: number;
  y: number;
}
export interface View {
  zoom: number;
  pan: Pt;
}

export const MIN_ZOOM = 1;
export const MAX_ZOOM = 5;
export const FIT_VIEW: View = { zoom: 1, pan: { x: 0, y: 0 } };

const clamp = (v: number, lo: number, hi: number) => Math.min(hi, Math.max(lo, v));
const finite = (v: number, fallback: number) => (Number.isFinite(v) ? v : fallback);

export const isFit = (v: View) => v.zoom === 1 && v.pan.x === 0 && v.pan.y === 0;

/**
 * Keep the zoomed slide covering the canvas: it can be panned until an edge meets the canvas
 * edge, and not further. A slide smaller than the canvas on an axis stays centred on it.
 */
export function clampView(v: View, slide: { w: number; h: number }, canvas: { w: number; h: number }): View {
  const zoom = clamp(finite(v.zoom, 1), MIN_ZOOM, MAX_ZOOM);
  const mx = Math.max(0, (slide.w * zoom - canvas.w) / 2);
  const my = Math.max(0, (slide.h * zoom - canvas.h) / 2);
  // `+ 0` turns -0 into 0, so a view panned back to the middle reads as fitted.
  return { zoom, pan: { x: clamp(finite(v.pan.x, 0), -mx, mx) + 0, y: clamp(finite(v.pan.y, 0), -my, my) + 0 } };
}

/**
 * Zoom by `factor` about the screen point `at` (the point under it stays put). `centre` is the
 * canvas centre, in the same screen coordinates.
 */
export function zoomAbout(v: View, factor: number, at: Pt, centre: Pt): View {
  return moveAbout(v, factor, at, at, centre);
}

/** The content under `from` ends at `to`, scaled by `factor` (one step of a pinch). */
function moveAbout(v: View, factor: number, from: Pt, to: Pt, centre: Pt): View {
  const zoom = clamp(v.zoom * finite(factor, 1), MIN_ZOOM, MAX_ZOOM);
  const k = zoom / v.zoom;
  return {
    zoom,
    pan: {
      x: to.x - centre.x - (from.x - centre.x - v.pan.x) * k,
      y: to.y - centre.y - (from.y - centre.y - v.pan.y) * k,
    },
  };
}

const mid = (a: Pt, b: Pt): Pt => ({ x: (a.x + b.x) / 2, y: (a.y + b.y) / 2 });
const dist = (a: Pt, b: Pt) => Math.hypot(a.x - b.x, a.y - b.y);

/**
 * The view during a two-finger pinch: `start` is the view when the second finger landed, `from`
 * the two fingers then, `to` the two fingers now. The fingers' spread sets the zoom; their
 * midpoint drags the slide. Fingers that start on the same spot only pan.
 */
export function pinchView(start: View, from: [Pt, Pt], to: [Pt, Pt], centre: Pt): View {
  const d0 = dist(from[0], from[1]);
  const d1 = dist(to[0], to[1]);
  const factor = d0 < 1 ? 1 : d1 / d0;
  return moveAbout(start, factor, mid(from[0], from[1]), mid(to[0], to[1]), centre);
}

/**
 * How far (screen px) to lift the canvas so the top of the text being edited sits inside the
 * part of the canvas the keyboard leaves visible. `box` is where the text box is now, with
 * `lift` already applied; `visible` is the visible band of the canvas. Returns the new lift
 * (0 = none): never more than needed, and never so much that the box's top goes above the band.
 */
export function keyboardLift(box: { top: number; bottom: number }, visible: { top: number; bottom: number }, lift: number, margin = 12): number {
  const top = box.top + lift; // where the box would be with no lift
  const bottom = box.bottom + lift;
  const room = visible.bottom - visible.top - 2 * margin;
  if (room <= 0) return lift;
  // Show the first lines of the box: up to 96px of it, or all of it if it is shorter.
  const want = Math.min(bottom - top, 96, room);
  const need = top + want - (visible.bottom - margin);
  if (need <= 0) return 0;
  const most = top - (visible.top + margin);
  return Math.max(0, Math.min(need, most));
}
