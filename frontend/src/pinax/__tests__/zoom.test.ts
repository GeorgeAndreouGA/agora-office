import { describe, expect, it } from 'vitest';
import { FIT_VIEW, MAX_ZOOM, clampView, isFit, keyboardLift, pinchView, zoomAbout, type View } from '../zoom';

const C = { x: 200, y: 300 }; // canvas centre
const slide = { w: 360, h: 202.5 }; // the fitted slide
const canvas = { w: 400, h: 600 };

describe('pinchView', () => {
  it('spreading the fingers zooms by their spread', () => {
    const v = pinchView(FIT_VIEW, [{ x: 150, y: 300 }, { x: 250, y: 300 }], [{ x: 100, y: 300 }, { x: 300, y: 300 }], C);
    expect(v.zoom).toBeCloseTo(2);
    expect(v.pan.x).toBeCloseTo(0);
    expect(v.pan.y).toBeCloseTo(0);
  });

  it('keeps the content under the fingers under the fingers', () => {
    // Pinch about a point right of centre: that point must stay where it is.
    const from: [{ x: number; y: number }, { x: number; y: number }] = [{ x: 280, y: 300 }, { x: 320, y: 300 }];
    const to: typeof from = [{ x: 260, y: 300 }, { x: 340, y: 300 }];
    const v = pinchView(FIT_VIEW, from, to, C);
    // Screen x of content at slide offset u: C.x + pan + u*zoom. Content under 300 was u = 100.
    expect(C.x + v.pan.x + 100 * v.zoom).toBeCloseTo(300);
  });

  it('moving both fingers together pans without zooming', () => {
    const start: View = { zoom: 2, pan: { x: 10, y: 0 } };
    const v = pinchView(start, [{ x: 100, y: 100 }, { x: 200, y: 100 }], [{ x: 130, y: 80 }, { x: 230, y: 80 }], C);
    expect(v.zoom).toBe(2);
    expect(v.pan).toEqual({ x: 40, y: -20 });
  });

  it('fingers that start on the same spot only pan (no division by zero)', () => {
    const v = pinchView(FIT_VIEW, [{ x: 100, y: 100 }, { x: 100, y: 100 }], [{ x: 50, y: 100 }, { x: 150, y: 100 }], C);
    expect(v.zoom).toBe(1);
    expect(Number.isFinite(v.pan.x)).toBe(true);
  });

  it('never zooms out past the fitted slide or in past the maximum', () => {
    const out = pinchView(FIT_VIEW, [{ x: 0, y: 0 }, { x: 200, y: 0 }], [{ x: 90, y: 0 }, { x: 110, y: 0 }], C);
    expect(out.zoom).toBe(1);
    const inn = pinchView(FIT_VIEW, [{ x: 199, y: 0 }, { x: 201, y: 0 }], [{ x: 0, y: 0 }, { x: 400, y: 0 }], C);
    expect(inn.zoom).toBe(MAX_ZOOM);
  });
});

describe('clampView', () => {
  it('a fitted slide cannot be panned', () => {
    expect(clampView({ zoom: 1, pan: { x: 80, y: -50 } }, slide, canvas)).toEqual(FIT_VIEW);
  });

  it('a zoomed slide pans until its edge meets the canvas edge', () => {
    // 2x: 720 x 405 in a 400 x 600 canvas: 160px of slack each side across, none down.
    expect(clampView({ zoom: 2, pan: { x: 500, y: 100 } }, slide, canvas)).toEqual({ zoom: 2, pan: { x: 160, y: 0 } });
    expect(clampView({ zoom: 2, pan: { x: -500, y: 0 } }, slide, canvas).pan.x).toBe(-160);
  });

  it('repairs a broken view (NaN, out-of-range zoom)', () => {
    expect(clampView({ zoom: Number.NaN, pan: { x: Number.NaN, y: 3 } }, slide, canvas)).toEqual(FIT_VIEW);
    expect(clampView({ zoom: 99, pan: { x: 0, y: 0 } }, slide, canvas).zoom).toBe(MAX_ZOOM);
    expect(clampView({ zoom: 0.2, pan: { x: 0, y: 0 } }, slide, canvas).zoom).toBe(1);
  });

  it('a canvas of size zero (not laid out yet) keeps the zoom and allows panning within the slide', () => {
    const v = clampView({ zoom: 2, pan: { x: 1000, y: 0 } }, slide, { w: 0, h: 0 });
    expect(v.zoom).toBe(2);
    expect(v.pan.x).toBe(360);
  });

  it('a view clamped back to the middle reads as fitted', () => {
    expect(isFit(clampView({ zoom: 1, pan: { x: -0.5, y: -0 } }, slide, canvas))).toBe(true);
  });
});

describe('zoomAbout', () => {
  it('keeps the point under the wheel still', () => {
    const v = zoomAbout(FIT_VIEW, 1.5, { x: 300, y: 200 }, C);
    // Content at offset (100, -100) was under the pointer.
    expect(C.x + v.pan.x + 100 * v.zoom).toBeCloseTo(300);
    expect(C.y + v.pan.y - 100 * v.zoom).toBeCloseTo(200);
  });

  it('ignores a non-finite factor', () => {
    expect(zoomAbout(FIT_VIEW, Number.POSITIVE_INFINITY, { x: 0, y: 0 }, C).zoom).toBe(1);
  });
});

describe('keyboardLift', () => {
  const visible = { top: 100, bottom: 400 }; // the keyboard covers everything below 400

  it('does nothing when the text box is already in view', () => {
    expect(keyboardLift({ top: 150, bottom: 200 }, visible, 0)).toBe(0);
  });

  it('lifts a box hidden by the keyboard just enough to show its first lines', () => {
    const lift = keyboardLift({ top: 500, bottom: 540 }, visible, 0);
    expect(lift).toBe(500 + 40 - (400 - 12));
    // Applied: the box now ends at the edge of the visible band (less the margin).
    expect(540 - lift).toBe(388);
  });

  it('shows only the top of a tall box, and never pushes its top out of the band', () => {
    const lift = keyboardLift({ top: 380, bottom: 1000 }, visible, 0);
    expect(lift).toBe(380 + 96 - 388);
    const most = keyboardLift({ top: 900, bottom: 2000 }, { top: 100, bottom: 150 }, 0);
    expect(900 - most).toBeGreaterThanOrEqual(112);
  });

  it('is stable: measuring again with the lift applied gives the same lift', () => {
    const lift = keyboardLift({ top: 500, bottom: 540 }, visible, 0);
    expect(keyboardLift({ top: 500 - lift, bottom: 540 - lift }, visible, lift)).toBe(lift);
  });

  it('drops the lift when the keyboard closes', () => {
    expect(keyboardLift({ top: 300, bottom: 340 }, { top: 100, bottom: 800 }, 200)).toBe(0);
  });

  it('keeps the current lift when there is no room at all (keyboard over the whole canvas)', () => {
    expect(keyboardLift({ top: 300, bottom: 340 }, { top: 100, bottom: 110 }, 25)).toBe(25);
  });
});
