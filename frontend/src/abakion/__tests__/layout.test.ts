import { describe, expect, it } from 'vitest';
import {
  canSwitchLayout,
  DoubleTapDetector,
  isGridCanvas,
  NARROW_VIEWPORT,
  otherLayout,
  pickLayout,
  readDeviceTraits,
  TABLET_SHORT_SIDE,
  toMobilePlugins,
  type DeviceTraits,
} from '../layout';

const desktop: DeviceTraits = { coarse: false, fine: true, anyCoarse: false, screenShort: 1080, viewportWidth: 1440 };
const phone: DeviceTraits = { coarse: true, fine: false, anyCoarse: true, screenShort: 390, viewportWidth: 390 };

describe('pickLayout', () => {
  it('keeps the desktop ribbon on a desktop with a mouse', () => {
    expect(pickLayout(desktop)).toBe('desktop');
  });

  it('uses the touch layout on a phone, upright or on its side', () => {
    expect(pickLayout(phone)).toBe('mobile');
    expect(pickLayout({ ...phone, viewportWidth: 844 })).toBe('mobile');
  });

  it('uses the touch layout on a tablet without a mouse, at any width', () => {
    expect(pickLayout({ ...phone, screenShort: 834, viewportWidth: 1194 })).toBe('mobile');
    expect(pickLayout({ ...phone, screenShort: 1024, viewportWidth: 1366 })).toBe('mobile');
  });

  it('keeps the ribbon on a tablet with a trackpad attached', () => {
    expect(pickLayout({ ...phone, fine: true, screenShort: 834, viewportWidth: 1194 })).toBe('desktop');
  });

  it('keeps the ribbon on a large touch screen', () => {
    expect(pickLayout({ ...phone, screenShort: TABLET_SHORT_SIDE + 1, viewportWidth: 1920 })).toBe('desktop');
  });

  it('switches to the touch layout in a window too narrow for the ribbon, even with a mouse', () => {
    expect(pickLayout({ ...desktop, viewportWidth: NARROW_VIEWPORT - 1 })).toBe('mobile');
    expect(pickLayout({ ...desktop, viewportWidth: NARROW_VIEWPORT })).toBe('desktop');
  });

  it('falls back to desktop when the sizes are unknown or nonsense', () => {
    expect(pickLayout({ ...phone, screenShort: 0, viewportWidth: 0 })).toBe('desktop');
    expect(pickLayout({ ...phone, viewportWidth: Number.NaN })).toBe('desktop');
    expect(pickLayout({ ...phone, screenShort: Number.POSITIVE_INFINITY })).toBe('desktop');
  });
});

describe('canSwitchLayout / otherLayout', () => {
  it('never offers the touch layout to a mouse-only desktop', () => {
    expect(canSwitchLayout(desktop)).toBe(false);
  });

  it('offers it on touch screens, touchscreen laptops and narrow windows', () => {
    expect(canSwitchLayout(phone)).toBe(true);
    expect(canSwitchLayout({ ...desktop, anyCoarse: true })).toBe(true);
    expect(canSwitchLayout({ ...desktop, viewportWidth: 400 })).toBe(true);
  });

  it('flips between the two layouts', () => {
    expect(otherLayout('mobile')).toBe('desktop');
    expect(otherLayout('desktop')).toBe('mobile');
  });
});

describe('readDeviceTraits', () => {
  it('reads the media queries and the screen', () => {
    const matches = new Set(['(pointer: coarse)', '(any-pointer: coarse)']);
    const win = {
      matchMedia: (q: string) => ({ matches: matches.has(q) }),
      screen: { width: 844, height: 390 },
      innerWidth: 844,
    } as unknown as Window;
    expect(readDeviceTraits(win)).toEqual({ coarse: true, fine: false, anyCoarse: true, screenShort: 390, viewportWidth: 844 });
  });

  it('survives a browser without matchMedia or screen', () => {
    const win = { innerWidth: 320 } as unknown as Window;
    const t = readDeviceTraits(win);
    expect(t).toEqual({ coarse: false, fine: false, anyCoarse: false, screenShort: 0, viewportWidth: 320 });
    expect(pickLayout(t)).toBe('mobile');
  });
});

describe('toMobilePlugins', () => {
  class DesktopUI {}
  class MobileUI {}
  class DesktopSheets {}
  class MobileSheets {}
  class Formula {}
  const swaps = new Map<unknown, unknown>([
    [DesktopUI, MobileUI],
    [DesktopSheets, MobileSheets],
  ]);

  it('swaps the UI plugins and keeps their configuration', () => {
    const uiConfig = { container: 'x', header: true };
    const preset = { plugins: [Formula, [DesktopUI, uiConfig], [DesktopSheets, { footer: false }]] };
    const out = toMobilePlugins(preset, swaps);
    expect(out.plugins).toEqual([Formula, [MobileUI, uiConfig], [MobileSheets, { footer: false }]]);
    expect((out.plugins[1] as unknown[])[1]).toBe(uiConfig);
  });

  it('swaps a plugin given without configuration', () => {
    expect(toMobilePlugins({ plugins: [DesktopUI] }, swaps).plugins).toEqual([MobileUI]);
  });

  it('leaves everything else alone and does not change the input', () => {
    const plugins = [Formula, [Formula, { a: 1 }], [DesktopUI, { b: 2 }]];
    const preset = { plugins, extra: 'kept' };
    const out = toMobilePlugins(preset, swaps);
    expect(out.extra).toBe('kept');
    expect(out.plugins[0]).toBe(Formula);
    expect(out.plugins[1]).toBe(plugins[1]);
    expect(plugins[2]).toEqual([DesktopUI, { b: 2 }]);
  });

  it('copes with an empty preset', () => {
    expect(toMobilePlugins({ plugins: [] }, swaps).plugins).toEqual([]);
  });
});

describe('isGridCanvas', () => {
  it('recognises only the grid canvas Univer draws on', () => {
    const grid = document.createElement('canvas');
    grid.dataset.uComp = 'render-canvas';
    expect(isGridCanvas(grid)).toBe(true);
    expect(isGridCanvas(document.createElement('canvas'))).toBe(false);
    const div = document.createElement('div');
    div.dataset.uComp = 'render-canvas';
    expect(isGridCanvas(div)).toBe(false);
    expect(isGridCanvas(null)).toBe(false);
  });
});

describe('DoubleTapDetector', () => {
  const tap = (d: DoubleTapDetector, x: number, y: number, t: number, id = 1, hold = 50) => {
    d.down(id, x, y, t);
    return d.up(id, x, y, t + hold);
  };

  it('sees two quick taps in one place as a double tap', () => {
    const d = new DoubleTapDetector();
    expect(tap(d, 100, 100, 0)).toBe(false);
    expect(tap(d, 104, 98, 200)).toBe(true);
  });

  it('does not count a third tap as another double tap', () => {
    const d = new DoubleTapDetector();
    tap(d, 100, 100, 0);
    expect(tap(d, 100, 100, 150)).toBe(true);
    expect(tap(d, 100, 100, 300)).toBe(false);
    expect(tap(d, 100, 100, 450)).toBe(true);
  });

  it('ignores taps too slow or too far apart', () => {
    const d = new DoubleTapDetector();
    tap(d, 100, 100, 0);
    expect(tap(d, 100, 100, 1000)).toBe(false);
    expect(tap(d, 200, 100, 1100)).toBe(false);
  });

  it('does not count a swipe that ends near a tap', () => {
    const d = new DoubleTapDetector();
    d.down(1, 100, 400, 0);
    expect(d.up(1, 100, 100, 150)).toBe(false);
    expect(tap(d, 100, 100, 250)).toBe(false);
  });

  it('does not count a long press', () => {
    const d = new DoubleTapDetector();
    tap(d, 100, 100, 0);
    expect(tap(d, 100, 100, 100, 1, 600)).toBe(false);
  });

  it('ignores a pinch, until every finger has lifted', () => {
    const d = new DoubleTapDetector();
    tap(d, 100, 100, 0);
    d.down(1, 100, 100, 100);
    d.down(2, 200, 200, 110);
    expect(d.up(1, 100, 100, 150)).toBe(false);
    expect(d.up(2, 200, 200, 160)).toBe(false);
    expect(tap(d, 100, 100, 200)).toBe(false);
    expect(tap(d, 100, 100, 300)).toBe(true);
  });

  it('forgets everything after a cancelled touch', () => {
    const d = new DoubleTapDetector();
    tap(d, 100, 100, 0);
    d.down(1, 100, 100, 100);
    d.cancel(1);
    expect(tap(d, 100, 100, 200)).toBe(false);
  });

  it('ignores a lift with no matching touch, and clocks that run backwards', () => {
    const d = new DoubleTapDetector();
    expect(d.up(9, 100, 100, 0)).toBe(false);
    tap(d, 100, 100, 500);
    expect(tap(d, 100, 100, 400)).toBe(false);
  });
});
