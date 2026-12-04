import { afterEach, describe, expect, it, vi } from 'vitest';
import {
  KEYBOARD_MIN_PX,
  SWIPE_MAX_MS,
  SWIPE_MIN_PX,
  TAP_SLOP_PX,
  appHeight,
  canvasMargin,
  fitScale,
  handlePx,
  isTap,
  keyboardInset,
  raisesKeyboard,
  swipeDirection,
  trackViewport,
} from '../mobile';

describe('keyboardInset', () => {
  it('is 0 with no visual viewport, or a broken one', () => {
    expect(keyboardInset(800, null)).toBe(0);
    expect(keyboardInset(800, undefined)).toBe(0);
    expect(keyboardInset(800, { height: 0, offsetTop: 0 })).toBe(0);
    expect(keyboardInset(800, { height: NaN, offsetTop: 0 })).toBe(0);
    expect(keyboardInset(0, { height: 400, offsetTop: 0 })).toBe(0);
    expect(keyboardInset(NaN, { height: 400, offsetTop: 0 })).toBe(0);
  });
  it('measures the keyboard covering the bottom of the screen', () => {
    expect(keyboardInset(844, { height: 508, offsetTop: 0 })).toBe(336);
  });
  it('ignores the browser toolbar sliding away (small changes)', () => {
    expect(keyboardInset(844, { height: 844 - KEYBOARD_MIN_PX + 1, offsetTop: 0 })).toBe(0);
    expect(keyboardInset(844, { height: 844 - KEYBOARD_MIN_PX, offsetTop: 0 })).toBe(KEYBOARD_MIN_PX);
  });
  it('does not count the part scrolled off the top (iOS pans the page up)', () => {
    expect(keyboardInset(844, { height: 508, offsetTop: 200 })).toBe(136);
    // Negative offsets (rubber-band overscroll) are treated as 0.
    expect(keyboardInset(844, { height: 508, offsetTop: -30 })).toBe(336);
  });
  it('is 0 while pinch-zoomed, whatever the sizes say', () => {
    expect(keyboardInset(844, { height: 400, offsetTop: 0, scale: 2 })).toBe(0);
    expect(keyboardInset(844, { height: 508, offsetTop: 0, scale: 1 })).toBe(336);
  });
  it('never goes negative when the visual viewport is taller', () => {
    expect(keyboardInset(500, { height: 700, offsetTop: 0 })).toBe(0);
  });
});

describe('appHeight', () => {
  it('is the full height without a keyboard', () => {
    expect(appHeight(844, { height: 844, offsetTop: 0 })).toBe(844);
    expect(appHeight(844, null)).toBe(844);
  });
  it('is the part above the keyboard', () => {
    expect(appHeight(844, { height: 508, offsetTop: 0 })).toBe(508);
  });
  it('keeps a usable minimum on a tiny screen with a huge keyboard', () => {
    expect(appHeight(400, { height: 60, offsetTop: 0 })).toBe(200);
    // ... but never more than the screen itself.
    expect(appHeight(150, { height: 10, offsetTop: 0 })).toBe(150);
  });
});

describe('raisesKeyboard', () => {
  const make = (html: string) => {
    const host = document.createElement('div');
    host.innerHTML = html;
    return host.firstElementChild as HTMLElement;
  };
  it('is true for text fields', () => {
    expect(raisesKeyboard(make('<input>'))).toBe(true);
    expect(raisesKeyboard(make('<input type="search">'))).toBe(true);
    expect(raisesKeyboard(make('<input type="number">'))).toBe(true);
    expect(raisesKeyboard(make('<textarea></textarea>'))).toBe(true);
    expect(raisesKeyboard(make('<div contenteditable="true"></div>'))).toBe(true);
  });
  it('is false for controls without a keyboard, and for locked fields', () => {
    for (const t of ['checkbox', 'radio', 'button', 'submit', 'file', 'range', 'color', 'hidden', 'image', 'reset']) {
      expect(raisesKeyboard(make(`<input type="${t}">`)), t).toBe(false);
    }
    expect(raisesKeyboard(make('<input readonly>'))).toBe(false);
    expect(raisesKeyboard(make('<input disabled>'))).toBe(false);
    expect(raisesKeyboard(make('<textarea readonly></textarea>'))).toBe(false);
    expect(raisesKeyboard(make('<button>x</button>'))).toBe(false);
    expect(raisesKeyboard(make('<div contenteditable="false"></div>'))).toBe(false);
    expect(raisesKeyboard(null)).toBe(false);
  });
});

describe('swipeDirection', () => {
  it('reads a left swipe as next and a right swipe as previous', () => {
    expect(swipeDirection(-120, 10, 200)).toBe('next');
    expect(swipeDirection(120, -10, 200)).toBe('prev');
  });
  it('needs a long enough move', () => {
    expect(swipeDirection(-(SWIPE_MIN_PX - 1), 0, 100)).toBeNull();
    expect(swipeDirection(-SWIPE_MIN_PX, 0, 100)).toBe('next');
  });
  it('ignores mostly vertical moves', () => {
    expect(swipeDirection(-80, 60, 100)).toBeNull();
    expect(swipeDirection(-90, 60, 100)).toBe('next');
  });
  it('ignores slow drags and nonsense input', () => {
    expect(swipeDirection(-200, 0, SWIPE_MAX_MS + 1)).toBeNull();
    expect(swipeDirection(-200, 0, SWIPE_MAX_MS)).toBe('next');
    expect(swipeDirection(-200, 0, -1)).toBeNull();
    expect(swipeDirection(NaN, 0, 100)).toBeNull();
    expect(swipeDirection(-200, Infinity, 100)).toBeNull();
  });
});

describe('isTap', () => {
  it('accepts a still, quick touch', () => {
    expect(isTap(0, 0, 80)).toBe(true);
    expect(isTap(TAP_SLOP_PX, 0, 80)).toBe(true);
  });
  it('rejects a drag, a long press, and bad input', () => {
    expect(isTap(TAP_SLOP_PX, 1, 80)).toBe(false);
    expect(isTap(0, 0, 501)).toBe(false);
    expect(isTap(0, 0, 900, 1000)).toBe(true);
    expect(isTap(0, 0, -5)).toBe(false);
    expect(isTap(NaN, 0, 10)).toBe(false);
  });
});

describe('fitScale and canvasMargin', () => {
  it('keeps the desktop margin of 48px', () => {
    expect(canvasMargin(1200)).toBe(48);
    expect(fitScale(1008, 588, 960, 540)).toBeCloseTo(1, 5);
  });
  it('uses thinner margins on tablets and phones', () => {
    expect(canvasMargin(700)).toBe(24);
    expect(canvasMargin(390)).toBe(12);
    expect(fitScale(390, 600, 960, 540)).toBeCloseTo(378 / 960, 5);
  });
  it('clamps to a usable range and survives empty boxes and slides', () => {
    expect(fitScale(10, 10, 960, 540)).toBe(0.1);
    expect(fitScale(10000, 10000, 960, 540)).toBe(2.5);
    expect(fitScale(800, 600, 0, 540)).toBe(1);
    expect(fitScale(800, 600, NaN, 540)).toBe(1);
  });
  it('makes handles finger-sized on touch screens', () => {
    expect(handlePx(true)).toBeGreaterThanOrEqual(20);
    expect(handlePx(false)).toBe(9);
  });
});

describe('trackViewport', () => {
  afterEach(() => vi.useRealTimers());

  function fakeWindow(innerHeight: number, vv: { height: number; offsetTop: number; scale: number } | null) {
    const listeners = new Map<string, Set<() => void>>();
    const vvTarget = vv && Object.assign(new EventTarget(), vv);
    const win = {
      document,
      innerHeight,
      scrollY: 0,
      visualViewport: vvTarget,
      requestAnimationFrame: (cb: () => void) => setTimeout(cb, 0) as unknown as number,
      cancelAnimationFrame: (id: number) => clearTimeout(id),
      setTimeout: (cb: () => void, ms: number) => setTimeout(cb, ms),
      scrollTo: vi.fn(),
      addEventListener: (t: string, cb: () => void) => {
        if (!listeners.has(t)) listeners.set(t, new Set());
        listeners.get(t)!.add(cb);
      },
      removeEventListener: (t: string, cb: () => void) => listeners.get(t)?.delete(cb),
    };
    return { win: win as unknown as Window, vv: vvTarget, listeners };
  }

  it('sets the app height and keyboard state, and follows the keyboard', () => {
    vi.useFakeTimers();
    const { win, vv } = fakeWindow(844, { height: 844, offsetTop: 0, scale: 1 });
    const root = document.documentElement;
    const stop = trackViewport(win);
    expect(root.style.getPropertyValue('--app-height')).toBe('844px');
    expect(root.style.getPropertyValue('--kb-inset')).toBe('0px');
    expect(root.hasAttribute('data-keyboard')).toBe(false);

    // The keyboard opens.
    Object.assign(vv!, { height: 500 });
    vv!.dispatchEvent(new Event('resize'));
    vi.runAllTimers();
    expect(root.style.getPropertyValue('--app-height')).toBe('500px');
    expect(root.style.getPropertyValue('--kb-inset')).toBe('344px');
    expect(root.getAttribute('data-keyboard')).toBe('open');

    // And closes.
    Object.assign(vv!, { height: 844 });
    vv!.dispatchEvent(new Event('resize'));
    vi.runAllTimers();
    expect(root.style.getPropertyValue('--app-height')).toBe('844px');
    expect(root.hasAttribute('data-keyboard')).toBe(false);

    stop();
    expect(root.style.getPropertyValue('--app-height')).toBe('');
    expect(root.hasAttribute('data-keyboard')).toBe(false);
  });

  it('batches a burst of viewport events into one update', () => {
    vi.useFakeTimers();
    const { win, vv } = fakeWindow(800, { height: 800, offsetTop: 0, scale: 1 });
    const stop = trackViewport(win);
    const spy = vi.spyOn(document.documentElement.style, 'setProperty');
    for (let i = 0; i < 10; i++) vv!.dispatchEvent(new Event('resize'));
    vi.runAllTimers();
    expect(spy.mock.calls.filter((c) => c[0] === '--app-height')).toHaveLength(1);
    spy.mockRestore();
    stop();
  });

  it('works in browsers without visualViewport', () => {
    const { win } = fakeWindow(700, null);
    const stop = trackViewport(win);
    expect(document.documentElement.style.getPropertyValue('--app-height')).toBe('700px');
    stop();
  });

  it('puts a page iOS scrolled up back to the top while the keyboard is open', () => {
    vi.useFakeTimers();
    const { win } = fakeWindow(844, { height: 500, offsetTop: 0, scale: 1 });
    (win as unknown as { scrollY: number }).scrollY = 120;
    const stop = trackViewport(win);
    expect(win.scrollTo).toHaveBeenCalledWith(0, 0);
    stop();
  });
});
