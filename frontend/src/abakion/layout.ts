/**
 * Phone and tablet layout for Abakion.
 *
 * Univer ships two UIs for the same engine: the desktop workbench (ribbon, mouse selection) and a
 * mobile workbench (touch scrolling and pinch zoom on the grid, a formula bar above the keyboard,
 * bottom-sheet action panels). The presets only build the desktop one, so on a touch device the
 * two UI plugins are swapped for their mobile counterparts. Everything else (formula engine,
 * filters, validation...) is shared.
 */
export type SheetLayout = 'desktop' | 'mobile';

/** What the layout choice is made from: a snapshot of the device, so it can be tested. */
export interface DeviceTraits {
  /** The primary pointer is a finger (phones, tablets without a trackpad). */
  coarse: boolean;
  /** Some pointer can hover precisely (a mouse or trackpad is attached). */
  fine: boolean;
  /** Some pointer is a finger, even if it is not the main one (touchscreen laptops). */
  anyCoarse: boolean;
  /** Short and long side of the screen in CSS pixels, so rotating the device changes nothing. */
  screenShort: number;
  /** Width of the window right now. */
  viewportWidth: number;
}

/** Narrower than this, the desktop ribbon cannot fit even with a mouse. */
export const NARROW_VIEWPORT = 600;
/** Tablets up to this short side (iPad Pro 12.9" is 1024) get the touch UI when they have no mouse. */
export const TABLET_SHORT_SIDE = 1100;

export function pickLayout(t: DeviceTraits): SheetLayout {
  if (!Number.isFinite(t.viewportWidth) || !Number.isFinite(t.screenShort)) return 'desktop';
  if (t.viewportWidth > 0 && t.viewportWidth < NARROW_VIEWPORT) return 'mobile';
  // A touch screen with no mouse attached: the desktop grid would select instead of scroll.
  if (t.coarse && !t.fine && t.screenShort > 0 && t.screenShort <= TABLET_SHORT_SIDE) return 'mobile';
  return 'desktop';
}

export function readDeviceTraits(win: Window = window): DeviceTraits {
  const mq = (q: string) => (typeof win.matchMedia === 'function' ? win.matchMedia(q).matches : false);
  const sw = win.screen?.width ?? 0;
  const sh = win.screen?.height ?? 0;
  return {
    coarse: mq('(pointer: coarse)'),
    fine: mq('(any-pointer: fine)'),
    anyCoarse: mq('(any-pointer: coarse)'),
    screenShort: Math.min(sw, sh),
    viewportWidth: win.innerWidth,
  };
}

export function otherLayout(l: SheetLayout): SheetLayout {
  return l === 'mobile' ? 'desktop' : 'mobile';
}

/**
 * Offer the switch only where both layouts make sense: on a device with a touch screen, or in a
 * window too narrow for the ribbon. A desktop with only a mouse never needs the touch layout.
 */
export function canSwitchLayout(t: DeviceTraits): boolean {
  return t.coarse || t.anyCoarse || pickLayout(t) === 'mobile';
}

/** Univer's own "edit this cell" button in the touch layout (English locale). */
export const START_EDITING_BUTTON = 'button[aria-label="Start Editing (Selection into the Editor)"]';

/** The grid is drawn on a canvas Univer marks with data-u-comp="render-canvas". */
export function isGridCanvas(target: EventTarget | null): boolean {
  return !!target && (target as Element).tagName === 'CANVAS' && (target as HTMLElement).dataset?.uComp === 'render-canvas';
}

/**
 * Recognises a double tap: two taps close together in time and place. A tap is a touch that
 * neither moved (a swipe that scrolls) nor lasted long (a press); a second finger (a pinch)
 * cancels everything. A third quick tap starts a new pair instead of counting again.
 */
export class DoubleTapDetector {
  private readonly downs = new Map<number, { x: number; y: number; t: number }>();
  private multi = false;
  private last: { x: number; y: number; t: number } | null = null;
  constructor(
    readonly maxDelay = 350,
    readonly maxDistance = 24,
    readonly maxTapMove = 10,
    readonly maxTapDuration = 300,
  ) {}

  down(id: number, x: number, y: number, t: number) {
    this.downs.set(id, { x, y, t });
    if (this.downs.size > 1) {
      this.multi = true;
      this.last = null;
    }
  }

  /** A finger lifted; true when it completes a double tap. */
  up(id: number, x: number, y: number, t: number): boolean {
    const start = this.downs.get(id);
    this.downs.delete(id);
    if (this.multi) {
      if (!this.downs.size) this.multi = false;
      return false;
    }
    const isTap = !!start && Math.hypot(x - start.x, y - start.y) <= this.maxTapMove && t - start.t <= this.maxTapDuration;
    if (!isTap) {
      this.last = null;
      return false;
    }
    const prev = this.last;
    if (prev && t >= prev.t && t - prev.t <= this.maxDelay && Math.hypot(x - prev.x, y - prev.y) <= this.maxDistance) {
      this.last = null;
      return true;
    }
    this.last = { x, y, t };
    return false;
  }

  cancel(id: number) {
    this.downs.delete(id);
    if (!this.downs.size) this.multi = false;
    this.last = null;
  }
}

type PluginEntry = unknown;

/**
 * Replace the desktop UI plugins in a preset's plugin list with the mobile ones, keeping their
 * configuration. Entries are either a plugin class or a [class, config] pair.
 */
export function toMobilePlugins<T extends { plugins: PluginEntry[] }>(preset: T, swaps: ReadonlyMap<unknown, unknown>): T {
  const plugins = preset.plugins.map((entry) => {
    const [cls, config] = Array.isArray(entry) ? entry : [entry, undefined];
    const swap = swaps.get(cls);
    if (!swap) return entry;
    return config === undefined ? swap : [swap, config];
  });
  return { ...preset, plugins };
}
