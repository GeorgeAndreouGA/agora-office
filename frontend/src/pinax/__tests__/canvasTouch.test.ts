/**
 * The editing canvas under touch: tap to select, tap again to type, drag to move, two fingers to
 * zoom, and the edge cases between them (a second finger during a move, a mouse, a long press).
 */
import { act, createElement, useState } from 'react';
import { createRoot, type Root } from 'react-dom/client';
import { afterEach, beforeAll, beforeEach, describe, expect, it } from 'vitest';
import { Canvas, type Editing } from '../Canvas';
import { MediaStore } from '../media';
import type { Deck, ShapeEl, Slide } from '../model';
import { newTextBox } from '../ops';
import { blankDeckBytes } from '../pptx/blank';
import { openDeck } from '../pptx/read';
import type { RenderEnv } from '../render';

(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true;

beforeAll(() => {
  if (!('ResizeObserver' in window)) {
    (window as unknown as { ResizeObserver: unknown }).ResizeObserver = class {
      observe() {}
      disconnect() {}
    };
  }
  if (!('PointerEvent' in window)) {
    class PE extends MouseEvent {
      pointerId: number;
      pointerType: string;
      constructor(type: string, init: PointerEventInit = {}) {
        super(type, init);
        this.pointerId = init.pointerId ?? 1;
        this.pointerType = init.pointerType ?? 'mouse';
      }
    }
    (window as unknown as { PointerEvent: unknown }).PointerEvent = PE;
  }
});

let deck: Deck;
let start: Slide;
let env: RenderEnv;
let host: HTMLDivElement;
let root: Root;
/** What the canvas last reported, read by the tests. */
let state: { slide: Slide; selection: Set<string>; editing: Editing | null; undoSteps: Set<string> };

beforeEach(() => {
  const opened = openDeck(blankDeckBytes());
  deck = opened.deck;
  const s0 = opened.state.slides[0];
  const box = newTextBox(deck, s0, { x: 914400, y: 914400, w: 2743200, h: 914400, rot: 0, flipH: false, flipV: false }) as ShapeEl;
  expect(box).toBeTruthy();
  start = { ...s0, elements: [box] };
  env = { deck, media: new MediaStore(deck.pkg), fonts: { css: () => 'serif', face: () => null, dispose() {} }, mode: 'edit' };
  host = document.createElement('div');
  document.body.appendChild(host);
  root = createRoot(host);
  state = { slide: start, selection: new Set(), editing: null, undoSteps: new Set() };
  function Harness() {
    const [slide, setSlide] = useState(start);
    const [selection, setSelection] = useState<Set<string>>(new Set());
    const [editing, setEditing] = useState<Editing | null>(null);
    state.slide = slide;
    state.selection = selection;
    state.editing = editing;
    return createElement(Canvas, {
      env,
      slide,
      selection,
      setSelection,
      editing,
      setEditing,
      onSlide: (next: Slide, group?: string) => {
        if (group) state.undoSteps.add(group);
        setSlide(next);
      },
      textApiRef: { current: null },
      onTextSelection: () => undefined,
    });
  }
  act(() => root.render(createElement(Harness)));
});

afterEach(() => {
  act(() => root.unmount());
  host.remove();
});

const elId = () => start.elements[0].id;
const shapeNode = () => host.querySelector(`[data-top="${elId()}"]`) as HTMLElement;
const canvas = () => host.querySelector('.px-canvas') as HTMLElement;

let t = 1000;
function fire(target: EventTarget, type: string, id: number, x: number, y: number, pointerType = 'touch', more: PointerEventInit = {}) {
  t += 50;
  const ev = new PointerEvent(type, { bubbles: true, cancelable: true, pointerId: id, pointerType, clientX: x, clientY: y, button: 0, ...more });
  act(() => {
    target.dispatchEvent(ev);
  });
}
const down = (target: EventTarget, id: number, x: number, y: number, kind = 'touch') => fire(target, 'pointerdown', id, x, y, kind);
const move = (id: number, x: number, y: number, kind = 'touch') => fire(window, 'pointermove', id, x, y, kind);
const up = (id: number, x: number, y: number, kind = 'touch') => fire(window, 'pointerup', id, x, y, kind);
const tap = (target: EventTarget, id: number, x = 50, y = 50, kind = 'touch') => {
  down(target, id, x, y, kind);
  up(id, x, y, kind);
};
const fitButton = () => host.querySelector('.px-fit') as HTMLButtonElement | null;
const xOf = () => state.slide.elements[0].xfrm.x;

describe('Canvas on a touch screen', () => {
  it('the first tap selects, a second tap on the same object opens its text', () => {
    tap(shapeNode(), 1);
    expect([...state.selection]).toEqual([elId()]);
    expect(state.editing).toBeNull();
    tap(shapeNode(), 2);
    expect(state.editing).toEqual({ elId: elId() });
  });

  it('a mouse click on the selected object does not open it (the mouse double-clicks)', () => {
    tap(shapeNode(), 1, 50, 50, 'mouse');
    tap(shapeNode(), 1, 50, 50, 'mouse');
    expect(state.editing).toBeNull();
    expect(state.selection.has(elId())).toBe(true);
  });

  it('dragging the selected object moves it and does not open it', () => {
    tap(shapeNode(), 1);
    const x0 = xOf();
    down(shapeNode(), 2, 50, 50);
    move(2, 90, 50);
    up(2, 90, 50);
    expect(state.editing).toBeNull();
    // Scale is the minimum fit (an unsized canvas), so 40 screen px is a long way on the slide.
    expect(xOf()).toBeGreaterThan(x0);
    expect(state.undoSteps.size).toBe(1);
  });

  it('a tap on the empty canvas clears the selection', () => {
    tap(shapeNode(), 1);
    tap(canvas(), 2);
    expect(state.selection.size).toBe(0);
  });

  it('two fingers zoom the slide; Fit puts it back', () => {
    expect(fitButton()).toBeNull();
    down(canvas(), 1, 100, 100);
    down(canvas(), 2, 200, 100);
    move(2, 300, 100);
    up(1, 0, 0);
    up(2, 300, 100);
    expect(fitButton()?.textContent).toContain('200%');
    expect(state.slide).toBe(start); // nothing on the slide changed
    act(() => fitButton()!.click());
    expect(fitButton()).toBeNull();
  });

  it('a second finger landing before the first moved anything pinches instead of moving', () => {
    const x0 = xOf();
    down(shapeNode(), 1, 100, 100);
    down(canvas(), 2, 200, 100);
    move(2, 300, 100);
    move(1, 90, 100);
    up(1, 90, 100);
    up(2, 300, 100);
    expect(xOf()).toBe(x0);
    expect(fitButton()).not.toBeNull();
  });

  it('a second finger after the first has started moving an object is ignored', () => {
    down(shapeNode(), 1, 100, 100);
    move(1, 140, 100);
    const moved = xOf();
    down(canvas(), 2, 300, 300);
    move(2, 400, 400);
    up(2, 400, 400);
    up(1, 140, 100);
    expect(fitButton()).toBeNull();
    expect(xOf()).toBe(moved);
  });

  it('a third finger does nothing', () => {
    down(canvas(), 1, 100, 100);
    down(canvas(), 2, 200, 100);
    down(shapeNode(), 3, 50, 50);
    expect(state.selection.size).toBe(0);
    up(1, 0, 0);
    up(2, 0, 0);
    up(3, 0, 0);
  });

  it('a cancelled touch (the browser took over) does not open the text', () => {
    tap(shapeNode(), 1);
    down(shapeNode(), 2, 50, 50);
    fire(window, 'pointercancel', 2, 50, 50);
    expect(state.editing).toBeNull();
  });

  it('Ctrl + wheel (a trackpad pinch) zooms', () => {
    act(() => {
      canvas().dispatchEvent(new WheelEvent('wheel', { bubbles: true, cancelable: true, ctrlKey: true, deltaY: -100, clientX: 10, clientY: 10 }));
    });
    expect(fitButton()).not.toBeNull();
  });

  it('a plain wheel does not zoom', () => {
    act(() => {
      canvas().dispatchEvent(new WheelEvent('wheel', { bubbles: true, cancelable: true, deltaY: -100 }));
    });
    expect(fitButton()).toBeNull();
  });

  it('a finger tapping a handle (they cover a small object) opens the object instead of resizing it', () => {
    tap(shapeNode(), 1);
    const w0 = state.slide.elements[0].xfrm.w;
    const handle = () => host.querySelector('.px-handle--se') as HTMLElement;
    down(handle(), 2, 50, 50);
    move(2, 52, 51); // jitter under the threshold
    up(2, 52, 51);
    expect(state.slide.elements[0].xfrm.w).toBe(w0);
    expect(state.editing).toEqual({ elId: elId() });
  });

  it('a finger dragging a handle resizes, and does not open the object', () => {
    tap(shapeNode(), 1);
    const w0 = state.slide.elements[0].xfrm.w;
    down(host.querySelector('.px-handle--se')!, 2, 50, 50);
    move(2, 80, 50);
    up(2, 80, 50);
    expect(state.slide.elements[0].xfrm.w).toBeGreaterThan(w0);
    expect(state.editing).toBeNull();
  });
});
