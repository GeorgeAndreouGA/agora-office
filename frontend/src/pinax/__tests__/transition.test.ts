import { describe, expect, it } from 'vitest';
import { enterAnimation, readTransition, writeTransition } from '../pptx/transition';

const P = 'http://schemas.openxmlformats.org/presentationml/2006/main';
const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const P14 = 'http://schemas.microsoft.com/office/powerpoint/2010/main';
const sld = (inner: string) =>
  new DOMParser().parseFromString(`<p:sld xmlns:p="${P}" xmlns:mc="${MC}" xmlns:p14="${P14}"><p:cSld/><p:clrMapOvr/>${inner}</p:sld>`, 'application/xml').documentElement;
const names = (root: Element) => Array.from(root.children).map((c) => c.localName);

describe('readTransition', () => {
  it('reads no transition as none', () => {
    expect(readTransition(sld('')).kind).toBe('none');
  });
  it('reads a plain fade with its speed', () => {
    expect(readTransition(sld('<p:transition spd="slow"><p:fade/></p:transition>'))).toEqual({ kind: 'fade', dir: 'r', duration: 1 });
  });
  it('reads the direction as the edge the slide comes from', () => {
    expect(readTransition(sld('<p:transition><p:push dir="u"/></p:transition>'))).toMatchObject({ kind: 'push', dir: 'd', duration: 0.5 });
    // Wipe without a direction is PowerPoint's default, from the right.
    expect(readTransition(sld('<p:transition><p:wipe/></p:transition>')).dir).toBe('r');
  });
  it('reads PowerPoint 2010 wrapping with an exact duration', () => {
    const r = readTransition(
      sld(`<mc:AlternateContent><mc:Choice Requires="p14"><p:transition spd="slow" p14:dur="2000"><p:fade/></p:transition></mc:Choice><mc:Fallback><p:transition spd="slow"><p:fade/></p:transition></mc:Fallback></mc:AlternateContent>`),
    );
    expect(r).toEqual({ kind: 'fade', dir: 'r', duration: 2 });
  });
  it('keeps a transition it cannot edit as other, with its name', () => {
    const r = readTransition(
      sld(`<mc:AlternateContent><mc:Choice Requires="p14"><p:transition p14:dur="3000"><p14:vortex dir="r"/></p:transition></mc:Choice><mc:Fallback><p:transition><p:fade/></p:transition></mc:Fallback></mc:AlternateContent>`),
    );
    expect(r).toMatchObject({ kind: 'other', name: 'vortex', duration: 3 });
  });
  it('ignores a sound and finds the effect', () => {
    expect(readTransition(sld('<p:transition><p:sndAc/><p:cover dir="r"/></p:transition>'))).toMatchObject({ kind: 'cover', dir: 'l' });
  });
});

describe('writeTransition', () => {
  it('adds a transition after the colour mapping and before timing', () => {
    const root = sld('<p:timing/><p:extLst/>');
    writeTransition(root, { kind: 'push', dir: 'd', duration: 1 });
    expect(names(root)).toEqual(['cSld', 'clrMapOvr', 'transition', 'timing', 'extLst']);
    const t = root.children[2];
    expect(t.getAttribute('spd')).toBe('slow');
    expect(t.children[0].localName).toBe('push');
    expect(t.children[0].getAttribute('dir')).toBe('u');
    expect(readTransition(root)).toMatchObject({ kind: 'push', dir: 'd' });
  });
  it('replaces a wrapped 2010 transition and removes one for none', () => {
    const root = sld(`<mc:AlternateContent><mc:Choice Requires="p14"><p:transition><p14:vortex/></p:transition></mc:Choice></mc:AlternateContent><p:timing/>`);
    writeTransition(root, { kind: 'fade', dir: 'r', duration: 0.5 });
    expect(names(root)).toEqual(['cSld', 'clrMapOvr', 'transition', 'timing']);
    expect(root.children[2].getAttribute('spd')).toBe('fast');
    writeTransition(root, { kind: 'none', dir: 'r', duration: 0.5 });
    expect(names(root)).toEqual(['cSld', 'clrMapOvr', 'timing']);
  });
  it('leaves a transition it cannot edit alone', () => {
    const root = sld(`<mc:AlternateContent><mc:Choice Requires="p14"><p:transition><p14:vortex/></p:transition></mc:Choice></mc:AlternateContent>`);
    writeTransition(root, { kind: 'other', dir: 'r', duration: 1, name: 'vortex' });
    expect(names(root)).toContain('AlternateContent');
  });
  it('writes split with its default orientation, and no direction for fade', () => {
    const root = sld('');
    writeTransition(root, { kind: 'split', dir: 'r', duration: 0.75 });
    const fx = root.getElementsByTagNameNS(P, 'split')[0];
    expect(fx.getAttribute('orient')).toBe('vert');
    expect(root.getElementsByTagNameNS(P, 'transition')[0].getAttribute('spd')).toBe('med');
    writeTransition(root, { kind: 'fade', dir: 'l', duration: 0.75 });
    expect(root.getElementsByTagNameNS(P, 'fade')[0].hasAttribute('dir')).toBe(false);
  });
});

describe('enterAnimation', () => {
  it('has no animation for none or cut', () => {
    expect(enterAnimation({ kind: 'none', dir: 'r', duration: 1 })).toBeNull();
    expect(enterAnimation({ kind: 'cut', dir: 'r', duration: 1 })).toBeNull();
  });
  it('slides in from the chosen edge', () => {
    expect(enterAnimation({ kind: 'push', dir: 'r', duration: 1 })![0]).toEqual({ transform: 'translateX(100%)' });
    expect(enterAnimation({ kind: 'cover', dir: 'u', duration: 1 })![0]).toEqual({ transform: 'translateY(-100%)' });
  });
  it('fades the ones it cannot draw', () => {
    expect(enterAnimation({ kind: 'other', dir: 'r', duration: 1, name: 'vortex' })![0]).toEqual({ opacity: 0 });
  });
});
