import { describe, expect, it } from 'vitest';
import { EFFECTS, effectFrames, firstStep, newAnim, placeTiming, playSteps, pruneTiming, readTiming, timingXml, type Anim, type BuildKind } from '../pptx/animation';

const P = 'http://schemas.openxmlformats.org/presentationml/2006/main';
const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const sld = (inner: string) =>
  new DOMParser().parseFromString(`<p:sld xmlns:p="${P}" xmlns:mc="${MC}"><p:cSld/><p:clrMapOvr/>${inner}</p:sld>`, 'application/xml').documentElement;
// Shapes 4, 5 and 6 are the elements e4, e5 and e6.
const elementOf = (spid: string) => (['4', '5', '6'].includes(spid) ? `e${spid}` : null);
const spidOf = (id: string) => (['e4', 'e5', 'e6'].includes(id) ? id.slice(1) : null);
const buildOf = (): BuildKind => 'text';
const withNs = (xml: string) => xml.replace('<p:timing>', `<p:timing xmlns:p="${P}">`);
const roundTrip = (list: Anim[]) => readTiming(sld(timingXml(list, spidOf, buildOf)), elementOf);
const anim = (target: string, effect: Anim['effect'], start: Anim['start'] = 'click', extra: Partial<Anim> = {}): Anim => ({ ...newAnim(target, effect), start, ...extra });
const names = (root: Element) => Array.from(root.children).map((c) => c.localName);

describe('timingXml and readTiming', () => {
  it('writes nothing for no effects, or effects on elements that are gone', () => {
    expect(timingXml([], spidOf, buildOf)).toBe('');
    expect(timingXml([anim('gone', 'fade')], spidOf, buildOf)).toBe('');
    expect(readTiming(sld(''), elementOf)).toEqual({ list: [], editable: true });
  });
  for (const { effect } of EFFECTS) {
    it(`round-trips ${effect}`, () => {
      const list = [anim('e4', effect, 'click', { dir: 'l', duration: effect === 'appear' ? 0 : 1.5, delay: 0.25 })];
      const back = roundTrip(list);
      expect(back.editable).toBe(true);
      expect(back.list).toEqual([{ ...list[0], dir: effect === 'fly' || effect === 'wipe' ? 'l' : 'b' }]);
    });
  }
  it('round-trips every direction of Fly In and Wipe', () => {
    for (const dir of ['l', 'r', 't', 'b'] as const) {
      expect(roundTrip([anim('e4', 'fly', 'click', { dir })]).list[0].dir).toBe(dir);
      expect(roundTrip([anim('e4', 'wipe', 'click', { dir })]).list[0].dir).toBe(dir);
    }
  });
  it('writes wipe filters and fly paths as PowerPoint does', () => {
    expect(timingXml([anim('e4', 'wipe', 'click', { dir: 't' })], spidOf, buildOf)).toContain('filter="wipe(down)"');
    expect(timingXml([anim('e4', 'wipe', 'click', { dir: 'l' })], spidOf, buildOf)).toContain('filter="wipe(right)"');
    const fly = timingXml([anim('e4', 'fly', 'click', { dir: 'l' })], spidOf, buildOf);
    expect(fly).toContain('presetID="2" presetClass="entr" presetSubtype="8"');
    expect(fly).toContain('<p:strVal val="0-#ppt_w/2"/>');
    expect(timingXml([anim('e4', 'zoom')], spidOf, buildOf)).toContain('presetSubtype="16"');
  });
  it('keeps the order and how each effect starts', () => {
    const list = [anim('e4', 'fade'), anim('e5', 'fly', 'after'), anim('e6', 'wipe', 'with'), anim('e4', 'zoom', 'click')];
    const back = roundTrip(list);
    expect(back.list.map((a) => [a.target, a.effect, a.start])).toEqual([
      ['e4', 'fade', 'click'],
      ['e5', 'fly', 'after'],
      ['e6', 'wipe', 'with'],
      ['e4', 'zoom', 'click'],
    ]);
  });
  it('starts a first effect that is not on click with the slide', () => {
    const xml = timingXml([anim('e4', 'fade', 'after'), anim('e5', 'fade', 'click')], spidOf, buildOf);
    expect(xml.match(/evt="onBegin"/g)).toHaveLength(1);
    expect(roundTrip([anim('e4', 'fade', 'with')]).list[0].start).toBe('with');
  });
  it('gives every time node its own id', () => {
    const xml = timingXml([anim('e4', 'zoom'), anim('e5', 'fly', 'with'), anim('e6', 'appear', 'after')], spidOf, buildOf);
    const ids = [...xml.matchAll(/<p:cTn id="(\d+)"/g)].map((m) => m[1]);
    expect(new Set(ids).size).toBe(ids.length);
  });
  it('lists builds by kind, with a new group id for each effect on the same shape', () => {
    const kinds: Record<string, BuildKind> = { e4: 'text', e5: 'graphic', e6: 'other' };
    const xml = timingXml([anim('e4', 'fade'), anim('e5', 'fade'), anim('e6', 'fade'), anim('e4', 'wipe')], spidOf, (id) => kinds[id]);
    expect(xml).toContain('<p:bldP spid="4" grpId="0"/>');
    expect(xml).toContain('<p:bldP spid="4" grpId="1"/>');
    expect(xml).toContain('<p:bldGraphic spid="5" grpId="0"><p:bldAsOne/></p:bldGraphic>');
    expect(xml).not.toContain('spid="6" grpId');
    expect(timingXml([anim('e4', 'fade')], spidOf, () => 'shape')).toContain('animBg="1"');
    expect(timingXml([anim('e6', 'fade')], spidOf, () => 'other')).not.toContain('bldLst');
  });
  it('parses as XML', () => {
    const xml = withNs(timingXml([anim('e4', 'fly'), anim('e5', 'zoom', 'after')], spidOf, buildOf));
    expect(new DOMParser().parseFromString(xml, 'application/xml').getElementsByTagName('parsererror')).toHaveLength(0);
  });
});

describe('readTiming: what Pinax does not edit', () => {
  const wrap = (fx: string, extra = '') =>
    sld(
      `<p:timing><p:tnLst><p:par><p:cTn id="1" nodeType="tmRoot"><p:childTnLst><p:seq><p:cTn id="2" nodeType="mainSeq"><p:childTnLst><p:par><p:cTn id="3"><p:childTnLst><p:par><p:cTn id="4"><p:childTnLst>${fx}</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:seq>${extra}</p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>`,
    );
  const effect = (attrs: string, body = '<p:set><p:cBhvr><p:cTn id="9" dur="1"/><p:tgtEl><p:spTgt spid="4"/></p:tgtEl></p:cBhvr></p:set>') =>
    `<p:par><p:cTn id="5" ${attrs} nodeType="clickEffect"><p:childTnLst>${body}</p:childTnLst></p:cTn></p:par>`;
  it('reads a plain entrance as editable', () => {
    expect(readTiming(wrap(effect('presetID="1" presetClass="entr"')), elementOf)).toEqual({ list: [{ target: 'e4', effect: 'appear', dir: 'b', duration: 0, start: 'click', delay: 0 }], editable: true });
  });
  it('keeps emphasis and exit effects', () => {
    expect(readTiming(wrap(effect('presetID="26" presetClass="emph"')), elementOf).editable).toBe(false);
    expect(readTiming(wrap(effect('presetID="10" presetClass="exit"')), elementOf).editable).toBe(false);
  });
  it('keeps an entrance it does not know, but still plays it as a fade', () => {
    const r = readTiming(wrap(effect('presetID="37" presetClass="entr"', '<p:animEffect><p:cBhvr><p:cTn id="9" dur="700"/><p:tgtEl><p:spTgt spid="4"/></p:tgtEl></p:cBhvr></p:animEffect>')), elementOf);
    expect(r.editable).toBe(false);
    expect(r.list[0]).toMatchObject({ effect: 'fade', duration: 0.7 });
  });
  it('keeps a diagonal fly in', () => {
    expect(readTiming(wrap(effect('presetID="2" presetClass="entr" presetSubtype="12"')), elementOf).editable).toBe(false);
  });
  it('keeps effects by paragraph, on a shape inside a group, and on a missing shape', () => {
    const para = '<p:set><p:cBhvr><p:cTn id="9" dur="1"/><p:tgtEl><p:spTgt spid="4"><p:txEl><p:pRg st="0" end="0"/></p:txEl></p:spTgt></p:tgtEl></p:cBhvr></p:set>';
    expect(readTiming(wrap(effect('presetID="10" presetClass="entr"', para)), elementOf).editable).toBe(false);
    expect(readTiming(wrap(effect('presetID="10" presetClass="entr"').replace('spid="4"', 'spid="99"')), elementOf).editable).toBe(false);
  });
  it('keeps triggers and repeats', () => {
    expect(readTiming(wrap(effect('presetID="1" presetClass="entr"'), '<p:seq><p:cTn id="20" nodeType="interactiveSeq"/></p:seq>'), elementOf).editable).toBe(false);
    expect(readTiming(wrap(effect('presetID="1" presetClass="entr" repeatCount="3000"')), elementOf).editable).toBe(false);
  });
  it('keeps timing written for PowerPoint 2010 only', () => {
    const r = readTiming(sld(`<mc:AlternateContent><mc:Choice Requires="p14"><p:timing/></mc:Choice><mc:Fallback><p:timing/></mc:Fallback></mc:AlternateContent>`), elementOf);
    expect(r.editable).toBe(false);
  });
  it('keeps a build by paragraph', () => {
    const r = readTiming(sld(timingXml([anim('e4', 'fade')], spidOf, buildOf).replace('<p:bldP spid="4" grpId="0"/>', '<p:bldP spid="4" grpId="0" build="p"/>')), elementOf);
    expect(r.editable).toBe(false);
  });
});

describe('placeTiming and pruneTiming', () => {
  const timingEl = (xml: string) => new DOMParser().parseFromString(withNs(xml), 'application/xml').documentElement;
  it('puts the timing after the transition and before extLst, replacing the old one', () => {
    const root = sld('<p:transition/><p:timing/><p:extLst/>');
    placeTiming(root, root.ownerDocument.importNode(timingEl(timingXml([anim('e4', 'fade')], spidOf, buildOf)), true) as Element);
    expect(names(root)).toEqual(['cSld', 'clrMapOvr', 'transition', 'timing', 'extLst']);
    placeTiming(root, null);
    expect(names(root)).toEqual(['cSld', 'clrMapOvr', 'transition', 'extLst']);
  });
  it('removes PowerPoint 2010 timing with its wrapper', () => {
    const root = sld(`<mc:AlternateContent><mc:Choice Requires="p14"><p:timing/></mc:Choice></mc:AlternateContent>`);
    placeTiming(root, null);
    expect(names(root)).toEqual(['cSld', 'clrMapOvr']);
  });
  it('drops the effects of shapes that are gone, and empty groups with them', () => {
    const root = sld(timingXml([anim('e4', 'fade'), anim('e5', 'fly', 'after'), anim('e6', 'wipe')], spidOf, buildOf));
    pruneTiming(root, new Set(['4', '6']));
    const r = readTiming(root, elementOf);
    expect(r.list.map((a) => a.target)).toEqual(['e4', 'e6']);
    expect(root.innerHTML ?? '').not.toContain('spid="5"');
    pruneTiming(root, new Set(['4']));
    // The second click group is gone, not left empty.
    const main = root.getElementsByTagNameNS(P, 'seq')[0];
    expect(main.getElementsByTagNameNS(P, 'cTn')[0].getElementsByTagNameNS(P, 'childTnLst')[0].children).toHaveLength(1);
  });
  it('removes the timing when no effect is left', () => {
    const root = sld(timingXml([anim('e4', 'fade')], spidOf, buildOf));
    pruneTiming(root, new Set(['2']));
    expect(names(root)).toEqual(['cSld', 'clrMapOvr']);
  });
  it('leaves timing alone when every shape is there', () => {
    const xml = timingXml([anim('e4', 'fade'), anim('e5', 'zoom')], spidOf, buildOf);
    const root = sld(xml);
    const before = new XMLSerializer().serializeToString(root);
    pruneTiming(root, new Set(['4', '5', '6']));
    expect(new XMLSerializer().serializeToString(root)).toBe(before);
  });
  it('drops a trigger sequence whose trigger shape is gone', () => {
    const root = sld(
      `<p:timing><p:tnLst><p:par><p:cTn id="1" nodeType="tmRoot"><p:childTnLst><p:seq><p:cTn id="2" nodeType="interactiveSeq"><p:stCondLst><p:cond evt="onClick"><p:tgtEl><p:spTgt spid="9"/></p:tgtEl></p:cond></p:stCondLst><p:childTnLst><p:par><p:cTn id="3" presetClass="entr"><p:childTnLst/></p:cTn></p:par></p:childTnLst></p:cTn></p:seq></p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>`,
    );
    pruneTiming(root, new Set(['4']));
    expect(names(root)).toEqual(['cSld', 'clrMapOvr']);
  });
});

describe('playSteps', () => {
  it('groups effects by click and times With and After Previous', () => {
    const steps = playSteps([
      anim('a', 'fade', 'click', { duration: 1 }),
      anim('b', 'fade', 'with', { duration: 0.5, delay: 0.25 }),
      anim('c', 'fly', 'after', { duration: 0.5 }),
      anim('d', 'appear', 'after'),
      anim('e', 'zoom', 'click'),
    ]);
    expect(steps).toHaveLength(2);
    expect(steps[0].auto).toBe(false);
    expect(steps[0].effects.map((e) => [e.anim.target, e.at, e.ms])).toEqual([
      ['a', 0, 1000],
      ['b', 250, 500],
      ['c', 1000, 500],
      ['d', 1500, 0],
    ]);
    expect(steps[1].effects[0].at).toBe(0);
  });
  it('plays leading effects with the slide', () => {
    const steps = playSteps([anim('a', 'fade', 'after'), anim('b', 'fade', 'click')]);
    expect(steps.map((s) => s.auto)).toEqual([true, false]);
  });
  it('shows each element from its first entrance', () => {
    const f = firstStep(playSteps([anim('a', 'fade'), anim('b', 'fade'), anim('a', 'zoom')]));
    expect([...f]).toEqual([
      ['a', 0],
      ['b', 1],
    ]);
  });
  it('treats negative delays and durations as zero', () => {
    const [s] = playSteps([anim('a', 'fade', 'click', { delay: -1, duration: -2 })]);
    expect(s.effects[0]).toMatchObject({ at: 0, ms: 0 });
  });
});

describe('effectFrames', () => {
  const off = { l: 100, r: 200, t: 30, b: 40 };
  it('flies in from just off the slide', () => {
    expect(effectFrames(anim('a', 'fly', 'click', { dir: 'l' }), off)[0]).toEqual({ translate: '-100px 0px' });
    expect(effectFrames(anim('a', 'fly', 'click', { dir: 'r' }), off)[0]).toEqual({ translate: '200px 0px' });
    expect(effectFrames(anim('a', 'fly', 'click', { dir: 't' }), off)[0]).toEqual({ translate: '0px -30px' });
    expect(effectFrames(anim('a', 'fly', 'click', { dir: 'b' }), off)[0]).toEqual({ translate: '0px 40px' });
  });
  it('wipes from the chosen edge', () => {
    expect(effectFrames(anim('a', 'wipe', 'click', { dir: 'l' }), off)[0]).toEqual({ clipPath: 'inset(0 100% 0 0)' });
    expect(effectFrames(anim('a', 'wipe', 'click', { dir: 'b' }), off)[0]).toEqual({ clipPath: 'inset(100% 0 0 0)' });
  });
  it('fades, zooms and appears', () => {
    expect(effectFrames(anim('a', 'fade'), off)).toEqual([{ opacity: 0 }, { opacity: 1 }]);
    expect(effectFrames(anim('a', 'zoom'), off)[0]).toMatchObject({ scale: '0' });
    expect(effectFrames(anim('a', 'appear'), off).at(-1)).toEqual({ opacity: 1 });
  });
});
