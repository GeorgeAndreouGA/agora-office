import { describe, expect, it } from 'vitest';
import { readValidations, validationXml, validationsFromResources, VALIDATION_RESOURCE, withValidationsXml, type ValidationRule } from '../validation';

const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const sheet = (dvs: string) => new DOMParser().parseFromString(`<worksheet xmlns="${NS}"><sheetData/><dataValidations>${dvs}</dataValidations></worksheet>`, 'application/xml');
const read = (dv: string) => readValidations(sheet(dv), 's1');
const A1 = { startRow: 0, startColumn: 0, endRow: 0, endColumn: 0 };

describe('readValidations', () => {
  it('returns nothing for a sheet without validations', () => {
    const doc = new DOMParser().parseFromString(`<worksheet xmlns="${NS}"><sheetData/></worksheet>`, 'application/xml');
    expect(readValidations(doc, 's')).toEqual({ rules: [], kept: [] });
  });

  it('reads an explicit list, un-doubling quotes', () => {
    const { rules } = read('<dataValidation type="list" allowBlank="1" sqref="A1:A9"><formula1>"Fig,Say ""hi"",Olive"</formula1></dataValidation>');
    expect(rules[0]).toMatchObject({ type: 'list', formula1: 'Fig,Say "hi",Olive', allowBlank: true, xlsxAllowBlank: true });
    expect(rules[0].ranges).toEqual([{ startRow: 0, startColumn: 0, endRow: 8, endColumn: 0 }]);
  });

  it('reads a range or name list as a formula', () => {
    expect(read('<dataValidation type="list" sqref="B2"><formula1>$J$2:$J$4</formula1></dataValidation>').rules[0].formula1).toBe('=$J$2:$J$4');
    expect(read('<dataValidation type="list" sqref="B2"><formula1>Fruits</formula1></dataValidation>').rules[0].formula1).toBe('=Fruits');
  });

  it('keeps every area of a multi-area sqref, and skips a rule with no readable area', () => {
    const { rules } = read('<dataValidation type="whole" sqref="A1:A2 C3 bogus"><formula1>1</formula1><formula2>2</formula2></dataValidation><dataValidation type="whole" sqref="!!"><formula1>1</formula1></dataValidation>');
    expect(rules).toHaveLength(1);
    expect(rules[0].ranges).toHaveLength(2);
  });

  it('defaults the operator to between and only keeps formula2 for between/notBetween', () => {
    expect(read('<dataValidation type="whole" sqref="A1"><formula1>1</formula1><formula2>9</formula2></dataValidation>').rules[0]).toMatchObject({ operator: 'between', formula1: '1', formula2: '9' });
    const gt = read('<dataValidation type="decimal" operator="greaterThan" sqref="A1"><formula1>1.5</formula1><formula2>9</formula2></dataValidation>').rules[0];
    expect(gt.operator).toBe('greaterThan');
    expect(gt.formula2).toBeUndefined();
    expect(read('<dataValidation type="whole" operator="sideways" sqref="A1"><formula1>1</formula1><formula2>2</formula2></dataValidation>').rules[0].operator).toBe('between');
  });

  it('turns non-numeric limits into formulas and date serials into ISO dates', () => {
    expect(read('<dataValidation type="whole" operator="greaterThan" sqref="A1"><formula1>Qty_Min</formula1></dataValidation>').rules[0].formula1).toBe('=Qty_Min');
    expect(read('<dataValidation type="date" operator="greaterThan" sqref="A1"><formula1>45292</formula1></dataValidation>').rules[0].formula1).toBe('2024-01-01');
    expect(read('<dataValidation type="date" operator="greaterThan" sqref="A1"><formula1>TODAY()</formula1></dataValidation>').rules[0].formula1).toBe('=TODAY()');
    // Out-of-range serials are left as numbers rather than invented dates.
    expect(read('<dataValidation type="date" operator="greaterThan" sqref="A1"><formula1>-5</formula1></dataValidation>').rules[0].formula1).toBe('-5');
  });

  it('reads custom formulas, messages, styles and the hidden-arrow flag', () => {
    const { rules } = read(
      '<dataValidation type="custom" errorStyle="warning" showErrorMessage="1" showInputMessage="1" error="Nope" errorTitle="T" prompt="P" promptTitle="PT" sqref="A1"><formula1>ISNUMBER(A1)</formula1></dataValidation>' +
        '<dataValidation type="list" showDropDown="1" sqref="B1"><formula1>"a,b"</formula1></dataValidation>' +
        '<dataValidation type="whole" errorStyle="information" sqref="C1"><formula1>1</formula1><formula2>2</formula2></dataValidation>',
    );
    expect(rules[0]).toMatchObject({ type: 'custom', formula1: '=ISNUMBER(A1)', errorStyle: 2, showErrorMessage: true, showInputMessage: true, error: 'Nope', errorTitle: 'T', prompt: 'P', promptTitle: 'PT' });
    expect(rules[0].operator).toBeUndefined();
    expect(rules[1]).toMatchObject({ showDropDown: false, renderMode: 0 });
    expect(rules[2].errorStyle).toBe(0);
  });

  it('always lets the editor ignore blanks, remembering the file setting', () => {
    const r = read('<dataValidation type="whole" sqref="A1"><formula1>1</formula1><formula2>2</formula2></dataValidation>').rules[0];
    expect(r.allowBlank).toBe(true);
    expect(r.xlsxAllowBlank).toBe(false);
  });

  it('keeps types it cannot edit verbatim, without namespaces or prefixes', () => {
    const doc = new DOMParser().parseFromString(
      `<x:worksheet xmlns:x="${NS}"><x:dataValidations><x:dataValidation type="time" sqref="A1"><x:formula1>0.25</x:formula1></x:dataValidation></x:dataValidations></x:worksheet>`,
      'application/xml',
    );
    const { rules, kept } = readValidations(doc, 's');
    expect(rules).toEqual([]);
    expect(kept).toEqual(['<dataValidation type="time" sqref="A1"><formula1>0.25</formula1></dataValidation>']);
  });

  it('reads a prompt-only rule (no type) as none', () => {
    expect(read('<dataValidation showInputMessage="1" prompt="Hi" sqref="A1"/>').rules[0]).toMatchObject({ type: 'none', prompt: 'Hi' });
  });
});

describe('validationXml', () => {
  const rule = (r: Partial<ValidationRule>): ValidationRule => ({ uid: 'u', type: 'list', ranges: [A1], ...r });

  it('writes an explicit list with quotes doubled and escaped', () => {
    expect(validationXml(rule({ formula1: 'a,Say "hi",<b>&c' }))).toBe(
      '<dataValidation type="list" sqref="A1"><formula1>&quot;a,Say &quot;&quot;hi&quot;&quot;,&lt;b&gt;&amp;c&quot;</formula1></dataValidation>',
    );
  });

  it('refuses an explicit list longer than Excel allows instead of writing a file Excel repairs', () => {
    expect(validationXml(rule({ formula1: 'x'.repeat(256) }))).toBe('');
    expect(validationXml(rule({ formula1: 'x'.repeat(255) }))).not.toBe('');
  });

  it('writes formulas without "=" and ISO dates as serials', () => {
    expect(validationXml(rule({ formula1: '=$J$2:$J$4' }))).toContain('<formula1>$J$2:$J$4</formula1>');
    expect(validationXml(rule({ type: 'date', operator: 'greaterThan', formula1: '2024-01-01' }))).toContain('<formula1>45292</formula1>');
    expect(validationXml(rule({ type: 'date', operator: 'greaterThan', formula1: '2024-02-31' }))).toContain('&quot;2024-02-31&quot;');
  });

  it('writes listMultiple and checkbox as Excel lists', () => {
    expect(validationXml(rule({ type: 'listMultiple', formula1: 'a,b' }))).toContain('type="list"');
    expect(validationXml(rule({ type: 'checkbox' }))).toContain('<formula1>&quot;TRUE,FALSE&quot;</formula1>');
    expect(validationXml(rule({ type: 'checkbox', formula1: 'Yes', formula2: 'No' }))).toContain('&quot;Yes,No&quot;');
  });

  it('drops rules that cannot be valid', () => {
    expect(validationXml(rule({ formula1: undefined }))).toBe('');
    expect(validationXml(rule({ type: 'custom', formula1: '' }))).toBe('');
    expect(validationXml(rule({ type: 'whole', operator: 'between', formula1: '1' }))).toBe(''); // between needs two
    expect(validationXml(rule({ type: 'mystery', formula1: '1' }))).toBe('');
    expect(validationXml(rule({ ranges: [] }))).toBe('');
    expect(validationXml(rule({ ranges: [{ startRow: 5, startColumn: 0, endRow: 1, endColumn: 0 }], formula1: 'a' }))).toBe('');
  });

  it('writes the file\'s "ignore blank", not the editor\'s, and Excel\'s length limits', () => {
    const xml = validationXml(rule({ type: 'whole', operator: 'equal', formula1: '1', allowBlank: true, xlsxAllowBlank: false, errorTitle: 't'.repeat(40), error: 'e'.repeat(300) }));
    expect(xml).not.toContain('allowBlank');
    expect(xml).toContain(`errorTitle="${'t'.repeat(32)}"`);
    expect(xml).toContain(`error="${'e'.repeat(255)}"`);
    expect(validationXml(rule({ type: 'whole', operator: 'equal', formula1: '1', allowBlank: true }))).toContain('allowBlank="1"');
  });

  it('writes a hidden arrow for Excel when the editor shows the list as plain text', () => {
    expect(validationXml(rule({ formula1: 'a', renderMode: 0 }))).toContain('showDropDown="1"');
    expect(validationXml(rule({ formula1: 'a', renderMode: 1 }))).not.toContain('showDropDown');
  });

  it('round-trips through readValidations', () => {
    const rules: ValidationRule[] = [
      rule({ formula1: 'Fig,Olive', ranges: [A1, { startRow: 4, startColumn: 2, endRow: 9, endColumn: 2 }], showErrorMessage: true, error: 'No', errorStyle: 1 }),
      rule({ type: 'decimal', operator: 'notBetween', formula1: '1.5', formula2: '=B1', errorStyle: 2 }),
      rule({ type: 'textLength', operator: 'lessThanOrEqual', formula1: '10', prompt: 'Short', showInputMessage: true, errorStyle: 1 }),
    ];
    const xml = `<worksheet xmlns="${NS}"><dataValidations>${rules.map((r) => validationXml(r)).join('')}</dataValidations></worksheet>`;
    const back = readValidations(new DOMParser().parseFromString(xml, 'application/xml'), 's1').rules;
    expect(back.map(({ uid: _u, allowBlank: _a, xlsxAllowBlank: _x, showErrorMessage: _s, showInputMessage: _i, ...r }) => r)).toEqual(
      rules.map(({ uid: _u, showErrorMessage: _s, showInputMessage: _i, ...r }) => r),
    );
  });
});

describe('withValidationsXml', () => {
  const rule: ValidationRule = { uid: 'u', type: 'list', ranges: [A1], formula1: 'a' };

  it('replaces an existing block and keeps the verbatim rules after the editable ones', () => {
    const xml = '<worksheet><sheetData/><dataValidations count="1"><dataValidation type="list" sqref="Z9"/></dataValidations><pageMargins/></worksheet>';
    const out = withValidationsXml(xml, [rule], ['<dataValidation type="time" sqref="B1"/>']);
    expect(out).toBe('<worksheet><sheetData/><dataValidations count="2"><dataValidation type="list" sqref="A1"><formula1>&quot;a&quot;</formula1></dataValidation><dataValidation type="time" sqref="B1"/></dataValidations><pageMargins/></worksheet>');
  });

  it('inserts at the schema position: before hyperlinks, page margins, drawing...', () => {
    expect(withValidationsXml('<worksheet><sheetData/><hyperlinks/><pageMargins/></worksheet>', [rule], [])).toMatch(/<\/dataValidations><hyperlinks\/>/);
    expect(withValidationsXml('<worksheet><sheetData/><drawing r:id="x"/></worksheet>', [rule], [])).toMatch(/<\/dataValidations><drawing/);
    expect(withValidationsXml('<worksheet><sheetData/></worksheet>', [rule], [])).toMatch(/<\/dataValidations><\/worksheet>$/);
  });

  it('removes the block when every rule is gone, and leaves a sheet without one alone', () => {
    expect(withValidationsXml('<worksheet><dataValidations count="1"><dataValidation/></dataValidations></worksheet>', [], [])).toBe('<worksheet></worksheet>');
    expect(withValidationsXml('<worksheet><sheetData/></worksheet>', [], [])).toBe('<worksheet><sheetData/></worksheet>');
  });

  it('does not count rules that could not be written', () => {
    expect(withValidationsXml('<worksheet></worksheet>', [rule, { ...rule, formula1: undefined }], [])).toContain('count="1"');
  });
});

describe('validationsFromResources', () => {
  it('reads rule lists and survives junk', () => {
    expect(validationsFromResources([{ name: VALIDATION_RESOURCE, data: JSON.stringify({ a: [{ uid: 'x', type: 'list', ranges: [] }, null], b: 'nope' }) }])).toEqual({
      a: [{ uid: 'x', type: 'list', ranges: [] }],
    });
    expect(validationsFromResources([{ name: VALIDATION_RESOURCE, data: '{' }])).toEqual({});
    expect(validationsFromResources(undefined)).toEqual({});
  });
});
