import { describe, expect, it } from 'vitest';
import { deleteColumn, deleteRow, insertColumn, insertRow, tableSize } from '../pptx/tableEdit';

const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const tc = (text: string, attrs = '') =>
  `<a:tc${attrs ? ' ' + attrs : ''}><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="en-US" b="1" dirty="0"/><a:t>${text}</a:t></a:r></a:p></a:txBody><a:tcPr anchor="ctr"/></a:tc>`;
function table(rows: string[][], widths?: number[]): Element {
  const cols = widths ?? rows[0].map(() => 100);
  const xml = `<a:tbl xmlns:a="${A}"><a:tblPr firstRow="1"/><a:tblGrid>${cols.map((w) => `<a:gridCol w="${w}"/>`).join('')}</a:tblGrid>${rows
    .map((r, i) => `<a:tr h="${(i + 1) * 10}">${r.join('')}</a:tr>`)
    .join('')}</a:tbl>`;
  return new DOMParser().parseFromString(xml, 'application/xml').documentElement;
}
const grid = (tbl: Element) =>
  Array.from(tbl.getElementsByTagNameNS(A, 'tr')).map((tr) =>
    Array.from(tr.getElementsByTagNameNS(A, 'tc')).map((c) => {
      const t = c.textContent ?? '';
      const marks = ['rowSpan', 'gridSpan', 'vMerge', 'hMerge'].filter((a) => c.hasAttribute(a)).map((a) => `${a}=${c.getAttribute(a)}`);
      return marks.length ? `${t}[${marks.join(',')}]` : t;
    }),
  );
const simple = () => table([[tc('a'), tc('b')], [tc('c'), tc('d')]]);

describe('insertRow', () => {
  it('adds an empty row above, styled like its neighbour, with the same height', () => {
    const t = simple();
    const from = insertRow(t, 0, 0);
    expect(grid(t)).toEqual([['', ''], ['a', 'b'], ['c', 'd']]);
    const tr = t.getElementsByTagNameNS(A, 'tr')[0];
    expect(tr.getAttribute('h')).toBe('10');
    const cell = tr.getElementsByTagNameNS(A, 'tc')[0];
    expect(cell.getElementsByTagNameNS(A, 'tcPr')[0].getAttribute('anchor')).toBe('ctr');
    expect(cell.getElementsByTagNameNS(A, 'pPr')[0].getAttribute('algn')).toBe('ctr');
    const end = cell.getElementsByTagNameNS(A, 'endParaRPr')[0];
    expect(end.getAttribute('b')).toBe('1');
    expect(end.hasAttribute('dirty')).toBe(false);
    expect(cell.getElementsByTagNameNS(A, 'r').length).toBe(0);
    expect(from(0, 0)).toBeNull();
    expect(from(1, 1)).toEqual([0, 1]);
    expect(from(2, 0)).toEqual([1, 0]);
  });
  it('adds a row at the bottom', () => {
    const t = simple();
    insertRow(t, 2, 1);
    expect(grid(t)).toEqual([['a', 'b'], ['c', 'd'], ['', '']]);
    expect(tableSize(t)).toEqual({ rows: 3, cols: 2 });
  });
  it('clamps out-of-range positions', () => {
    const t = simple();
    insertRow(t, 99, 99);
    expect(grid(t)[2]).toEqual(['', '']);
  });
  it('joins a vertical merge it lands inside', () => {
    const t = table([[tc('m', 'rowSpan="2"'), tc('b')], [tc('', 'vMerge="1"'), tc('d')]]);
    insertRow(t, 1, 0);
    expect(grid(t)).toEqual([['m[rowSpan=3]', 'b'], ['[vMerge=1]', ''], ['[vMerge=1]', 'd']]);
  });
  it('keeps the horizontal merges of the row it copies', () => {
    const t = table([[tc('wide', 'gridSpan="2"'), tc('', 'hMerge="1"')], [tc('c'), tc('d')]]);
    insertRow(t, 1, 0);
    expect(grid(t)[1]).toEqual(['[gridSpan=2]', '[hMerge=1]']);
  });
  it('does nothing to a table without rows', () => {
    const t = table([], [100]);
    expect(insertRow(t, 0, 0)(0, 0)).toBeNull();
    expect(tableSize(t).rows).toBe(0);
  });
});

describe('deleteRow', () => {
  it('removes a row and maps the rest', () => {
    const t = table([[tc('a')], [tc('b')], [tc('c')]]);
    const from = deleteRow(t, 1)!;
    expect(grid(t)).toEqual([['a'], ['c']]);
    expect(from(1, 0)).toEqual([2, 0]);
    expect(from(0, 0)).toEqual([0, 0]);
  });
  it('refuses to delete the last row, or a row that is not there', () => {
    expect(deleteRow(table([[tc('a')]]), 0)).toBeNull();
    expect(deleteRow(simple(), 5)).toBeNull();
    expect(deleteRow(simple(), -1)).toBeNull();
  });
  it('shrinks a merge when a covered row goes', () => {
    const t = table([[tc('m', 'rowSpan="3"')], [tc('', 'vMerge="1"')], [tc('', 'vMerge="1"')]]);
    deleteRow(t, 2);
    expect(grid(t)).toEqual([['m[rowSpan=2]'], ['[vMerge=1]']]);
    deleteRow(t, 1);
    expect(grid(t)).toEqual([['m']]);
  });
  it('hands a merge and its text to the next row when its first row goes', () => {
    const t = table([
      [tc('m', 'rowSpan="3" gridSpan="2"'), tc('', 'hMerge="1" rowSpan="3"'), tc('x')],
      [tc('', 'vMerge="1" gridSpan="2"'), tc('', 'hMerge="1" vMerge="1"'), tc('y')],
      [tc('', 'vMerge="1" gridSpan="2"'), tc('', 'hMerge="1" vMerge="1"'), tc('z')],
    ]);
    const from = deleteRow(t, 0)!;
    expect(grid(t)).toEqual([
      ['m[rowSpan=2,gridSpan=2]', '[rowSpan=2,hMerge=1]', 'y'],
      ['[gridSpan=2,vMerge=1]', '[vMerge=1,hMerge=1]', 'z'],
    ]);
    // The merged cell's text came from the old first row.
    expect(from(0, 0)).toEqual([0, 0]);
    expect(from(0, 2)).toEqual([1, 2]);
  });
});

describe('insertColumn', () => {
  it('adds a column on the left with the width of its neighbour', () => {
    const t = table([[tc('a'), tc('b')], [tc('c'), tc('d')]], [100, 250]);
    const from = insertColumn(t, 1, 1);
    expect(grid(t)).toEqual([['a', '', 'b'], ['c', '', 'd']]);
    const widths = Array.from(t.getElementsByTagNameNS(A, 'gridCol')).map((g) => g.getAttribute('w'));
    expect(widths).toEqual(['100', '250', '250']);
    expect(from(0, 1)).toBeNull();
    expect(from(1, 2)).toEqual([1, 1]);
  });
  it('drops the column id extension from the copied grid column', () => {
    const xml = `<a:tbl xmlns:a="${A}"><a:tblGrid><a:gridCol w="5"><a:extLst><a:ext uri="x"><colId val="1"/></a:ext></a:extLst></a:gridCol></a:tblGrid><a:tr h="1">${tc('a')}</a:tr></a:tbl>`;
    const t = new DOMParser().parseFromString(xml, 'application/xml').documentElement;
    insertColumn(t, 1, 0);
    const gcs = t.getElementsByTagNameNS(A, 'gridCol');
    expect(gcs[1].children.length).toBe(0);
    expect(gcs[0].children.length).toBe(1);
  });
  it('joins a horizontal merge it lands inside, and keeps vertical ones of the column it copies', () => {
    const t = table([
      [tc('w', 'gridSpan="2"'), tc('', 'hMerge="1"')],
      [tc('m', 'rowSpan="2"'), tc('q')],
      [tc('', 'vMerge="1"'), tc('r')],
    ]);
    insertColumn(t, 1, 0);
    expect(grid(t)).toEqual([
      ['w[gridSpan=3]', '[hMerge=1]', '[hMerge=1]'],
      ['m[rowSpan=2]', '[rowSpan=2]', 'q'],
      ['[vMerge=1]', '[vMerge=1]', 'r'],
    ]);
  });
});

describe('deleteColumn', () => {
  it('removes a column and its grid width', () => {
    const t = table([[tc('a'), tc('b'), tc('c')]], [1, 2, 3]);
    const from = deleteColumn(t, 0)!;
    expect(grid(t)).toEqual([['b', 'c']]);
    expect(Array.from(t.getElementsByTagNameNS(A, 'gridCol')).map((g) => g.getAttribute('w'))).toEqual(['2', '3']);
    expect(from(0, 0)).toEqual([0, 1]);
  });
  it('refuses the last column', () => {
    expect(deleteColumn(table([[tc('a')]]), 0)).toBeNull();
  });
  it('shrinks a merge when a covered column goes', () => {
    const t = table([[tc('w', 'gridSpan="2"'), tc('', 'hMerge="1"'), tc('x')]]);
    deleteColumn(t, 1);
    expect(grid(t)).toEqual([['w', 'x']]);
  });
  it('hands a merge and its text to the next column when its first column goes', () => {
    const t = table([
      [tc('w', 'gridSpan="3" rowSpan="2"'), tc('', 'hMerge="1"'), tc('', 'hMerge="1"')],
      [tc('', 'vMerge="1"'), tc('', 'hMerge="1" vMerge="1"'), tc('', 'hMerge="1" vMerge="1"')],
    ]);
    const from = deleteColumn(t, 0)!;
    expect(grid(t)).toEqual([
      ['w[rowSpan=2,gridSpan=2]', '[hMerge=1]'],
      ['[vMerge=1]', '[vMerge=1,hMerge=1]'],
    ]);
    expect(from(0, 0)).toEqual([0, 0]);
    expect(from(0, 1)).toEqual([0, 2]);
  });
});
