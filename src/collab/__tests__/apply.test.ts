// @vitest-environment node
import { describe, expect, it } from 'vitest';
import { applyOperations } from '../apply.js';
import { diffWorkbooks } from '../diff.js';
import { type Operation, type Transaction, parseOperations } from '../operations.js';
import type { Workbook, WorkbookSheet } from '../../engine/workbook.js';
import { parseWorkbook } from '../../engine/workbook.js';

const WB: Workbook = {
  format: 'y11n-workbook',
  version: 1,
  sheets: [
    { id: 'a', name: 'A', rows: 10, cols: 5, cells: { '0:0': { rawValue: '1' }, '1:0': { rawValue: '=A1+B!A1' } } },
    { id: 'b', name: 'B', rows: 10, cols: 5, cells: { '0:0': { rawValue: '2' } } },
    { id: 'd', name: 'Data', rows: 10, cols: 5, local: true, cells: {}, meta: { source: 'stock' } },
  ],
  names: [{ name: 'One', refersTo: '=A!$A$1', sheet: 'a' }],
};

const tx = (...ops: Operation[]): Transaction => ({ id: 'c:1', ops, sequenced: true, source: 'remote', applied: true });

function applied(ops: Operation[], wb: Workbook = WB): { result: Workbook; skipped: string[] } {
  const skipped: string[] = [];
  const result = applyOperations(wb, tx(...ops), { onSkip: (op, reason) => skipped.push(`${op.type}: ${reason}`) });
  return { result, skipped };
}

describe('applyOperations', () => {
  it('returns the workbook itself when nothing applies', () => {
    expect(applyOperations(WB, [])).toBe(WB);
  });

  it('changes nothing it was given, and shares what it did not touch', () => {
    const frozen = JSON.parse(JSON.stringify(WB)) as Workbook;
    const { result } = applied([{ type: 'setCells', sheet: 'b', cells: [{ key: '3:3', value: 'x' }] }]);
    expect(WB).toEqual(frozen);
    expect(result.sheets[0]).toBe(WB.sheets[0]);
    expect(result.sheets[1]).not.toBe(WB.sheets[1]);
    expect(result.sheets[1].cells).toEqual({ '0:0': { rawValue: '2' }, '3:3': { rawValue: 'x' } });
    expect(result.names).toBe(WB.names);
  });

  it('shares no objects with the operations', () => {
    const format = { numberFormat: { type: 'number' as const, decimals: 2 } };
    const meta = { deep: { x: 1 } };
    const { result } = applied([
      { type: 'setCells', sheet: 'a', cells: [{ key: '0:0', format }] },
      { type: 'setSheetMeta', sheet: 'a', meta },
    ]);
    format.numberFormat.decimals = 5;
    meta.deep.x = 2;
    expect(result.sheets[0].cells['0:0'].format).toEqual({ numberFormat: { type: 'number', decimals: 2 } });
    expect(result.sheets[0].meta).toEqual({ deep: { x: 1 } });
  });

  it('applies transactions in order', () => {
    const result = applyOperations(WB, [
      tx({ type: 'setCells', sheet: 'a', cells: [{ key: '0:0', value: 'first' }] }),
      tx({ type: 'setCells', sheet: 'a', cells: [{ key: '0:0', value: 'second' }] }),
    ]);
    expect(result.sheets[0].cells['0:0']).toEqual({ rawValue: 'second' });
  });

  it('keeps a cell that only has a format or a flag, and drops one emptied of everything', () => {
    const wb = parseWorkbook({ ...WB, sheets: [{ ...WB.sheets[0], cells: { '0:0': { rawValue: '1', readOnly: true }, '0:1': { rawValue: '2', format: { bold: true } } } }] });
    const { result } = applied(
      [
        {
          type: 'setCells',
          sheet: 'a',
          cells: [
            { key: '0:0', value: '' },
            { key: '0:1', value: '' },
            { key: '0:2', format: { bold: true } },
            { key: '0:3', format: null },
          ],
        },
        { type: 'setCells', sheet: 'a', cells: [{ key: '0:1', format: null }] },
      ],
      wb
    );
    expect(result.sheets[0].cells).toEqual({ '0:0': { rawValue: '', readOnly: true }, '0:2': { rawValue: '', format: { bold: true } } });
  });

  it("ignores operations on a local sheet's content, but not its meta, name or place", () => {
    const content: Operation[] = [
      { type: 'setCells', sheet: 'd', cells: [{ key: '0:0', value: 'x' }] },
      { type: 'setColumnWidths', sheet: 'd', columns: [{ col: 0, width: 50 }] },
      { type: 'setFrozen', sheet: 'd', rows: 1, cols: 1 },
      { type: 'setConditionalFormats', sheet: 'd', rules: [] },
      { type: 'structure', sheet: 'd', axis: 'row', kind: 'insert', index: 0, count: 1 },
      { type: 'sort', sheet: 'd', range: { start: { row: 0, col: 0 }, end: { row: 1, col: 0 } }, keys: [{ col: 0, direction: 'ascending' }], hasHeader: false, targets: [0, 1], order: [1, 0] },
    ];
    const { result, skipped } = applied([
      ...content,
      { type: 'setSheetMeta', sheet: 'd', meta: { source: 'sales' } },
      { type: 'renameSheet', sheet: 'd', name: 'Sales' },
      { type: 'moveSheet', sheet: 'd', index: 0 },
    ]);
    expect(skipped).toHaveLength(content.length);
    expect(skipped.every((s) => s.includes('local'))).toBe(true);
    expect(result.sheets[0]).toEqual({ id: 'd', name: 'Sales', rows: 10, cols: 5, local: true, cells: {}, meta: { source: 'sales' } });
  });

  it('drops the cells an addSheet of a local sheet carries', () => {
    const { result } = applied([{ type: 'addSheet', sheet: 'l', name: 'L', index: 9, rows: 2, cols: 2, local: true, cells: { '0:0': { rawValue: 'secret' } } }]);
    expect(result.sheets[3]).toEqual({ id: 'l', name: 'L', rows: 2, cols: 2, local: true, cells: {} });
  });

  it.each<[string, Operation, RegExp]>([
    ['an unknown sheet', { type: 'setFrozen', sheet: 'zz', rows: 1, cols: 1 }, /no sheet "zz"/],
    ['a cell outside the sheet', { type: 'setCells', sheet: 'a', cells: [{ key: '10:0', value: 'x' }] }, /10:0 is outside/],
    ['a column outside the sheet', { type: 'setColumnWidths', sheet: 'a', columns: [{ col: 5, width: 9 }] }, /column 5 is outside/],
    ['a rule outside the sheet', { type: 'setConditionalFormats', sheet: 'a', rules: [{ id: 'r', range: { start: { row: 0, col: 0 }, end: { row: 10, col: 0 } }, condition: { type: 'blanks' } }] }, /outside the sheet/],
    ['an insertion past the end', { type: 'structure', sheet: 'a', axis: 'row', kind: 'insert', index: 11, count: 1 }, /outside/],
    ['a deletion past the end', { type: 'structure', sheet: 'a', axis: 'col', kind: 'delete', index: 4, count: 2 }, /outside/],
    ['deleting every row', { type: 'structure', sheet: 'a', axis: 'row', kind: 'delete', index: 0, count: 10 }, /must remain/],
    ['a sort outside the sheet', { type: 'sort', sheet: 'a', range: { start: { row: 0, col: 0 }, end: { row: 10, col: 0 } }, keys: [{ col: 0, direction: 'ascending' }], hasHeader: false, targets: [0], order: [0] }, /outside/],
    ['a sheet id taken', { type: 'addSheet', sheet: 'b', name: 'New', index: 0, rows: 1, cols: 1 }, /already a sheet "b"/],
    ['a sheet name taken', { type: 'addSheet', sheet: 'n', name: 'a', index: 0, rows: 1, cols: 1 }, /already a sheet named/],
    ['a rename to a taken name', { type: 'renameSheet', sheet: 'a', name: 'b' }, /already a sheet named/],
    ['removing a name that is not there', { type: 'removeName', name: 'Two' }, /no name "Two"/],
    ['renaming a name that is not there', { type: 'renameName', name: 'Two', newName: 'Three' }, /no name "Two"/],
  ])('skips %s, saying why', (_label, op, reason) => {
    const { result, skipped } = applied([op]);
    expect(skipped).toHaveLength(1);
    expect(skipped[0]).toMatch(reason);
    expect(result).toEqual(WB);
  });

  it('does not remove the last sheet', () => {
    const one: Workbook = { ...WB, sheets: [WB.sheets[0]], names: [] };
    const { result, skipped } = applied([{ type: 'removeSheet', sheet: 'a' }], one);
    expect(skipped).toEqual(['removeSheet: a workbook needs at least one sheet']);
    expect(result).toEqual(one);
  });

  it('does not rename a name onto another', () => {
    const wb: Workbook = { ...WB, names: [...WB.names!, { name: 'Two', refersTo: '=2', sheet: null }] };
    const { result, skipped } = applied([{ type: 'renameName', name: 'one', newName: 'TWO' }], wb);
    expect(skipped).toHaveLength(1);
    expect(result).toEqual(wb);
  });

  it('renames a name everywhere, except where a formula binds it itself', () => {
    const wb: Workbook = {
      ...WB,
      sheets: [
        {
          ...WB.sheets[0],
          cells: { '0:0': { rawValue: '=One*2' }, '0:1': { rawValue: '=LET(One, 5, One)+One' }, '0:2': { rawValue: '="One"' } },
          conditionalFormats: [{ id: 'r', range: { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }, condition: { type: 'formula', formula: '=A1>One' } }],
        },
        WB.sheets[1],
      ],
      names: [...WB.names!, { name: 'Twice', refersTo: '=One*2', sheet: null }],
    };
    const { result } = applied([{ type: 'renameName', name: 'one', newName: 'Uno' }], wb);
    expect(result.sheets[0].cells).toEqual({ '0:0': { rawValue: '=Uno*2' }, '0:1': { rawValue: '=LET(One, 5, One)+One' }, '0:2': { rawValue: '="One"' } });
    expect(result.sheets[0].conditionalFormats![0].condition).toEqual({ type: 'formula', formula: '=A1>Uno' });
    // The old name goes and the new one is defined last, as the grid does it
    expect(result.names).toEqual([
      { name: 'Twice', refersTo: '=Uno*2', sheet: null },
      { name: 'Uno', refersTo: '=A!$A$1', sheet: 'a' },
    ]);
  });

  it('does not rewrite a call of a custom function that has the name of the renamed name', () => {
    const wb: Workbook = {
      ...WB,
      sheets: [{ ...WB.sheets[0], cells: { '0:0': { rawValue: '=Double(2)+Double' } } }, WB.sheets[1]],
      names: [{ name: 'Double', refersTo: '=LAMBDA(x, x*2)', sheet: null }],
    };
    const op: Operation = { type: 'renameName', name: 'Double', newName: 'Twice' };
    expect(applied([op], wb).result.sheets[0].cells['0:0'].rawValue).toBe('=Twice(2)+Twice');
    const custom = applyOperations(wb, tx(op), { functions: ['double'] });
    expect(custom.sheets[0].cells['0:0'].rawValue).toBe('=Double(2)+Twice');
  });

  it('gives a name with an unknown sheet none', () => {
    const { result } = applied([{ type: 'setName', name: 'X', refersTo: 'A1', sheet: 'gone' }]);
    expect(result.names).toContainEqual({ name: 'X', refersTo: '=A1', sheet: null });
  });

  it('clamps a sheet move and a sheet addition into the tabs', () => {
    const { result } = applied([
      { type: 'moveSheet', sheet: 'a', index: 99 },
      { type: 'addSheet', sheet: 'n', name: 'N', index: 99, rows: 1, cols: 1 },
    ]);
    expect(result.sheets.map((s) => s.id)).toEqual(['b', 'd', 'a', 'n']);
  });

  it('produces workbooks parseWorkbook accepts', () => {
    const { result } = applied([
      { type: 'structure', sheet: 'a', axis: 'row', kind: 'insert', index: 0, count: 3 },
      { type: 'setCells', sheet: 'a', cells: [{ key: '12:4', value: '=A4', format: { bold: true } }] },
      { type: 'addSheet', sheet: 'n', name: 'N', index: 1, rows: 3, cols: 3, cells: { '2:2': { rawValue: 'x' } } },
      { type: 'removeSheet', sheet: 'b' },
    ]);
    expect(parseWorkbook(result)).toEqual(result);
  });
});

describe('what a sheet stores beside its cells', () => {
  const range = (r1: number, c1: number, r2: number, c2: number) => ({ start: { row: r1, col: c1 }, end: { row: r2, col: c2 } });
  const border = { top: { style: 'thin' as const } };
  const sheet = (extra: Partial<WorkbookSheet>): Workbook => ({ ...WB, version: 3, sheets: [{ ...WB.sheets[0], ...extra }] });
  const style = { name: 'blue' as const, bandedRows: true, bandedColumns: false, firstColumn: false, lastColumn: false };

  it('writes borders and the rest of a format apart', () => {
    const wb = sheet({ cells: { '0:0': { rawValue: '1', format: { bold: true, borders: border } } } });
    const cell = (op: Operation) => applied([op], wb).result.sheets[0].cells['0:0'];
    expect(cell({ type: 'setCells', sheet: 'a', cells: [{ key: '0:0', format: { italic: true } }] })?.format).toEqual({ italic: true, borders: border });
    expect(cell({ type: 'setCells', sheet: 'a', cells: [{ key: '0:0', format: null }] })?.format).toEqual({ borders: border });
    expect(cell({ type: 'setCells', sheet: 'a', cells: [{ key: '0:0', borders: null }] })?.format).toEqual({ bold: true });
    // An empty cell with borders is stored, and gone without them
    expect(applied([{ type: 'setCells', sheet: 'a', cells: [{ key: '0:0', borders: null, format: null, value: '' }] }], wb).result.sheets[0].cells).toEqual({});
  });

  it('keeps borders in place when the cells are sorted, and moves comments', () => {
    const wb = sheet({
      cells: { '0:0': { rawValue: 'b', format: { bold: true, borders: border } }, '1:0': { rawValue: 'a' } },
      merges: [{ id: 'm', range: range(4, 0, 4, 1) }],
      comments: [{ id: 'c', cell: { row: 1, col: 0 }, author: { name: 'Ada' }, text: 'x', at: '2026-01-05T10:00:00Z' }],
    });
    const { result } = applied(
      [{ type: 'sort', sheet: 'a', range: range(0, 0, 2, 0), keys: [{ col: 0, direction: 'ascending' }], hasHeader: false, targets: [0, 1, 2], order: [1, 0, 2] }],
      wb
    );
    expect(result.sheets[0].cells).toEqual({ '0:0': { rawValue: 'a', format: { borders: border } }, '1:0': { rawValue: 'b', format: { bold: true } } });
    expect(result.sheets[0].comments![0].cell).toEqual({ row: 0, col: 0 });
    expect(result.sheets[0].merges).toEqual(wb.sheets[0].merges);
  });

  it('sets heights, hidden lines and default sizes, fitted to the sheet', () => {
    const { result, skipped } = applied([
      { type: 'setRowHeights', sheet: 'a', rows: [{ row: 1, height: 40 }, { row: 10, height: 40 }] },
      { type: 'setHidden', sheet: 'a', axis: 'row', ranges: [[8, 20]] },
      { type: 'setHidden', sheet: 'a', axis: 'col', ranges: [[1, 1]] },
      { type: 'setDefaultSizes', sheet: 'a', rowHeight: 30 },
    ]);
    expect(result.sheets[0]).toMatchObject({ rowHeights: { '1': 40 }, hiddenRows: [[8, 9]], hiddenCols: [[1, 1]], defaultRowHeight: 30 });
    expect(skipped).toEqual(['setRowHeights: row 10 is outside the sheet']);
    const back = applied(
      [
        { type: 'setRowHeights', sheet: 'a', rows: [{ row: 1, height: null }] },
        { type: 'setHidden', sheet: 'a', axis: 'row', ranges: [] },
        { type: 'setHidden', sheet: 'a', axis: 'col', ranges: [] },
        { type: 'setDefaultSizes', sheet: 'a', rowHeight: null },
      ],
      result
    ).result;
    expect(back.sheets[0]).toEqual(WB.sheets[0]);
  });

  it('moves them with rows; inserted rows are shown, also in a sheet with all rows hidden', () => {
    const wb = sheet({ rowHeights: { '1': 40, '5': 50 }, hiddenRows: [[2, 4]] });
    const insert: Operation = { type: 'structure', sheet: 'a', axis: 'row', kind: 'insert', index: 3, count: 2 };
    expect(applied([insert], wb).result.sheets[0]).toMatchObject({ rowHeights: { '1': 40, '7': 50 }, hiddenRows: [[2, 2], [5, 6]] });
    expect(applied([{ ...insert, index: 0, count: 1 }], sheet({ hiddenRows: [[0, 9]] })).result.sheets[0].hiddenRows).toEqual([[2, 10]]);
    expect(applied([{ ...insert, kind: 'delete', index: 1, count: 5 }], wb).result.sheets[0].hiddenRows).toBeUndefined();
  });

  it('moves the filter of each table with it, and frees it when its table becomes cells', () => {
    const table = (id: string, col: number) => ({ id, name: id, range: range(1, col, 4, col), totalsRow: false, style });
    const columns = [{ col: 0, values: ['x'] }];
    const wb = sheet({ tables: [table('T1', 0), table('T2', 2)], tableFilters: [{ table: 'T1', columns }, { table: 'T2', columns: [{ col: 2, values: ['x'] }] }] });
    const { result } = applied([{ type: 'structure', sheet: 'a', axis: 'col', kind: 'insert', index: 0, count: 1 }], wb);
    expect(result.sheets[0].tableFilters!.map((f) => f.columns[0].col)).toEqual([1, 3]);
    const was = { name: 'T1', sheetName: 'A', range: range(1, 0, 4, 0), totalsRow: false, columns: ['Column1'] };
    const freed = applied([{ type: 'removeTable', sheet: 'a', table: 'T1', was }], wb).result.sheets[0];
    expect(freed.filter).toEqual({ range: range(1, 0, 4, 0), columns });
    expect(freed.tableFilters!.map((f) => f.table)).toEqual(['T2']);
  });

  it('applies many objects at once as one by one, and skips those that do not fit', () => {
    const merge = (id: string, row: number): Operation => ({ type: 'setObject', sheet: 'a', list: 'merges', object: { id, range: range(row, 0, row, 1) } });
    const ops: Operation[] = [
      merge('b', 1),
      merge('a', 2),
      merge('b', 3),
      { type: 'removeObject', sheet: 'a', list: 'merges', id: 'a' },
      { type: 'removeObject', sheet: 'a', list: 'merges', id: 'a' },
      merge('c', 10),
      { type: 'removeObject', sheet: 'a', list: 'comments', id: 'a' },
      merge('d', 4),
    ];
    const { result, skipped } = applied(ops);
    expect(result.sheets[0].merges!.map((m) => [m.id, m.range.start.row])).toEqual([['b', 3], ['d', 4]]);
    expect(skipped).toHaveLength(3);
    expect(ops.reduce((wb, op) => applyOperations(wb, tx(op)), WB)).toEqual(result);
  });
});

describe('diffWorkbooks()', () => {
  it('gives the operations between two workbooks, in both directions', () => {
    const border = { top: { style: 'thin' as const } };
    const other: Workbook = {
      ...WB,
      version: 3,
      sheets: [
        {
          ...WB.sheets[0],
          cells: { '0:0': { rawValue: '1', format: { borders: border } }, '2:2': { rawValue: '', format: { bold: true, borders: border } } },
          rowHeights: { '3': 44 },
          hiddenRows: [[1, 2]],
          hiddenCols: [[4, 4]],
          defaultRowHeight: 25,
          merges: [{ id: 'm', range: { start: { row: 5, col: 0 }, end: { row: 5, col: 1 } } }],
          validations: [{ id: 'v', ranges: [{ start: { row: 5, col: 0 }, end: { row: 5, col: 1 } }], type: 'any', prompt: { title: 'Hello', text: 'There' } }],
        },
        ...WB.sheets.slice(1),
      ],
    };
    const there = diffWorkbooks(WB, other);
    expect(there[0]).toEqual({
      type: 'setCells',
      sheet: 'a',
      cells: [{ key: '0:0', borders: border }, { key: '1:0', value: '' }, { key: '2:2', format: { bold: true }, borders: border }],
    });
    expect(parseOperations({ ...tx(...there), sequenced: false }).ops).toEqual(there);
    expect(applied(there).result).toEqual({ ...other, version: 3 });
    expect(applied(diffWorkbooks(other, WB), other).result.sheets).toEqual(WB.sheets);
    expect(diffWorkbooks(other, other)).toEqual([]);
  });
});
