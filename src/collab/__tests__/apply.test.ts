// @vitest-environment node
import { describe, expect, it } from 'vitest';
import { applyOperations } from '../apply.js';
import type { Operation, Transaction } from '../operations.js';
import type { Workbook } from '../../engine/workbook.js';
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
