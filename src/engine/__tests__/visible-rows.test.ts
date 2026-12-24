// @vitest-environment node
import { describe, expect, it } from 'vitest';
import type { CellData, GridData, SheetMerge } from '../../types.js';
import { type FormulaEngineOptions, FormulaEngine } from '../formula-engine.js';

const grid = (cells: Record<string, string>): GridData =>
  new Map(Object.entries(cells).map(([key, rawValue]): [string, CellData] => [key, { rawValue, displayValue: '', type: 'text' }]));

/** 1, 2, 4, 8, 16 in A1:A5; row 2 is filtered out, row 3 hidden by hand. */
function engine(more: Record<string, string> = {}, options: FormulaEngineOptions = {}): FormulaEngine {
  const e = new FormulaEngine({ filteredRows: () => new Set([1]), hiddenRows: () => new Set([2]), ...options });
  e.setData(grid({ '0:0': '1', '1:0': '2', '2:0': '4', '3:0': '8', '4:0': '16', ...more }));
  e.recalculate();
  return e;
}

describe('rows that are not shown', () => {
  it('SUBTOTAL 1 to 11 leaves out filtered rows, 101 to 111 also those hidden by hand', () => {
    const e = engine();
    expect(e.evaluateValue('=SUM(A1:A5)')).toBe(31);
    expect(e.evaluateValue('=SUBTOTAL(9,A1:A5)')).toBe(29);
    expect(e.evaluateValue('=SUBTOTAL(109,A1:A5)')).toBe(25);
    expect(e.evaluateValue('=SUBTOTAL(103,A:A)')).toBe(3);
    // Each code by itself, in one call
    expect(e.evaluateValue('=SUM(SUBTOTAL({9,109},A1:A5))')).toBe(54);
  });

  it('AGGREGATE leaves out hidden rows with options 1, 3, 5 and 7, and none with the others', () => {
    const e = engine();
    const sums = Array.from({ length: 8 }, (_, option) => e.evaluateValue(`=AGGREGATE(9,${option},A1:A5)`));
    expect(sums).toEqual([31, 25, 31, 25, 31, 25, 31, 25]);
    // Also with a k, which is an ordinary cell
    expect(e.evaluateValue('=AGGREGATE(14,5,A1:A5,3)')).toBe(1);
    expect(e.evaluateValue('=AGGREGATE(14,5,A1:A5,A2)')).toBe(8);
    expect(e.evaluateValue('=AGGREGATE(14,5,A1:A5,B9)')).toBe('#NUM!');
    // A computed array has no rows to hide
    expect(e.evaluateValue('=AGGREGATE(14,5,A1:A5*1,2)')).toBe(8);
    expect(e.evaluateValue('=AGGREGATE(15,5,A1:A5*1,3)')).toBe(4);
  });

  it('AGGREGATE leaves out cells with subtotals and aggregates with options 0 to 3', () => {
    const e = engine({ '5:0': '=SUBTOTAL(9,A1:A2)', '6:0': '=AGGREGATE(9,4,A1:A2)', '7:0': '=1/0' }, { filteredRows: undefined, hiddenRows: undefined });
    expect(e.evaluateValue('=AGGREGATE(9,2,A1:A8)')).toBe(31);
    expect(e.evaluateValue('=AGGREGATE(9,6,A1:A8)')).toBe(37);
    expect(e.evaluateValue('=AGGREGATE(9,0,A1:A8)')).toBe('#DIV/0!');
    expect(e.evaluateValue('=AGGREGATE(9,6,A1:A5,A8)')).toBe(31);
    expect(e.evaluateValue('=AGGREGATE(3,6,A1:A8)')).toBe(7);
    // SUBTOTAL only knows its own kind
    expect(e.evaluateValue('=SUBTOTAL(9,A1:A7)')).toBe(34);
  });

  it('recomputes what reads the rows when others are hidden, and what depends on it', () => {
    const hidden = new Set<number>();
    const e = engine({ '0:1': '=SUBTOTAL(109,A1:A5)', '1:1': '=B1*2', '2:1': '=AGGREGATE(9,5,A1:A5)', '3:1': '=SUM(A1:A5)' }, { filteredRows: undefined, hiddenRows: () => hidden });
    expect(['0:1', '1:1', '2:1', '3:1'].map((key) => e.cellValue(key))).toEqual([31, 62, 31, 31]);
    hidden.add(4);
    expect(e.recalculateFilters(['Sheet1'])).toBe(true);
    expect([...e.changes.get('Sheet1')!].sort()).toEqual(['0:1', '1:1', '2:1']);
    expect(['0:1', '1:1', '2:1', '3:1'].map((key) => e.cellValue(key))).toEqual([15, 30, 15, 31]);
  });
});

describe('merged cells and spills', () => {
  const merge = (id: string, r1: number, c1: number, r2: number, c2: number): SheetMerge => ({ id, range: { start: { row: r1, col: c1 }, end: { row: r2, col: c2 } } });

  it('nothing spills into merged cells or out of them, until they are unmerged', () => {
    const e = new FormulaEngine();
    e.setData(grid({ '0:0': '=SEQUENCE(3)', '0:2': '=SEQUENCE(3)', '5:0': '=SUM(A1:A3)' }));
    e.setMerges([merge('a', 2, 0, 2, 1), merge('b', 0, 2, 0, 3), merge('c', 8, 8, 9, 9)]);
    e.recalculate();
    expect([e.cellValue('0:0'), e.cellValue('0:2')]).toEqual([{ error: '#SPILL!' }, { error: '#SPILL!' }]);
    e.setMerges([merge('b', 0, 2, 0, 3)]);
    e.recalculateAffected([]);
    expect([e.cellValue('0:0'), e.cellValue('2:0'), e.cellValue('5:0'), e.cellValue('0:2')]).toEqual([1, 3, 6, { error: '#SPILL!' }]);
    e.setMerges([merge('a', 1, 0, 1, 1)]);
    e.recalculateAffected([]);
    expect([e.cellValue('0:0'), e.cellValue('1:0'), e.cellValue('2:2')]).toEqual([{ error: '#SPILL!' }, null, 3]);
    e.setMerges([]);
    e.recalculateAffected([]);
    expect(e.cellValue('1:0')).toBe(2);
  });

  it('a merge that loses to another blocks nothing, and one value in a merged cell is no spill', () => {
    const e = new FormulaEngine();
    e.setData(grid({ '0:0': '=SEQUENCE(1)', '3:0': '=SEQUENCE(1,2)' }));
    e.setMerges([merge('a', 0, 0, 0, 1), merge('b', 5, 5, 6, 6), merge('c', 3, 1, 5, 5)]);
    e.recalculate();
    expect([e.cellValue('0:0'), e.cellValue('3:1')]).toEqual([1, 2]);
  });
});
