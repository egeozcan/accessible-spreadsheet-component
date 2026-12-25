import { describe, expect, it } from 'vitest';
import type { CellData, GridData } from '../../types.js';
import { clipToData, copiedSort, looksLikeHeader, rangeAround, sortedOrder } from '../sorting.js';

const box = (r1: number, c1: number, r2 = r1, c2 = c1) => ({ start: { row: r1, col: c1 }, end: { row: r2, col: c2 } });
const grid = (...rows: string[][]): GridData =>
  new Map(rows.flatMap((row, r) => row.map((text, c): [string, CellData] => [`${r}:${c}`, { rawValue: text, displayValue: text, type: /^\d+$/.test(text) ? 'number' : 'text' }])));

describe('what a sort is over', () => {
  it('is the selection down to its last data, with the active column', () => {
    const cells = grid(['Id', 'Qty', ''], ['a', '3', ''], ['', '', '']);
    expect(clipToData(box(0, 0, 99, 2), { row: 0, col: 0 }, cells)).toEqual(box(0, 0, 1, 1));
    expect(clipToData(box(0, 0, 99, 2), { row: 0, col: 2 }, cells)).toEqual(box(0, 0, 1, 2));
    expect(clipToData(box(5, 0, 99, 2), { row: 5, col: 0 }, cells)).toBeNull();
  });

  it('has a header when texts stand over numbers, or bold ones over others', () => {
    expect(looksLikeHeader(box(0, 0, 1, 1), grid(['Id', 'Qty'], ['a', '3']))).toBe(true);
    expect(looksLikeHeader(box(0, 0, 1, 1), grid(['Id', ''], ['a', '3']))).toBe(false);
    const texts = grid(['Id', 'Name'], ['a', 'b']);
    expect(looksLikeHeader(box(0, 0, 1, 1), texts)).toBe(false);
    for (const key of ['0:0', '0:1']) texts.get(key)!.format = { bold: true };
    expect(looksLikeHeader(box(0, 0, 1, 1), texts)).toBe(true);
    expect(looksLikeHeader(box(0, 0, 0, 1), texts)).toBe(false);
  });

  it('is the smallest range around two', () => {
    expect(rangeAround(box(2, 3, 4, 4), box(0, 4, 3, 6))).toEqual(box(0, 3, 4, 6));
  });
});

describe('the order of rows', () => {
  it('goes by the keys in turn and leaves equal ones as they were', () => {
    const values: Record<string, number> = { '1:0': 2, '2:0': 1, '4:0': 2, '5:0': 1, '1:1': 1, '2:1': 5, '4:1': 9, '5:1': 5 };
    const by = (...keys: Array<[number, 'ascending' | 'descending']>) =>
      sortedOrder([1, 2, 4, 5], keys.map(([col, direction]) => ({ col, direction })), (key) => ({ kind: 'number', value: values[key] }), undefined);
    expect(by([0, 'ascending'])).toEqual([2, 5, 1, 4]);
    expect(by([0, 'descending'], [1, 'descending'])).toEqual([4, 1, 2, 5]);
  });

  it('is asked for with a copy', () => {
    const spec = { range: box(0, 0, 3, 1), keys: [{ col: 1, direction: 'ascending' as const }], hasHeader: true };
    const copy = copiedSort(spec);
    expect(copy).toEqual(spec);
    copy.range.start.row = copy.keys[0].col = 7;
    expect(spec).toEqual({ range: box(0, 0, 3, 1), keys: [{ col: 1, direction: 'ascending' }], hasHeader: true });
  });
});
