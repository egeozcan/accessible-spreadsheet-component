import { describe, expect, it } from 'vitest';
import type { CellData, GridData } from '../../types.js';
import { AxisLayout } from '../axis-layout.js';
import { summarizeSelection } from '../selection-summary.js';

const cell = (value: string, type: CellData['type'] = 'number', format?: CellData['format']): CellData => ({
  rawValue: value,
  displayValue: value,
  type,
  ...(format && { format }),
});

const summary = (data: GridData, rows: number, cols: number, hidden: number[] = []) =>
  summarizeSelection(
    {
      data,
      rows: new AxisLayout({ count: 100, size: 28, hidden: [new Set(hidden)] }),
      number: (_, c) => Number(c.displayValue),
      format: (_, c) => c.format?.numberFormat,
      show: (n, format) => `${format?.type ?? 'plain'} ${n}`,
    },
    { start: { row: 0, col: 0 }, end: { row: rows - 1, col: cols - 1 } }
  );

describe('summarizeSelection', () => {
  const data: GridData = new Map([
    ['2:0', cell('4')],
    ['0:1', cell('1', 'number', { numberFormat: { type: 'currency' } })],
    ['1:0', cell('text', 'text')],
    ['9:9', cell('100')],
  ]);

  it('counts filled cells, and sums numbers in the format of the first one', () => {
    // Over the stored cells, and over the range: whichever are fewer
    expect(summary(data, 3, 2)).toEqual({ count: 3, sum: 'currency 5', average: 'currency 2.5' });
    expect(summary(new Map([...data, ...Array.from({ length: 9 }, (_, i) => [`50:${i}`, cell('1')] as const)]), 3, 2)).toEqual({
      count: 3,
      sum: 'currency 5',
      average: 'currency 2.5',
    });
  });

  it('leaves hidden rows out', () => {
    expect(summary(data, 3, 2, [0])).toEqual({ count: 2, sum: 'plain 4', average: 'plain 4' });
    expect(summary(data, 3, 2, [0, 1])).toBeNull();
  });

  it('says only the count without numbers, and nothing for one cell', () => {
    expect(summary(new Map([['0:0', cell('a', 'text')], ['1:0', cell('b', 'text')]]), 2, 1)).toEqual({ count: 2 });
    expect(summary(data, 1, 1)).toBeNull();
  });
});
