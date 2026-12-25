import { describe, expect, it } from 'vitest';
import type { CellData, GridData } from '../../types.js';
import { sortCells, structureCells } from '../moved-cells.js';

const grid = (cells: Record<string, string>): GridData =>
  new Map(Object.entries(cells).map(([key, rawValue]) => [key, { rawValue, displayValue: '', type: 'text' } as CellData]));
const recorded = (cells: { id: string; before?: CellData; after?: CellData }[]) => cells.map(({ id, before, after }) => [id, before?.rawValue, after?.rawValue]);

describe('what a change records for undo', () => {
  it('has a formula that a deletion breaks, also where an equal one takes its place', () => {
    const cells = structureCells({ axis: 'row', kind: 'delete', index: 1, count: 1 }, grid({ '4:0': '=B2*2', '5:0': '=B3*2' }), 'Sheet1');
    expect(recorded(cells)).toEqual([['4:0', '=B2*2', '=B2*2'], ['5:0', '=B3*2', undefined], ['3:0', undefined, '=#REF!*2']]);
    const ranges = structureCells({ axis: 'row', kind: 'delete', index: 1, count: 1 }, grid({ '4:0': '=SUM(B2:B3)', '5:0': '=SUM(B3:B4)' }), 'Sheet1');
    expect(recorded(ranges)[0]).toEqual(['4:0', '=SUM(B2:B3)', '=SUM(B2:B3)']);
  });

  it('has a formula that a sort breaks, also where an equal one takes its place', () => {
    // Row 3 goes up to row 1, where its reference would be above the sheet, and row 5 comes to row 3
    const cells = sortCells([2, 4, 0], [0, 2, 4], 0, 0, grid({ '2:0': '=B2', '4:0': '=B4' }));
    expect(recorded(cells)).toContainEqual(['2:0', '=B2', '=B2']);
  });

  it('leaves out what stays as it is', () => {
    expect(structureCells({ axis: 'row', kind: 'delete', index: 4, count: 1 }, grid({ '0:0': '=B2', '1:0': 'x' }), 'Sheet1')).toEqual([]);
    expect(sortCells([1, 0], [0, 1], 0, 0, grid({ '0:0': 'x', '1:0': 'x' }))).toEqual([]);
  });
});
