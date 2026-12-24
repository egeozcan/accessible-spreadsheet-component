import { describe, expect, it } from 'vitest';
import { type SelectionRange, refToCoord } from '../../types.js';
import { counter, oneSheet, run, workbookView } from '../../objects/__tests__/view.js';
import { mergeCells, mergeProblem, unmergeCells, valuesLost } from '../commands.js';
import { TABLES } from '../../tables/table.js';
import { tableRangeProblem } from '../../tables/commands.js';

const at = (ref: string): SelectionRange => {
  const [a, b = a] = ref.split(':');
  return { start: refToCoord(a), end: refToCoord(b) };
};
const table = { ...TABLES.fit({ id: 't', name: 'T', range: at('D1:E3'), totalsRow: false, style: { name: 'blue', bandedRows: true, bandedColumns: false, firstColumn: false, lastColumn: false } }, 20, 10)! };

describe('merging', () => {
  const wb = oneSheet({ cells: { '0:0': { rawValue: 'a' }, '0:1': { rawValue: 'b' }, '1:1': { rawValue: 'c' }, '3:0': { rawValue: 'd' } } });

  it('keeps the first value, clears the others and says how many', () => {
    expect(valuesLost(workbookView(wb), 's', at('A1:B2'))).toBe(2);
    const { sheets } = run(wb, mergeCells('s', at('A1:B2'), {}, counter()));
    expect(sheets[0].merges).toEqual([{ id: 'n1', range: at('A1:B2') }]);
    expect(sheets[0].cells).toEqual({ '0:0': { rawValue: 'a' }, '3:0': { rawValue: 'd' } });
  });

  it('moves the first value to the top left cell, with its format but not its borders', () => {
    const later = oneSheet({ cells: { '1:1': { rawValue: '=C1', format: { bold: true, borders: { top: { style: 'thin' } } } } } });
    expect(valuesLost(workbookView(later), 's', at('A1:B2'))).toBe(0);
    const { sheets } = run(later, mergeCells('s', at('A1:B2'), { center: true }, counter()));
    expect(sheets[0].cells['0:0']).toEqual({ rawValue: '=C1', format: { bold: true, textAlign: 'center' } });
    expect(sheets[0].cells['1:1']).toMatchObject({ rawValue: '', format: { borders: { top: { style: 'thin' } } } });
  });

  it('merges each row across', () => {
    const { sheets } = run(wb, mergeCells('s', at('A1:B2'), { across: true }, counter()));
    expect(sheets[0].merges!.map((m) => m.range)).toEqual([at('A1:B1'), at('A2:B2')]);
    expect(sheets[0].cells['1:0'].rawValue).toBe('c');
    expect(valuesLost(workbookView(wb), 's', at('A1:B2'), { across: true })).toBe(1);
  });

  it('takes the place of the merges it touches, those that lost to another too', () => {
    const merged = oneSheet({ merges: [{ id: 'a', range: at('B2:C2') }, { id: 'b', range: at('C2:D2') }, { id: 'c', range: at('H1:H2') }] });
    const { sheets } = run(merged, mergeCells('s', at('A1:B2'), {}, counter()));
    expect(sheets[0].merges).toEqual([{ id: 'c', range: at('H1:H2') }, { id: 'n1', range: at('A1:C2') }]);
  });

  it('is refused for one cell, outside the sheet and over a table, as a table is over it', () => {
    const view = workbookView(oneSheet({ tables: [table], merges: [{ id: 'm', range: at('A1:B2') }] }));
    expect(mergeProblem(view, 's', at('H1'))).toBe('single');
    expect(mergeProblem(view, 's', at('H1:H3'), { across: true })).toBe('single');
    expect(mergeProblem(view, 's', at('H1:H21'))).toBe('outside');
    expect(mergeProblem(view, 's', at('C1:D1'))).toBe('table');
    expect(mergeProblem(view, 's', at('F1:G1'))).toBeNull();
    expect(mergeCells('s', at('C1:D1'), {}, counter()).plan(view)).toBeNull();
    expect(tableRangeProblem(view, 's', at('A2:C4'))).toBe('merged');
  });

  it('unmerges every merge with a cell in the range, and has nothing to do elsewhere', () => {
    const merged = oneSheet({ merges: [{ id: 'a', range: at('A1:B2') }, { id: 'b', range: at('D1:D2') }] });
    expect(run(merged, unmergeCells('s', at('B2:C9'))).sheets[0].merges).toEqual([{ id: 'b', range: at('D1:D2') }]);
    expect(unmergeCells('s', at('F1')).plan(workbookView(merged))).toBeNull();
  });

  it('follows rows inserted before it is made', () => {
    const moved = mergeCells('s', at('A3:B4'), {}, counter()).follow!('s', { axis: 'row', kind: 'insert', index: 0, count: 2 })!;
    expect(run(wb, moved).sheets[0].merges![0].range).toEqual(at('A5:B6'));
    expect(unmergeCells('s', at('A3:B4')).follow!('s', { axis: 'row', kind: 'delete', index: 2, count: 2 })).toBeNull();
  });
});
