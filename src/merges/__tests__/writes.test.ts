import { describe, expect, it } from 'vitest';
import type { SelectionRange, SheetMerge, SheetTable } from '../../types.js';
import type { SheetView, WorkbookView } from '../../objects/command.js';
import { lineAxis } from '../../utils/line-ranges.js';
import { MergeIndex } from '../merge.js';
import { copiedMerges, cutMerge, ontoMerges, placeMerges, repeatedMerges, withoutCovered } from '../writes.js';

const range = (r1: number, c1: number, r2: number, c2: number): SelectionRange => ({ start: { row: r1, col: c1 }, end: { row: r2, col: c2 } });
const merge = (id: string, ...at: [number, number, number, number]): SheetMerge => ({ id, range: range(...at) });
const index = (list: SheetMerge[], hiddenRows: Array<[number, number]> = []) => new MergeIndex(list, { rows: lineAxis(20, hiddenRows), cols: lineAxis(10, []) });

describe('ontoMerges()', () => {
  const merges = index([merge('m', 1, 0, 3, 1)], [[1, 1]]);

  it('puts a value for the cell that is shown into the first one', () => {
    expect(ontoMerges(merges, [{ id: '2:0', value: 'x' }])).toEqual({ updates: [{ id: '1:0', value: 'x' }] });
    expect(ontoMerges(merges, [{ id: '1:0', value: 'x' }, { id: '5:5', value: 'y' }])).toEqual({ updates: [{ id: '1:0', value: 'x' }, { id: '5:5', value: 'y' }] });
  });

  it('leaves blanks for covered cells out, and says which merge a value would go under', () => {
    expect(ontoMerges(merges, [{ id: '1:0', value: 'x' }, { id: '1:1', value: '' }])).toEqual({ updates: [{ id: '1:0', value: 'x' }] });
    expect(ontoMerges(merges, [{ id: '2:1', value: 'x' }])).toEqual({ blocked: merge('m', 1, 0, 3, 1) });
    // The first cell has its own value here: what is for the shown one would be lost
    expect(ontoMerges(merges, [{ id: '1:0', value: 'x' }, { id: '2:0', value: 'y' }])).toHaveProperty('blocked');
  });
});

it('finds the merge a range cuts', () => {
  const merges = index([merge('a', 0, 0, 0, 1), merge('b', 2, 0, 3, 0)]);
  expect(cutMerge(merges, range(0, 0, 3, 1))).toBeNull();
  expect(cutMerge(merges, range(0, 0, 2, 1))!.id).toBe('b');
  expect(cutMerge(merges, range(0, 1, 0, 5))!.id).toBe('a');
});

it('blanks what new merges cover', () => {
  const values = ['0:0', '0:1', '1:0'].map((id) => ({ id, value: id }));
  expect(withoutCovered(values, [range(0, 0, 0, 1)]).map((u) => u.value)).toEqual(['0:0', '', '1:0']);
});

describe('placeMerges()', () => {
  const view = (merges: SheetMerge[], tables: SheetTable[] = []): WorkbookView => ({ sheet: (id: string) => (id === 's' ? ({ objects: () => ({ merges, tables }) } as unknown as SheetView) : undefined) }) as WorkbookView;
  const place = (merges: SheetMerge[], area: SelectionRange, ranges: SelectionRange[], cut?: SheetMerge[], tables?: SheetTable[]) =>
    placeMerges('s', area, ranges, () => 'n', cut ? { sheet: 's', merges: cut } : null)
      .plan(view(merges, tables))
      ?.map((op) => (op.type === 'setObject' ? `+${op.object.id}` : op.type === 'removeObject' ? `-${op.id}` : op.type)) ?? null;

  it('replaces the merges of the area, and keeps the ones that are the same', () => {
    expect(place([merge('a', 0, 0, 0, 1), merge('b', 1, 0, 1, 1)], range(0, 0, 1, 1), [range(0, 0, 0, 1)])).toEqual(['-b']);
    expect(place([merge('a', 0, 0, 0, 1)], range(0, 0, 1, 1), [range(0, 0, 1, 0)])).toEqual(['-a', '+n']);
    expect(place([merge('a', 0, 0, 0, 1)], range(0, 0, 1, 1), [range(0, 0, 0, 1)])).toBeNull();
    expect(place([merge('a', 5, 0, 5, 1)], range(0, 0, 1, 1), [])).toBeNull();
  });

  it('takes cut ones from where they were, unless they changed since', () => {
    const a = merge('a', 5, 0, 5, 1);
    expect(place([a], range(0, 0, 0, 1), [range(0, 0, 0, 1)], [a])).toEqual(['-a', '+n']);
    expect(place([merge('a', 6, 0, 6, 1)], range(0, 0, 0, 1), [range(0, 0, 0, 1)], [a])).toEqual(['+n']);
  });

  it('leaves out those over a table', () => {
    const table = { range: range(0, 0, 3, 3) } as SheetTable;
    expect(place([], range(0, 0, 0, 1), [range(0, 0, 0, 1)], undefined, [table])).toBeNull();
  });
});

it('copies the merges that are whole in the range, without hidden rows', () => {
  const merges = index([merge('a', 1, 0, 3, 1), merge('b', 4, 0, 5, 0)]);
  expect(copiedMerges(merges, range(0, 0, 4, 2), [0, 2, 3, 4])).toEqual([{ at: { row: 2, col: 0 }, rows: 2, cols: 2, merge: merge('a', 1, 0, 3, 1) }]);
});

describe('repeatedMerges()', () => {
  it('repeats them both ways from the lines filled from, whole ones only', () => {
    const at = (list: SelectionRange[]) => list.map(({ start, end }) => `${start.row}:${end.row}`);
    expect(at(repeatedMerges([range(4, 0, 5, 0)], [4, 5], [4, 5, 6, 7, 8], 'row'))).toEqual(['6:7']);
    expect(at(repeatedMerges([range(4, 0, 5, 0)], [4, 5], [0, 1, 2, 3, 4, 5], 'row'))).toEqual(['0:1', '2:3']);
    // Past a hidden row
    expect(at(repeatedMerges([range(0, 0, 0, 2)], [0], [0, 2, 3], 'row'))).toEqual(['2:2', '3:3']);
    // One line of several merged into one cell is no merge
    expect(repeatedMerges([range(0, 0, 1, 0)], [0], [0, 2], 'row')).toEqual([]);
  });
});
