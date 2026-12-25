import { describe, expect, it } from 'vitest';
import { Chosen } from '../chosen.js';
import { HeldPlaces, type PlaceChange } from '../held-places.js';

const size = { rows: 20, cols: 5 };
const box = (r1: number, c1: number, r2 = r1, c2 = c1) => ({ start: { row: r1, col: c1 }, end: { row: r2, col: c2 } });
const rows = (index: number, count: number, kind: 'insert' | 'delete' = 'insert') => ({ type: 'structure', sheet: 's1', kind, axis: 'row', index, count }) as const;
const cols = (index: number, count: number, kind: 'insert' | 'delete' = 'insert') => ({ type: 'structure', sheet: 's1', kind, axis: 'col', index, count }) as const;

function chosen(range: ReturnType<typeof box>, active = range.start) {
  const places = new HeldPlaces();
  const cells = new Chosen({ range, active }, size, (r) => places.hold('s1', r, { sorted: true, returns: true }), 3);
  return { cells, follow: (change: PlaceChange, n?: number) => places.follow(change, () => 'why', n) };
}

describe('the cells an action was asked for on', () => {
  it('move with what is made before its turn', () => {
    const { cells, follow } = chosen(box(5, 1, 6, 2), { row: 6, col: 2 });
    follow(rows(0, 2));
    follow(cols(0, 1));
    expect(cells.in({ rows: 22, cols: 6 })).toEqual({ range: box(7, 2, 8, 3), active: { row: 8, col: 3 } });
    expect([cells.gone, cells.sheet]).toEqual(['', 's1']);
  });

  it('are still whole rows, or whole columns, when there are more of the others', () => {
    const across = chosen(box(5, 0, 5, 4));
    across.follow(cols(5, 2));
    expect(across.cells.in({ rows: 20, cols: 7 }).range).toEqual(box(5, 0, 5, 6));
    const down = chosen(box(0, 1, 19, 1));
    down.follow(rows(0, 1));
    expect(down.cells.in({ rows: 21, cols: 5 }).range).toEqual(box(0, 1, 20, 1));
  });

  it('are gone with the reason, and there again when that is undone', () => {
    const { cells, follow } = chosen(box(5, 1));
    follow(rows(5, 1, 'delete'), 9);
    expect([cells.gone, cells.columnGone]).toEqual(['why', '']);
    follow(rows(5, 1), 9);
    expect([cells.gone, cells.in(size)]).toEqual(['', { range: box(5, 1), active: { row: 5, col: 1 } }]);
  });

  it('keep the column of an active cell whose row is gone', () => {
    const { cells, follow } = chosen(box(5, 0, 8, 3), { row: 5, col: 2 });
    follow(rows(5, 1, 'delete'));
    expect(cells.in({ rows: 19, cols: 5 })).toEqual({ range: box(5, 0, 7, 3), active: { row: 5, col: 2 } });
    follow(cols(2, 1, 'delete'));
    expect([cells.gone, cells.columnGone]).toEqual(['', 'why']);
  });

  it('are the same only while nothing else was selected', () => {
    const { cells } = chosen(box(5, 1));
    const at = { range: box(5, 1), active: { row: 5, col: 1 } };
    expect(cells.are(at, 's1', 3)).toBe(true);
    expect([cells.are(at, 's1', 4), cells.are(at, 's2', 3), cells.are({ ...at, range: box(5, 1, 6, 1) }, 's1', 3)]).toEqual([false, false, false]);
  });

  it('say when others inserted something among them', () => {
    const { cells, follow } = chosen(box(5, 1, 7, 1));
    for (const [change, unseen] of [[rows(2, 1), false], [rows(6, 1, 'delete'), false], [cols(1, 1), false], [rows(7, 1), true]] as const) {
      follow(change);
      cells.inserted(change);
      expect(cells.unseen).toBe(unseen);
    }
    cells.moveTo({ range: box(1, 1), active: { row: 1, col: 1 } });
    expect(cells.unseen).toBe(false);
  });
});
