import { describe, expect, it } from 'vitest';
import fc from 'fast-check';
import type { CellCoord, SelectionRange, SheetMerge } from '../../types.js';
import { inRange, rangesOverlap, sameRange } from '../../objects/collection.js';
import { type LineRange, lineAxis, normalizeLines } from '../../utils/line-ranges.js';
import { MERGES, MergeIndex, effectiveMerges, sortBlocker } from '../merge.js';
import { type Direction, extendPoint, rangeBetween, stepPoint } from '../navigate.js';

const ROWS = 9;
const COLS = 8;
const range = (r1: number, c1: number, r2: number, c2: number): SelectionRange => ({ start: { row: r1, col: c1 }, end: { row: r2, col: c2 } });
const merge = (id: string, ...at: [number, number, number, number]): SheetMerge => ({ id, range: range(...at) });

const ranges = fc
  .tuple(fc.nat(ROWS - 1), fc.nat(COLS - 1), fc.nat(3), fc.nat(3))
  .map(([row, col, h, w]) => range(row, col, Math.min(ROWS - 1, row + h), Math.min(COLS - 1, col + w)));
const merges = fc
  .array(ranges.filter((r) => !sameRange(r, { start: r.start, end: r.start })), { maxLength: 14 })
  .map((list) => list.map((r, i): SheetMerge => ({ id: `m${String(i).padStart(2, '0')}`, range: r })));
const hidden = (size: number) =>
  fc.array(fc.tuple(fc.nat(size - 1), fc.nat(2)), { maxLength: 3 }).map((list) => normalizeLines(list.map(([from, n]): LineRange => [from, from + n])));
const sheets = fc.record({ list: merges, rows: hidden(ROWS), cols: hidden(COLS) }).map(({ list, rows, cols }) => ({
  list,
  index: new MergeIndex(list, { rows: lineAxis(ROWS, rows), cols: lineAxis(COLS, cols) }),
}));
const DIRECTIONS: Direction[] = ['up', 'down', 'left', 'right'];

describe('stored merges', () => {
  it('grow, shrink and move, and one cell left is no merge', () => {
    const m = merge('a', 2, 1, 3, 2);
    const row = (kind: 'insert' | 'delete', index: number, count = 1) => MERGES.adjust(m, { axis: 'row', kind, index, count }, 'S');
    expect(row('insert', 3)!.range).toEqual(range(2, 1, 4, 2));
    expect(row('insert', 0)!.range).toEqual(range(3, 1, 4, 2));
    expect(row('insert', 4)).toBe(m);
    expect(row('delete', 2)!.range).toEqual(range(2, 1, 2, 2));
    expect(row('delete', 2, 2)).toBeNull();
    const across = merge('b', 0, 0, 0, 1);
    expect(MERGES.adjust(across, { axis: 'col', kind: 'delete', index: 1, count: 1 }, 'S')).toBeNull();
    expect(MERGES.fit(m, 3, 10)!.range).toEqual(range(2, 1, 2, 2));
    expect(MERGES.fit(m, 3, 2)).toBeNull();
  });
});

describe('effectiveMerges()', () => {
  it('leaves out one that overlaps an earlier one in effect', () => {
    const list = [merge('a', 0, 0, 1, 1), merge('b', 1, 1, 2, 2), merge('c', 2, 2, 3, 3)];
    // b loses to a, so c does not lose to b
    expect(effectiveMerges(list).map((m) => m.id)).toEqual(['a', 'c']);
  });

  it('is what going through the list in order gives', () => {
    fc.assert(
      fc.property(merges, (list) => {
        const kept: SheetMerge[] = [];
        for (const m of list) if (!kept.some((k) => rangesOverlap(k.range, m.range))) kept.push(m);
        expect(effectiveMerges(list)).toEqual(kept);
      })
    );
  });

  it('is quick when thousands lie over each other', () => {
    const list = Array.from({ length: 40_000 }, (_, i) => merge(`m${String(i).padStart(5, '0')}`, 0, 0, 1 + (i % 500), 1 + (i % 300)));
    const before = performance.now();
    expect(effectiveMerges(list)).toHaveLength(1);
    expect(performance.now() - before).toBeLessThan(2000);
  });
});

describe('MergeIndex', () => {
  it('tells the anchor, the cell shown and the visible spans', () => {
    const index = new MergeIndex([merge('a', 1, 1, 4, 3)], { rows: lineAxis(10, [[1, 1], [3, 3]]), cols: lineAxis(10, [[1, 1]]) });
    expect(index.mergeAt({ row: 4, col: 2 })).toEqual({
      id: 'a',
      range: range(1, 1, 4, 3),
      anchor: { row: 1, col: 1 },
      display: { row: 2, col: 2 },
      rows: 2,
      cols: 2,
    });
    expect(index.isCovered({ row: 4, col: 3 })).toBe(true);
    expect(index.isCovered({ row: 2, col: 2 })).toBe(false);
    expect(index.mergeAt({ row: 5, col: 2 })).toBeNull();
  });

  it('has nothing to show for a merge that is hidden as a whole', () => {
    const index = new MergeIndex([merge('a', 1, 1, 2, 2)], { rows: lineAxis(10, [[1, 2]]), cols: 10 });
    expect(index.mergeAt({ row: 1, col: 1 })).toMatchObject({ display: null, rows: 0, cols: 0 });
    expect(index.isCovered({ row: 2, col: 2 })).toBe(false);
  });

  it('grows a range until it cuts no merge, and no further', () => {
    fc.assert(
      fc.property(sheets, ranges, ({ index, list }, r) => {
        const grown = index.growRange(r);
        const inside = (a: SelectionRange, b: SelectionRange) => inRange(b, a.start.row, a.start.col) && inRange(b, a.end.row, a.end.col);
        expect(inside(r, grown)).toBe(true);
        for (const m of effectiveMerges(list)) if (rangesOverlap(m.range, grown)) expect(inside(m.range, grown)).toBe(true);
        // The smallest: taking the merges in one by one never needs more
        let least = r;
        for (let more = true; more; ) {
          more = false;
          for (const m of effectiveMerges(list)) {
            if (!rangesOverlap(m.range, least) || inside(m.range, least)) continue;
            least = rangeBetween(
              { row: Math.min(least.start.row, m.range.start.row), col: Math.min(least.start.col, m.range.start.col) },
              { row: Math.max(least.end.row, m.range.end.row), col: Math.max(least.end.col, m.range.end.col) }
            );
            more = true;
          }
        }
        expect(grown).toEqual(least);
      })
    );
  });

  it('has a whole merged column as one entry', () => {
    const index = new MergeIndex([merge('a', 0, 2, 1_048_575, 2)], { rows: 1_048_576, cols: 100 });
    expect(index.mergeAt({ row: 900_000, col: 2 })).toMatchObject({ rows: 1_048_576, cols: 1 });
    expect(index.intersecting(range(500, 0, 600, 5))).toHaveLength(1);
  });
});

describe('moving over merges', () => {
  it('comes out of a merged title in the column it was entered from', () => {
    const index = new MergeIndex([merge('a', 1, 0, 1, 3)], { rows: 5, cols: 5 });
    const inTitle = stepPoint(index, { row: 0, col: 2 }, 'down')!;
    expect(index.displayOf(inTitle)).toEqual({ row: 1, col: 0 });
    expect(stepPoint(index, inTitle, 'down')).toEqual({ row: 2, col: 2 });
    expect(stepPoint(index, inTitle, 'right')).toEqual({ row: 1, col: 4 });
    expect(stepPoint(index, inTitle, 'left')).toBeNull();
  });

  it('ends every walk on a visible cell: a merge as it is shown, or one that no merge covers', () => {
    fc.assert(
      fc.property(sheets, fc.nat(ROWS - 1), fc.nat(COLS - 1), fc.array(fc.constantFrom(...DIRECTIONS), { maxLength: 40 }), ({ index }, row, col, walk) => {
        const first = { row: index.rows.isHidden(row) ? index.rows.next(-1, 1) : row, col: index.cols.isHidden(col) ? index.cols.next(-1, 1) : col };
        let point: CellCoord = first;
        for (const direction of walk) {
          point = stepPoint(index, point, direction) ?? point;
          const shown = index.displayOf(point);
          expect(index.rows.isHidden(shown.row) || index.cols.isHidden(shown.col)).toBe(false);
          expect(index.isCovered(shown)).toBe(false);
        }
      })
    );
  });

  it('reaches every visible cell from the first one', () => {
    fc.assert(
      fc.property(sheets, ({ index }) => {
        const key = ({ row, col }: CellCoord) => `${row}:${col}`;
        const start = { row: index.rows.next(-1, 1), col: index.cols.next(-1, 1) };
        const seen = new Map([[key(start), start]]);
        for (const point of seen.values()) {
          for (const direction of DIRECTIONS) {
            const next = stepPoint(index, point, direction);
            if (next && !seen.has(key(next))) seen.set(key(next), next);
          }
        }
        const shown = new Set([...seen.values()].map((p) => key(index.displayOf(p))));
        for (let row = 0; row < ROWS; row++) {
          for (let col = 0; col < COLS; col++) {
            if (index.rows.isHidden(row) || index.cols.isHidden(col)) continue;
            expect(shown).toContain(key(index.displayOf({ row, col })));
          }
        }
      }),
      { numRuns: 400 }
    );
  });

  it('extends a selection to another one that cuts no merge, or stays', () => {
    fc.assert(
      fc.property(sheets, fc.array(fc.constantFrom(...DIRECTIONS), { maxLength: 20 }), ({ index }, keys) => {
        const anchor = { row: index.rows.next(-1, 1), col: index.cols.next(-1, 1) };
        let head: CellCoord = anchor;
        for (const direction of keys) {
          const before = index.growRange(rangeBetween(anchor, head));
          const next = extendPoint(index, anchor, head, direction);
          if (next) expect(index.growRange(rangeBetween(anchor, next))).not.toEqual(before);
          head = next ?? head;
        }
      })
    );
  });
});

describe('sortBlocker()', () => {
  const blocker = (list: SheetMerge[], r: SelectionRange) => sortBlocker(new MergeIndex(list, { rows: 20, cols: 10 }), r)?.id;

  it('allows rows that are all merged alike', () => {
    expect(blocker([], range(1, 0, 3, 3))).toBeUndefined();
    expect(blocker([merge('a', 1, 0, 1, 1), merge('b', 2, 0, 2, 1), merge('c', 3, 0, 3, 1)], range(1, 0, 3, 3))).toBeUndefined();
  });

  it('names a merge over rows, one half outside and one that other rows lack', () => {
    expect(blocker([merge('a', 1, 0, 2, 0)], range(1, 0, 3, 3))).toBe('a');
    expect(blocker([merge('a', 1, 0, 1, 1)], range(1, 1, 1, 3))).toBe('a');
    expect(blocker([merge('a', 1, 0, 1, 1)], range(1, 0, 3, 3))).toBe('a');
    expect(blocker([merge('a', 1, 0, 1, 1), merge('b', 2, 1, 2, 2)], range(1, 0, 2, 3))).toBe('b');
  });
});
