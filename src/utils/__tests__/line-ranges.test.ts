import { describe, expect, it } from 'vitest';
import fc from 'fast-check';
import {
  type LineRange,
  addLines,
  hasLine,
  lineAxis,
  linesOf,
  normalizeLines,
  removeLines,
  withoutLineChange,
} from '../line-ranges.js';
import { linesAfterStructureChange } from '../structure.js';
import { type StructureChange, shiftIndex } from '../references.js';

const SIZE = 30;
const toSet = (lines: readonly LineRange[]) =>
  new Set(lines.flatMap(([from, to]) => Array.from({ length: to - from + 1 }, (_, i) => from + i)));
const sorted = (set: Iterable<number>) => [...set].sort((a, b) => a - b);

const pairs = fc.array(
  fc.tuple(fc.nat(SIZE - 1), fc.nat(6)).map(([from, n]): LineRange => [from, Math.min(SIZE - 1, from + n)]),
  { maxLength: 6 }
);
const lines = pairs.map(normalizeLines);

describe('lists of lines', () => {
  it('are sorted, disjoint and never touch', () => {
    fc.assert(
      fc.property(pairs, (list) => {
        const out = normalizeLines(list);
        expect(sorted(toSet(out))).toEqual(sorted(toSet(list)));
        out.forEach(([from, to], i) => {
          expect(from).toBeLessThanOrEqual(to);
          if (i > 0) expect(from).toBeGreaterThan(out[i - 1][1] + 1);
        });
        expect(linesOf(sorted(toSet(list)))).toEqual(out);
      })
    );
  });

  it('add, remove and look up as sets do', () => {
    fc.assert(
      fc.property(lines, pairs, (list, change) => {
        const [a, b] = [toSet(list), toSet(change)];
        expect(sorted(toSet(addLines(list, change)))).toEqual(sorted(new Set([...a, ...b])));
        const rest = removeLines(list, change);
        expect(sorted(toSet(rest))).toEqual(sorted(a).filter((i) => !b.has(i)));
        expect(normalizeLines(rest)).toEqual(rest);
        for (let i = 0; i < SIZE; i++) expect(hasLine(list, i)).toBe(a.has(i));
      })
    );
  });

  it('take back a change without touching what others did since', () => {
    // Hidden 2 to 4; then a co-editor hid 8 and 9 and showed 3
    const change = { before: [[0, 0]] as LineRange[], after: [[0, 0], [2, 4]] as LineRange[] };
    expect(withoutLineChange([[0, 0], [2, 2], [4, 4], [8, 9]], change)).toEqual([[0, 0], [8, 9]]);
    // Shown 5 to 6: they are hidden again
    expect(withoutLineChange([[1, 1]], { before: [[5, 6]], after: [] })).toEqual([[1, 1], [5, 6]]);
  });

  it('move with inserted and deleted lines, which come in shown', () => {
    const changes = fc.record({ kind: fc.constantFrom('insert' as const, 'delete' as const), index: fc.nat(SIZE), count: fc.integer({ min: 1, max: 8 }) });
    fc.assert(
      fc.property(lines, changes, (list, { kind, index, count }) => {
        const change: StructureChange = { axis: 'row', kind, index, count };
        const want = sorted(toSet(list)).flatMap((i) => shiftIndex(i, change) ?? []);
        const after = linesAfterStructureChange(list, change);
        expect(sorted(toSet(after))).toEqual(want);
        expect(normalizeLines(after)).toEqual(after);
      })
    );
  });
});

describe('an axis with hidden lines', () => {
  it('steps and counts over them', () => {
    fc.assert(
      fc.property(lines, (list) => {
        const axis = lineAxis(SIZE, list);
        const all = Array.from({ length: SIZE }, (_, i) => i);
        const visible = all.filter((i) => !axis.isHidden(i));
        expect(visible.length).toBeGreaterThan(0);
        if (toSet(list).size < SIZE) expect(visible).toEqual(all.filter((i) => !toSet(list).has(i)));
        for (const i of [...all, SIZE]) {
          expect(axis.next(i, 1)).toBe(visible.find((v) => v > i) ?? -1);
          expect(axis.next(i, -1)).toBe([...visible].reverse().find((v) => v < i) ?? -1);
          expect(axis.visibleIndex(i)).toBe(visible.filter((v) => v < i).length);
        }
      })
    );
  });

  it('shows the first line when all are hidden', () => {
    expect(lineAxis(5, [[0, 4]]).isHidden(0)).toBe(false);
    expect(lineAxis(5, [[0, 9]]).isHidden(1)).toBe(true);
    expect(lineAxis(1, [[0, 0]]).isHidden(0)).toBe(false);
  });
});
