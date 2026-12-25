import { describe, expect, it } from 'vitest';
import fc from 'fast-check';
import type { SelectionRange } from '../../types.js';
import { rangeWithout, rangesOverlap, withObject, withObjects, withoutObject } from '../collection.js';
import { RangeIndex } from '../range-index.js';

const range = (max = 40) =>
  fc.tuple(fc.nat(max), fc.nat(max), fc.nat(5), fc.nat(5)).map(
    ([row, col, h, w]): SelectionRange => ({ start: { row, col }, end: { row: row + h, col: col + w } })
  );

describe('withObjects()', () => {
  const object = fc.record({ id: fc.constantFrom('a', 'b', 'c', 'd', 'e'), n: fc.nat(2) });

  it('is many withObject() and withoutObject() at once', () => {
    fc.assert(
      fc.property(fc.uniqueArray(object, { selector: (o) => o.id }), fc.uniqueArray(object, { selector: (o) => o.id }), fc.subarray(['a', 'b', 'c']), (start, set, gone) => {
        const list = start.sort((a, b) => (a.id < b.id ? -1 : 1));
        let want: readonly { id: string; n: number }[] = list;
        for (const id of gone) want = withoutObject(want, id);
        for (const o of set) want = withObject(want, o);
        const got = withObjects(list, set, gone);
        expect(got).toEqual(want);
        if (gone.length === 0 && want === list) expect(got).toBe(list);
      })
    );
  });
});

describe('rangeWithout()', () => {
  it('gives disjoint parts with exactly the cells outside the cut', () => {
    fc.assert(
      fc.property(range(8), range(8), (r, cut) => {
        const parts = rangeWithout(r, cut);
        const inside = (p: SelectionRange, row: number, col: number) => rangesOverlap(p, { start: { row, col }, end: { row, col } });
        for (let row = 0; row < 14; row++) {
          for (let col = 0; col < 14; col++) {
            expect(parts.filter((p) => inside(p, row, col)).length).toBe(inside(r, row, col) && !inside(cut, row, col) ? 1 : 0);
          }
        }
      })
    );
  });
});

describe('RangeIndex', () => {
  it('finds what going through all of them finds', () => {
    fc.assert(
      fc.property(fc.array(range(), { maxLength: 80 }), range(), fc.integer({ min: 0, max: 80 }), (ranges, window, some) => {
        const want = ranges.flatMap((r, i) => (rangesOverlap(r, window) ? [i] : []));
        const found: number[] = [];
        new RangeIndex(ranges).forEachIn(window, (i) => void found.push(i));
        expect(found.sort((a, b) => a - b)).toEqual(want);
        // Started empty, it knows those that were added
        const index = new RangeIndex(ranges, true);
        expect(index.anyIn(window)).toBe(-1);
        const part: number[] = [];
        for (let i = 0; i < Math.min(some, ranges.length); i++) index.add(i);
        index.forEachIn(window, (i) => void part.push(i));
        expect(part.sort((a, b) => a - b)).toEqual(want.filter((i) => i < some));
      })
    );
  });

  it('is quick with many ranges, whole columns among them', () => {
    const ranges = Array.from({ length: 40_000 }, (_, i): SelectionRange =>
      i % 100 === 0
        ? { start: { row: 0, col: 1000 + i }, end: { row: 1_048_575, col: 1000 + i } }
        : { start: { row: i * 3, col: i % 7 }, end: { row: i * 3 + 1, col: (i % 7) + 2 } }
    );
    const index = new RangeIndex(ranges);
    const before = performance.now();
    for (let i = 0; i < 40_000; i++) expect(index.at(i * 3, i % 7) >= 0 || i % 100 === 0).toBe(true);
    expect(performance.now() - before).toBeLessThan(3000);
  });
});
