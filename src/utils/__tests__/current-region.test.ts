import { describe, expect, it } from 'vitest';
import fc from 'fast-check';
import { currentRegion } from '../current-region.js';

describe('currentRegion', () => {
  it('finds the same rectangle as including all neighboring cells until it stops growing', () => {
    const index = fc.integer({ min: 0, max: 7 });
    fc.assert(fc.property(index, index, fc.array(fc.tuple(index, index)), (row, col, points) => {
      const filled = (r: number, c: number) => points.some(([y, x]) => y === r && x === c);
      const start = { row, col };
      const end = { row, col };
      let changed: boolean;
      do {
        changed = false;
        for (const [r, c] of points) {
          if (r < start.row - 1 || r > end.row + 1 || c < start.col - 1 || c > end.col + 1) continue;
          if (r >= start.row && r <= end.row && c >= start.col && c <= end.col) continue;
          start.row = Math.min(start.row, r);
          start.col = Math.min(start.col, c);
          end.row = Math.max(end.row, r);
          end.col = Math.max(end.col, c);
          changed = true;
        }
      } while (changed);
      const empty = start.row === end.row && start.col === end.col && !filled(row, col);
      expect(currentRegion(row, col, 8, 8, filled)).toEqual(empty ? null : { start, end });
    }), { numRuns: 500 });
  });

  it('only needs linear work for a tall table with empty columns on either side', () => {
    const height = 4000;
    let probes = 0;
    const range = currentRegion(0, 1, height, 5, (_row, col) => {
      probes++;
      return col >= 1 && col <= 3;
    });
    expect(range).toEqual({ start: { row: 0, col: 1 }, end: { row: height - 1, col: 3 } });
    expect(probes).toBeLessThan(10 * height);
  });
});
