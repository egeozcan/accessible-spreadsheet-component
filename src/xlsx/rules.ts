/** What reading and writing rules, conditional formats and validation, share. */
import type { CellCoord, SelectionRange } from '../types.js';

/** The cell relative references are written for: the first of all the ranges together. */
export function firstCell(ranges: readonly SelectionRange[]): CellCoord {
  let { row, col } = ranges[0].start;
  for (const { start } of ranges) {
    row = Math.min(row, start.row);
    col = Math.min(col, start.col);
  }
  return { row, col };
}
