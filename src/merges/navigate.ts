/**
 * Moving over merged cells. Where the user is, is a *point*: a visible cell,
 * which may be covered by a merge. The merge is what is shown and active
 * (`MergeIndex.displayOf(point)`), and the point remembers the row and the
 * column it was entered on, so that going down through a merged title comes
 * out in the column it was entered from.
 */
import type { CellCoord, SelectionRange } from '../types.js';
import { sameRange } from '../objects/collection.js';
import type { MergeIndex } from './merge.js';

export type Direction = 'up' | 'down' | 'left' | 'right';

/** One visible cell or merge further, or null at the edge of the sheet. */
export function stepPoint(merges: MergeIndex, point: CellCoord, direction: Direction): CellCoord | null {
  const { start, end } = merges.mergeAt(point)?.range ?? { start: point, end: point };
  switch (direction) {
    case 'up':
      return at(merges.rows.next(start.row, -1), point.col);
    case 'down':
      return at(merges.rows.next(end.row, 1), point.col);
    case 'left':
      return at(point.row, merges.cols.next(start.col, -1));
    case 'right':
      return at(point.row, merges.cols.next(end.col, 1));
  }
}

function at(row: number, col: number): CellCoord | null {
  return row < 0 || col < 0 ? null : { row, col };
}

export function rangeBetween(a: CellCoord, b: CellCoord): SelectionRange {
  return {
    start: { row: Math.min(a.row, b.row), col: Math.min(a.col, b.col) },
    end: { row: Math.max(a.row, b.row), col: Math.max(a.col, b.col) },
  };
}

/**
 * Where the moving end of a selection goes with Shift and an arrow: on until
 * the selection, grown over the merges it would cut, is another one. Null
 * when there is nowhere to go.
 */
export function extendPoint(merges: MergeIndex, anchor: CellCoord, head: CellCoord, direction: Direction): CellCoord | null {
  const before = merges.growRange(rangeBetween(anchor, head));
  for (let next = stepPoint(merges, head, direction); next; next = stepPoint(merges, next, direction)) {
    if (!sameRange(merges.growRange(rangeBetween(anchor, next)), before)) return next;
  }
  return null;
}
