/**
 * What a row/column insertion or deletion does to the parts of a sheet that
 * are not formulas: the frozen panes, column widths and the filter. Shared by
 * the grid and the headless `applyOperations()`, so both move them the same way.
 */
import type { SelectionRange } from '../types.js';
import { type StructureChange, shiftIndex } from './references.js';

/**
 * Frozen count on `change.axis` after a row/column insertion or deletion:
 * the freeze line follows the content, as in Excel.
 *
 * @param frozen - The effective frozen count on that axis before the change
 */
export function frozenAfterStructureChange(frozen: number, change: StructureChange): number {
  if (change.kind === 'insert') return change.index < frozen ? frozen + change.count : frozen;
  const overlap = Math.max(0, Math.min(frozen, change.index + change.count) - change.index);
  return frozen - overlap;
}

/** Custom column widths after a column insertion or deletion: they move with their columns. */
export function widthsAfterStructureChange(widths: ReadonlyMap<number, number>, change: StructureChange): Map<number, number> {
  const after = new Map<number, number>();
  for (const [col, width] of widths) {
    const moved = change.axis === 'col' ? shiftIndex(col, change) : col;
    if (moved !== null) after.set(moved, width);
  }
  return after;
}

/** A filter as far as structure changes are concerned: its range, criteria by column and hidden rows. */
export interface MovableFilter<V> {
  range: SelectionRange;
  criteria: Map<number, V>;
  hidden: Set<number>;
}

/**
 * A filter after a row/column insertion or deletion: its range, criteria and
 * hidden rows move with their rows and columns. Null when its header row,
 * or every one of its columns, is deleted.
 */
export function filterAfterStructureChange<V>(filter: MovableFilter<V>, change: StructureChange): MovableFilter<V> | null {
  const { axis, kind, index, count } = change;
  // A position after the change, or null if it was deleted
  const move = (p: number): number | null => shiftIndex(p, change);
  // The last surviving position at or before `p`, for a range end
  const moveEnd = (p: number): number => {
    if (kind === 'insert') return p >= index ? p + count : p;
    return p >= index + count ? p - count : Math.min(p, index - 1);
  };
  const { start, end } = filter.range;
  if (axis === 'row') {
    const header = move(start.row);
    if (header === null) return null;
    const hidden = new Set<number>();
    for (const r of filter.hidden) {
      const moved = move(r);
      if (moved !== null) hidden.add(moved);
    }
    return {
      range: { start: { row: header, col: start.col }, end: { row: moveEnd(end.row), col: end.col } },
      criteria: filter.criteria,
      hidden,
    };
  }
  // Columns: the first surviving column, the last surviving one
  let first = start.col;
  while (first <= end.col && move(first) === null) first++;
  if (first > end.col) return null;
  const criteria = new Map<number, V>();
  for (const [col, values] of filter.criteria) {
    const moved = move(col);
    if (moved !== null) criteria.set(moved, values);
  }
  return {
    range: { start: { row: start.row, col: move(first)! }, end: { row: end.row, col: moveEnd(end.col) } },
    criteria,
    hidden: filter.hidden,
  };
}
