/** Canonical filter matching shared by the grid and saved workbooks in Node. */
import { type CellArray, type CellData, type GridData, type SelectionRange, cellKey, parseKey } from '../types.js';
import { localArrayItemText } from './display.js';

/** Every single value in an array, going into nested arrays. */
export function arrayScalars(
  array: CellArray,
  out: Array<string | number | boolean | null> = []
): Array<string | number | boolean | null> {
  for (const item of array.values) {
    if (item !== null && typeof item === 'object') arrayScalars(item, out);
    else out.push(item);
  }
  return out;
}

/** Lists match any item. Other cells match the displayed text, including number formatting. */
export function filterCellMatches(cell: CellData | undefined, values: Set<string>, text = cell?.displayValue ?? ''): boolean {
  if (cell?.array) return arrayScalars(cell.array).some((item) => values.has(localArrayItemText(item, null)));
  return values.has(text);
}

/**
 * Work in time bounded by the rows plus the stored cells, even for a
 * whole-sheet filter with 16,384 criteria. Check a row only against the
 * criterion columns it has cells in. Every other column is blank there.
 *
 * @param textOf - What a cell shows, for cells whose `displayValue` is without their number format
 */
export function filteredRows(
  data: GridData,
  rows: number,
  range: SelectionRange,
  criteria: Map<number, Set<string>>,
  textOf?: (key: string, cell: CellData) => string
): Set<number> {
  const hidden = new Set<number>();
  if (criteria.size > 0) {
    const first = range.start.row + 1;
    const last = Math.min(range.end.row, rows - 1);
    let blankRejecting = 0;
    for (const values of criteria.values()) if (!values.has('')) blankRejecting++;
    // The criterion columns each row has a cell in
    // (a set: a loaded workbook may hold the same cell under two keys, `1:0` and `01:0`)
    const stored = new Map<number, Set<number>>();
    for (const key of data.keys()) {
      const { row, col } = parseKey(key);
      if (row < first || row > last || !criteria.has(col)) continue;
      const cols = stored.get(row);
      if (cols) cols.add(col);
      else stored.set(row, new Set([col]));
    }
    for (let r = first; r <= last; r++) {
      const cols = stored.get(r);
      if (!cols) {
        if (blankRejecting > 0) hidden.add(r);
        continue;
      }
      // Criterion columns that refuse a blank and that this row has no cell in
      let blankMisses = blankRejecting;
      let matches = true;
      for (const col of cols) {
        const values = criteria.get(col)!;
        if (!values.has('')) blankMisses--;
        const key = cellKey(r, col);
        const cell = data.get(key);
        if (!filterCellMatches(cell, values, cell && textOf?.(key, cell))) {
          matches = false;
          break;
        }
      }
      if (!matches || blankMisses > 0) hidden.add(r);
    }
  }
  return hidden;
}
