/**
 * Copying cells and telling stored from computed: shared by the grid, the
 * headless workbook and the workbook JSON.
 */
import { mergeBorders } from '../formats/borders.js';
import { type CellData, keepsEmptyCell, keptCellFlags, parseKey } from '../types.js';

/** A copy of a cell that shares no objects with it (its format included). */
export function cloneCell(cell: CellData): CellData {
  const copy: CellData = { ...cell };
  if (cell.format) {
    copy.format = { ...cell.format };
    if (cell.format.numberFormat) {
      copy.format.numberFormat = { ...cell.format.numberFormat };
    }
    if (cell.format.borders) copy.format.borders = mergeBorders(cell.format.borders, null);
  }
  return copy;
}

/** Whether a cell shows something: a value of its own, or one spilled into it by another cell's formula. */
export function hasContent(cell: CellData | undefined): cell is CellData {
  return cell !== undefined && (cell.rawValue !== '' || cell.spilledFrom !== undefined);
}

/**
 * The part of a cell that is stored rather than computed. A cell that only
 * shows a spilled value is nothing (or just its format): sorting, inserting
 * rows and replacing the data must not carry spilled values around, since the
 * formula that spills them recomputes them.
 */
export function storedCell(cell: CellData | undefined): CellData | undefined {
  if (!cell || cell.spilledFrom === undefined || cell.rawValue !== '') return cell;
  if (!keepsEmptyCell(cell)) return undefined;
  return { rawValue: '', displayValue: '', type: 'text', ...keptCellFlags(cell) };
}

/** The rows and columns a sheet needs to hold every cell in `data` (0 by 0 when it has none). */
export function cellsExtent(data: Iterable<[string, CellData]>): { rows: number; cols: number } {
  let rows = 0;
  let cols = 0;
  for (const [key] of data) {
    const { row, col } = parseKey(key);
    rows = Math.max(rows, row + 1);
    cols = Math.max(cols, col + 1);
  }
  return { rows, cols };
}

/**
 * The size of a sheet replaced by `data`: as given, or as it was where not
 * given, and never smaller than `data` needs (a cell is never outside its sheet).
 */
export function sheetSizeFor(
  data: Iterable<[string, CellData]>,
  current: { rows: number; cols: number },
  given: { rows?: number; cols?: number } = {}
): { rows: number; cols: number } {
  const extent = cellsExtent(data);
  const pick = (value: number | undefined, was: number) =>
    Math.max(1, value === undefined || !Number.isFinite(value) ? was : Math.round(value));
  return {
    rows: Math.max(extent.rows, pick(given.rows, current.rows)),
    cols: Math.max(extent.cols, pick(given.cols, current.cols)),
  };
}
