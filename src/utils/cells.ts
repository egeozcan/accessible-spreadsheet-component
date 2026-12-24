/**
 * Copying cells and telling stored from computed: shared by the grid, the
 * headless workbook and the workbook JSON.
 */
import { mergeBorders } from '../formats/borders.js';
import { type CellBorders, type CellData, type CellFormat, type SelectionRange, cellKey, keepsEmptyCell, keptCellFlags, parseKey } from '../types.js';
import { MAX_COLS, MAX_ROWS } from '../engine/parser.js';
import { jsonClone } from './json.js';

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

/** A cell's format without its borders; undefined when nothing is left. */
export function formatWithoutBorders(format: CellFormat | undefined): CellFormat | undefined {
  if (!format?.borders) return format && Object.keys(format).length > 0 ? format : undefined;
  const { borders: _borders, ...rest } = format;
  return Object.keys(rest).length > 0 ? rest : undefined;
}

/**
 * A cell's format after a write of its parts, as a copy: `format` (all but
 * the borders) and `borders`, each left as it is when undefined and removed
 * when null. Undefined when nothing is left.
 */
export function writtenFormat(
  format: CellFormat | undefined,
  write: { format?: CellFormat | null; borders?: CellBorders | null }
): CellFormat | undefined {
  const borders = write.borders === undefined ? (write.format?.borders ?? format?.borders) : write.borders;
  const rest = formatWithoutBorders(write.format === undefined ? format : (write.format ?? undefined));
  const out: CellFormat = { ...rest, ...(borders && Object.keys(borders).length > 0 ? { borders } : {}) };
  return Object.keys(out).length > 0 ? jsonClone(out) : undefined;
}

/**
 * The cell a sort puts in a place: what moved there, with the borders of the
 * place, which stay as in Excel. Undefined when there is nothing to store.
 * `blank` makes the cell for borders alone.
 */
export function sortedCell<T extends { rawValue: string; format?: CellFormat }>(
  moved: T | undefined,
  inPlace: T | undefined,
  blank: () => T
): T | undefined {
  const borders = inPlace?.format?.borders;
  if (moved?.format?.borders === borders) return moved;
  const { format: _format, ...cell } = moved ?? blank();
  const format = writtenFormat(moved?.format, { borders: borders ?? null });
  if (!format && !moved) return undefined;
  return { ...cell, ...(format ? { format } : {}) } as T;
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
    rows: Math.min(MAX_ROWS, Math.max(extent.rows, pick(given.rows, current.rows))),
    cols: Math.min(MAX_COLS, Math.max(extent.cols, pick(given.cols, current.cols))),
  };
}

/** The keys of all cells of a range, row by row. */
export function keysOf({ start, end }: SelectionRange): string[] {
  const keys: string[] = [];
  for (let r = start.row; r <= end.row; r++) for (let c = start.col; c <= end.col; c++) keys.push(cellKey(r, c));
  return keys;
}
