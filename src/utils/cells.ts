/**
 * Copying cells and telling stored from computed: shared by the grid, the
 * headless workbook and the workbook JSON.
 */
import { type CellData, keepsEmptyCell, keptCellFlags } from '../types.js';

/** A copy of a cell that shares no objects with it (its format included). */
export function cloneCell(cell: CellData): CellData {
  const copy: CellData = { ...cell };
  if (cell.format) {
    copy.format = { ...cell.format };
    if (cell.format.numberFormat) {
      copy.format.numberFormat = { ...cell.format.numberFormat };
    }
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
