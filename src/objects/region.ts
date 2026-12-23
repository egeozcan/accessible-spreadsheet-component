/** Finding the cells a new object is about, and room for it. */
import type { CellCoord, SelectionRange } from '../types.js';
import type { SheetView, WorkbookView } from './command.js';

/** The block of filled cells around a cell, at least two rows high where the sheet has them. */
export function filledBlock(sheet: SheetView, cell: CellCoord): SelectionRange {
  const filled = (row: number, col: number) => (sheet.cell(`${row}:${col}`)?.rawValue ?? '') !== '';
  let { row: top, col: left } = cell;
  let { row: bottom, col: right } = cell;
  const any = (r1: number, r2: number, c1: number, c2: number) => {
    for (let r = Math.max(0, r1); r <= Math.min(sheet.rows - 1, r2); r++) {
      for (let c = Math.max(0, c1); c <= Math.min(sheet.cols - 1, c2); c++) if (filled(r, c)) return true;
    }
    return false;
  };
  for (let grown = true; grown; ) {
    grown = false;
    if (top > 0 && any(top - 1, top - 1, left - 1, right + 1)) (top--, (grown = true));
    if (left > 0 && any(top - 1, bottom + 1, left - 1, left - 1)) (left--, (grown = true));
    if (bottom < sheet.rows - 1 && any(bottom + 1, bottom + 1, left - 1, right + 1)) (bottom++, (grown = true));
    if (right < sheet.cols - 1 && any(top - 1, bottom + 1, right + 1, right + 1)) (right++, (grown = true));
  }
  return { start: { row: top, col: left }, end: { row: Math.max(bottom, Math.min(top + 1, sheet.rows - 1)), col: right } };
}

/** What keeps a formula's result of a size from a place: a cell in the way, or rows and columns the sheet doesn't have. */
export type NoRoom = { cell: CellCoord } | { rows: number; cols: number };

/** `own` tells the cells that are the formula's already. */
export function roomProblem(
  view: WorkbookView,
  sheet: SheetView,
  at: CellCoord,
  size: { rows: number; cols: number },
  own: (cell: CellCoord) => boolean = () => false
): NoRoom | null {
  const rows = at.row + size.rows - sheet.rows;
  const cols = at.col + size.cols - sheet.cols;
  for (let row = at.row; row < Math.min(at.row + size.rows, sheet.rows); row++) {
    for (let col = at.col; col < Math.min(at.col + size.cols, sheet.cols); col++) {
      const cell = { row, col };
      if (own(cell)) continue;
      if ((sheet.cell(`${row}:${col}`)?.rawValue ?? '') !== '' || view.isSpill(sheet.id, cell)) return { cell };
    }
  }
  return rows > 0 || cols > 0 ? { rows: Math.max(rows, 0), cols: Math.max(cols, 0) } : null;
}
