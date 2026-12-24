/**
 * The cells an action was asked for on while another waits for the server:
 * they move with what is made before its turn. Actions that nothing was
 * selected between have them in common, so that the second is for what is
 * selected once the first is made, as if the server had answered at once.
 */
import type { CellCoord, SelectionRange } from '../types.js';
import { sameRange } from '../objects/collection.js';
import type { StructureChange } from '../utils/references.js';
import type { Place } from './held-places.js';

/** What an action works on: the selected range and the active cell. */
export interface Cells {
  range: SelectionRange;
  active: CellCoord;
}

type Size = { rows: number; cols: number };

/** Keeps cells of a sheet up with changes (`HeldPlaces.hold()`). */
type Hold = (range: SelectionRange) => Place;

export class Chosen {
  private _range!: Place;
  private _active!: Place;
  /** The column of the active cell, which can be there without the cell */
  private _column!: Place;
  /** Whether they were whole rows, whole columns */
  private readonly _whole: { rows: boolean; cols: boolean };
  /** Whether a co-editor's rows or columns are among them, which the user hasn't seen */
  unseen = false;

  /**
   * @param times - `SelectionManager.times` by then: while it is the same, nothing else was selected
   */
  constructor(
    cells: Cells,
    private readonly _size: Size,
    private readonly _hold: Hold,
    public times: number
  ) {
    const { start, end } = cells.range;
    const { rows, cols } = _size;
    this._whole = { rows: start.col === 0 && end.col === cols - 1, cols: start.row === 0 && end.row === rows - 1 };
    this.moveTo(cells);
  }

  get sheet(): string {
    return this._range.sheet;
  }

  /** Why they are gone; empty while they are there. */
  get gone(): string {
    return this._range.gone;
  }

  /** The same of the column a sort is by. */
  get columnGone(): string {
    return this._column.gone;
  }

  get range(): SelectionRange {
    return this._range.range;
  }

  /** Where they are now, or were when they were deleted, on a sheet of this size. */
  in({ rows, cols }: Size): Cells {
    const { start, end } = this.range;
    const clamp = ({ row, col }: CellCoord): CellCoord => ({ row: Math.min(row, rows - 1), col: Math.min(col, cols - 1) });
    const range = { start: clamp(start), end: clamp(end) };
    if (this._whole.rows) [range.start.col, range.end.col] = [0, cols - 1];
    if (this._whole.cols) [range.start.row, range.end.row] = [0, rows - 1];
    // Its row or its column can be gone without the others
    const { gone, cell } = this._active;
    const active = gone ? { row: range.start.row, col: this.columnGone ? range.start.col : this._column.cell.col } : cell;
    return { range, active: clamp(active) };
  }

  /** They are others from now on: what is selected once the action was made. */
  moveTo({ range, active }: Cells): void {
    this._range = this._hold(range);
    this._active = this._hold({ start: active, end: active });
    this._column = this._hold({ start: { row: 0, col: active.col }, end: { row: this._size.rows - 1, col: active.col } });
    this.unseen = false;
  }

  /** Whether these are the ones, and nothing was selected since. */
  are({ range, active }: Cells, sheet: string, times: number): boolean {
    const { row, col } = this._active.cell;
    return this.times === times && this.sheet === sheet && !this.gone && sameRange(this.range, range) && row === active.row && col === active.col;
  }

  /** A co-editor inserted rows or columns on their sheet, which they have moved over. */
  inserted({ axis, kind, index, count }: StructureChange): void {
    const { start, end } = this.range;
    const [first, last] = axis === 'row' ? [start.row, end.row] : [start.col, end.col];
    if (kind === 'insert' && index > first && index + count <= last) this.unseen = true;
  }
}
