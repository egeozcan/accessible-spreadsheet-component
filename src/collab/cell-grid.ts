/**
 * A sheet's stored cells while `applyOperations()` changes them. Cell writes
 * go into an overlay over the JSON cells; the first operation that moves
 * cells (rows or columns inserted or deleted, every formula rewritten) turns
 * them into rows in an array of column maps, so inserting or deleting rows is
 * one splice of the row array rather than a new key for every cell below.
 * Either way the JSON cells are read once and written once per call.
 */
import type { WorkbookCell } from '../engine/workbook.js';

type Row = Map<number, WorkbookCell>;

/** Row and column of a `"row:col"` key. */
export function splitKey(key: string): [number, number] {
  let row = 0;
  let i = 0;
  for (let ch = key.charCodeAt(i); ch !== 58; ch = key.charCodeAt(++i)) row = row * 10 + ch - 48;
  let col = 0;
  for (i++; i < key.length; i++) col = col * 10 + key.charCodeAt(i) - 48;
  return [row, col];
}

const hasOwn = (object: object, key: string) => Object.prototype.hasOwnProperty.call(object, key);

export class CellGrid {
  /** The JSON cells, until the rows are built */
  private _base: Record<string, WorkbookCell> | null;
  /** Writes over `_base` by key (undefined: deleted) */
  private _overlay = new Map<string, WorkbookCell | undefined>();
  private _rows: Array<Row | undefined> = [];

  constructor(cells: Record<string, WorkbookCell>) {
    this._base = cells;
  }

  get(row: number, col: number): WorkbookCell | undefined {
    if (!this._base) return this._rows[row]?.get(col);
    const key = `${row}:${col}`;
    if (this._overlay.has(key)) return this._overlay.get(key);
    return hasOwn(this._base, key) ? this._base[key] : undefined;
  }

  set(row: number, col: number, cell: WorkbookCell): void {
    if (this._base) {
      this._overlay.set(`${row}:${col}`, cell);
      return;
    }
    let cells = this._rows[row];
    if (!cells) this._rows[row] = cells = new Map();
    cells.set(col, cell);
  }

  delete(row: number, col: number): void {
    if (this._base) this._overlay.set(`${row}:${col}`, undefined);
    else this._rows[row]?.delete(col);
  }

  /** Every cell, row by row. The callback may replace (set) the cell it is given. */
  forEach(fn: (row: number, col: number, cell: WorkbookCell) => void): void {
    const rows = this._build();
    for (let r = 0; r < rows.length; r++) {
      const cells = rows[r];
      if (cells) for (const [c, cell] of cells) fn(r, c, cell);
    }
  }

  /** Insert `count` empty rows before `index`. */
  insertRows(index: number, count: number): void {
    const rows = this._build();
    if (index >= rows.length) return;
    this._rows = rows.slice(0, index).concat(new Array<Row | undefined>(count), rows.slice(index));
  }

  /** Delete `count` rows from `index`. */
  deleteRows(index: number, count: number): void {
    this._build().splice(index, count);
  }

  /** Give each cell a new column (`move` returns null to delete it). */
  moveColumns(move: (col: number) => number | null): void {
    const rows = this._build();
    for (let r = 0; r < rows.length; r++) {
      const cells = rows[r];
      if (!cells) continue;
      const next: Row = new Map();
      for (const [c, cell] of cells) {
        const moved = move(c);
        if (moved !== null) next.set(moved, cell);
      }
      rows[r] = next;
    }
  }

  /** The cells as JSON: a new object, sharing the cell objects nothing wrote. */
  toRecord(): Record<string, WorkbookCell> {
    const out: Record<string, WorkbookCell> = {};
    if (this._base) {
      const base = this._base;
      for (const key in base) if (hasOwn(base, key) && !this._overlay.has(key)) out[key] = base[key];
      for (const [key, cell] of this._overlay) if (cell) out[key] = cell;
      return out;
    }
    const rows = this._rows;
    for (let r = 0; r < rows.length; r++) {
      const cells = rows[r];
      if (cells) for (const [c, cell] of cells) out[`${r}:${c}`] = cell;
    }
    return out;
  }

  private _build(): Array<Row | undefined> {
    const base = this._base;
    if (!base) return this._rows;
    this._base = null;
    const rows = this._rows;
    const overlay = this._overlay.size > 0 ? this._overlay : null;
    for (const key in base) {
      if (!hasOwn(base, key) || overlay?.has(key)) continue;
      // splitKey, inlined: this runs for every cell of a big sheet
      let row = 0;
      let i = 0;
      for (let ch = key.charCodeAt(i); ch !== 58; ch = key.charCodeAt(++i)) row = row * 10 + ch - 48;
      let col = 0;
      for (i++; i < key.length; i++) col = col * 10 + key.charCodeAt(i) - 48;
      let cells = rows[row];
      if (!cells) rows[row] = cells = new Map();
      cells.set(col, base[key]);
    }
    for (const [key, cell] of this._overlay) {
      if (!cell) continue;
      const [row, col] = splitKey(key);
      this.set(row, col, cell);
    }
    this._overlay.clear();
    return this._rows;
  }
}
