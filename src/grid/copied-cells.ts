/** What was copied or cut last: what is on its cells, and which of them the next paste moves. */
import type { CellCoord } from '../types.js';
import { cellKey } from '../types.js';
import type { SheetObjects } from '../sheet-objects.js';

/** The sheet something was copied from, by id, and its objects at the time. */
export interface CopySource {
  readonly sheet: string;
  readonly objects: SheetObjects;
}

export class CopiedCells {
  private _source: CopySource | null = null;
  /** Of a cut that was made: the cells whose content stayed, and the count of changes to the grid since (`_mutationCount`) */
  private _cut: { stayed: ReadonlySet<string>; mutations: number } | null = null;

  get source(): CopySource | null {
    return this._source;
  }

  copy(source: CopySource): void {
    this._source = source;
    this._cut = null;
  }

  /** The copied cells were cleared, all but `stayed` (locked, or kept by the page). */
  cut(source: CopySource, stayed: Iterable<string>, mutations: number): void {
    if (this._source === source) this._cut = { stayed: new Set(stayed), mutations };
  }

  /** Another sheet is shown: a cut goes on there. */
  sheetShown(): void {
    if (this._cut) this._cut.mutations++;
  }

  /** The cells were pasted, or the cut was given up: from now on they are copies. */
  settle(source = this._source): void {
    if (this._source === source) this._cut = null;
  }

  /**
   * Whether a paste of `source` moves what is on a cell; null when it moves
   * nothing: it was copied, pasted before, or the grid changed since (the cut
   * was undone, another value was entered).
   */
  moves(source: CopySource | null, mutations: number): ((cell: CellCoord) => boolean) | null {
    const cut = this._source === source ? this._cut : null;
    return cut && cut.mutations === mutations ? ({ row, col }) => !cut.stayed.has(cellKey(row, col)) : null;
  }
}
