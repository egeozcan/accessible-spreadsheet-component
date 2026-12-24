import { type ReactiveController, type ReactiveControllerHost } from 'lit';
import { type CellCoord, type SelectionRange } from '../types.js';
import { type MergeIndex, NO_MERGES } from '../merges/merge.js';
import { type Direction, extendPoint, rangeBetween, stepPoint } from '../merges/navigate.js';

/**
 * SelectionManager - Reactive Controller for managing grid selection state.
 *
 * Implements anchor/head selection model:
 * - anchor: where the selection started
 * - head: where the selection currently extends to
 * - range: the normalized bounding box, grown so that it cuts no merged cell
 *
 * Anchor, head and active cell are kept as the user reached them: on a merge,
 * also as a cell it covers, so that moving on keeps the row or column. What
 * is asked for (`activeCell`) is the cell the merge is shown as.
 */
export class SelectionManager implements ReactiveController {
  host: ReactiveControllerHost;

  /** The cell where the selection was initiated */
  anchor: CellCoord = { row: 0, col: 0 };

  /** The current end of the selection */
  head: CellCoord = { row: 0, col: 0 };

  /**
   * Active cell when it differs from `head` (e.g. after selecting whole
   * rows/columns, where the active cell stays put while the range spans the
   * full grid). `null` means the active cell is `head`.
   */
  private _active: CellCoord | null = null;

  /** How often something was selected: tells whether it was chosen anew, the same cells included */
  times = 0;

  /** Whether a drag selection is in progress */
  private _isDragging = false;

  /** Grid bounds */
  private _maxRows: number;
  private _maxCols: number;

  /** Whether a row or column is hidden; keyboard moves step over those */
  private _isRowHidden: (row: number) => boolean;
  private _isColHidden: (col: number) => boolean;
  private _merges: () => MergeIndex;
  /** The last range that was grown over merges */
  private _grown: { merges: MergeIndex; from: SelectionRange; range: SelectionRange } | null = null;

  constructor(
    host: ReactiveControllerHost,
    maxRows: number,
    maxCols: number,
    isRowHidden: (row: number) => boolean = () => false,
    isColHidden: (col: number) => boolean = () => false,
    merges: () => MergeIndex = () => NO_MERGES
  ) {
    this.host = host;
    this._maxRows = maxRows;
    this._maxCols = maxCols;
    this._isRowHidden = isRowHidden;
    this._isColHidden = isColHidden;
    this._merges = merges;
    host.addController(this);
  }

  hostConnected(): void {
    // No-op; state is initialized in the constructor
  }

  hostDisconnected(): void {
    this._isDragging = false;
  }

  /** Update grid bounds (e.g., when rows/cols properties change) */
  setBounds(maxRows: number, maxCols: number): void {
    this._maxRows = maxRows;
    this._maxCols = maxCols;
    this.anchor = this.clamp(this.anchor);
    this.head = this.clamp(this.head);
    if (this._active) this._active = this.clamp(this._active);
  }

  /** Get the normalized selection range (top-left to bottom-right) */
  get range(): SelectionRange {
    const between = rangeBetween(this.anchor, this.head);
    const merges = this._merges();
    // Whole rows and columns stay what they are, as in Excel, or a merged title would keep its columns together
    if (merges.size === 0 || this._isWhole(between)) return between;
    const last = this._grown;
    if (last?.merges !== merges || !same(last.from.start, between.start) || !same(last.from.end, between.end)) {
      this._grown = { merges, from: between, range: merges.growRange(between) };
    }
    const { start, end } = this._grown!.range;
    return { start: { ...start }, end: { ...end } };
  }

  /** Whether a range is made of whole rows or columns. */
  private _isWhole({ start, end }: SelectionRange): boolean {
    return (
      (this._maxRows > 1 && start.row === 0 && end.row === this._maxRows - 1) ||
      (this._maxCols > 1 && start.col === 0 && end.col === this._maxCols - 1)
    );
  }

  /** The active-cell override, or `null` when the active cell follows the head. */
  get activeOverride(): CellCoord | null {
    return this._active ? { ...this._active } : null;
  }

  /** Get the currently active cell (the head, unless rows/columns were selected), as it is shown */
  get activeCell(): CellCoord {
    return { ...this._merges().displayOf(this.point) };
  }

  /** The active cell as it was reached: on a merge, this may be a cell it covers. */
  get point(): CellCoord {
    return this._active ?? this.head;
  }

  /** Check if a cell is within the current selection */
  isCellSelected(row: number, col: number): boolean {
    const r = this.range;
    return row >= r.start.row && row <= r.end.row && col >= r.start.col && col <= r.end.col;
  }

  /** Check if a cell is the active cell (head) */
  isCellActive(row: number, col: number): boolean {
    const active = this._merges().displayOf(this.point);
    return row === active.row && col === active.col;
  }

  // ─── Mouse Interaction ──────────────────────────────

  /**
   * Begin a new selection (mousedown/pointerdown on a cell).
   *
   * @param row - Row index of the clicked cell
   * @param col - Column index of the clicked cell
   * @param extend - If true (Shift+click), keeps the anchor and moves the head
   */
  startSelection(row: number, col: number, extend = false): void {
    this.times++;
    this._active = null;
    if (extend) {
      // Shift+click: keep anchor, move head
      this.head = this.clamp({ row, col });
    } else {
      const clamped = this.clamp({ row, col });
      this.anchor = { ...clamped };
      this.head = { ...clamped };
    }
    this._isDragging = true;
    this.host.requestUpdate();
  }

  /**
   * Extend the selection during a drag (mousemove while dragging).
   *
   * @param row - Row index the mouse is over
   * @param col - Column index the mouse is over
   */
  extendSelection(row: number, col: number): void {
    if (!this._isDragging) return;
    this.times++;
    this.head = this.clamp({ row, col });
    this.host.requestUpdate();
  }

  /** Finalize the drag selection (mouseup). Clears the dragging flag. */
  endSelection(): void {
    this._isDragging = false;
  }

  get isDragging(): boolean {
    return this._isDragging;
  }

  // ─── Keyboard Navigation ────────────────────────────

  /**
   * Move the active cell by a delta offset.
   *
   * @param dRow - Row delta (-1 = up, +1 = down)
   * @param dCol - Column delta (-1 = left, +1 = right)
   * @param extend - If true, keeps the anchor and extends the selection (Shift+arrow)
   */
  move(dRow: number, dCol: number, extend = false): void {
    this.times++;
    // Extending grows the range from its head; plain moves start from the
    // active cell, which can differ from the head after a row/column select.
    const newHead = this.stepFrom(extend ? this.head : this.point, dRow, dCol, extend);

    this.head = newHead;
    if (!extend) {
      this.anchor = { ...newHead };
    }
    this._syncActive(extend);
    this.host.requestUpdate();
  }

  /**
   * Move to a specific cell by absolute position.
   *
   * @param row - Target row index
   * @param col - Target column index
   * @param extend - If true, keeps the anchor and extends the selection
   */
  moveTo(row: number, col: number, extend = false): void {
    this.times++;
    const clamped = this.clamp({ row, col });
    this.head = clamped;
    if (!extend) {
      this.anchor = { ...clamped };
    }
    this._syncActive(extend);
    this.host.requestUpdate();
  }

  /**
   * Restore a full selection state (e.g. from an undo snapshot).
   *
   * @param anchor - Selection anchor
   * @param head - Selection head
   * @param active - Active-cell override; omit or pass `null` for the head
   */
  setSelection(anchor: CellCoord, head: CellCoord, active?: CellCoord | null): void {
    this.times++;
    this.anchor = this.clamp(anchor);
    this.head = this.clamp(head);
    this._active = active ? this.clamp(active) : null;
    this._syncActive(true);
    this.host.requestUpdate();
  }

  /** Select all cells */
  selectAll(): void {
    this.times++;
    this._active = null;
    this.anchor = { row: 0, col: 0 };
    this.head = { row: this._maxRows - 1, col: this._maxCols - 1 };
    this.host.requestUpdate();
  }

  /**
   * Select every row of the columns between `fromCol` and `toCol` (inclusive).
   * The head sits on `toCol`, so Shift+Left/Right keeps growing whole columns.
   *
   * @param fromCol - Column the selection is anchored at
   * @param toCol - Column the selection extends to
   * @param active - Cell to keep active; defaults to the current active row in `toCol`
   */
  selectColumns(fromCol: number, toCol: number, active?: CellCoord): void {
    this.times++;
    const nextActive = active ?? { row: this.activeCell.row, col: toCol };
    this.anchor = this.clamp({ row: 0, col: fromCol });
    this.head = this.clamp({ row: this._maxRows - 1, col: toCol });
    this._active = this.clamp(nextActive);
    this._syncActive(true);
    this.host.requestUpdate();
  }

  /**
   * Select every column of the rows between `fromRow` and `toRow` (inclusive).
   * The head sits on `toRow`, so Shift+Up/Down keeps growing whole rows.
   *
   * @param fromRow - Row the selection is anchored at
   * @param toRow - Row the selection extends to
   * @param active - Cell to keep active; defaults to the current active column in `toRow`
   */
  selectRows(fromRow: number, toRow: number, active?: CellCoord): void {
    this.times++;
    const nextActive = active ?? { row: toRow, col: this.activeCell.col };
    this.anchor = this.clamp({ row: fromRow, col: 0 });
    this.head = this.clamp({ row: toRow, col: this._maxCols - 1 });
    this._active = this.clamp(nextActive);
    this._syncActive(true);
    this.host.requestUpdate();
  }

  /** Clear selection (collapse to active cell) */
  clearSelection(): void {
    this.times++;
    const active = this.activeCell;
    this._active = null;
    this.anchor = { ...active };
    this.head = { ...active };
    this.host.requestUpdate();
  }

  // ─── Helpers ────────────────────────────────────────

  /** Where a move from a cell goes, over hidden lines and merged cells; with `extend`, as the end of the selection. */
  stepFrom(from: CellCoord, dRow: number, dCol: number, extend = false): CellCoord {
    return this._stepOverMerge(from, dRow, dCol, extend) ?? this.clamp({ row: this.stepRows(from.row, dRow), col: this.stepCols(from.col, dCol) });
  }

  /** Where a move along one axis goes when merged cells are on its way; null where it is a plain one. */
  private _stepOverMerge(from: CellCoord, dRow: number, dCol: number, extend: boolean): CellCoord | null {
    const merges = this._merges();
    if (merges.size === 0 || (dRow === 0) === (dCol === 0)) return null;
    const direction: Direction = dRow > 0 ? 'down' : dRow < 0 ? 'up' : dCol > 0 ? 'right' : 'left';
    if (Math.abs(dRow + dCol) > 1) {
      // A page, which may end in the merge it started from
      const to = { row: this.stepRows(from.row, dRow), col: this.stepCols(from.col, dCol) };
      const merge = merges.mergeAt(from);
      return merge && merges.mergeAt(to)?.id === merge.id ? stepPoint(merges, from, direction) ?? from : to;
    }
    if (!extend) return stepPoint(merges, from, direction) ?? from;
    return this._isWhole(rangeBetween(this.anchor, from)) ? null : extendPoint(merges, this.anchor, from, direction) ?? from;
  }

  /**
   * The row `delta` visible rows away from `from`, skipping hidden rows.
   * Stops at the last visible row before the grid edge.
   *
   * @param from - Starting row
   * @param delta - Number of visible rows to move (negative moves up)
   */
  stepRows(from: number, delta: number): number {
    return step(from, delta, this._maxRows, this._isRowHidden);
  }

  /** The same for columns. */
  stepCols(from: number, delta: number): number {
    return step(from, delta, this._maxCols, this._isColHidden);
  }

  /** Preserve an active cell inside the selection while extending it. */
  private _syncActive(extend: boolean): void {
    if (!this._active) return;
    const { row, col } = this._active;
    if (extend && this.isCellSelected(row, col)) return;
    // Narrowing a region can exclude the active column while its last row
    // is filtered out. Keep focus on the visible row and leave the range intact.
    if (extend && this._isRowHidden(this.head.row) && this.isCellSelected(row, this.head.col)) {
      this._active = { row, col: this.head.col };
      return;
    }
    // The same with its last column hidden
    if (extend && this._isColHidden(this.head.col) && this.isCellSelected(this.head.row, col)) {
      this._active = { row: this.head.row, col };
      return;
    }
    this._active = null;
  }

  /**
   * Clamp a coordinate to the valid grid bounds.
   *
   * @param coord - The coordinate to clamp
   * @returns A new coordinate within `[0, maxRows-1]` x `[0, maxCols-1]`
   */
  clamp(coord: CellCoord): CellCoord {
    return {
      row: Math.max(0, Math.min(coord.row, this._maxRows - 1)),
      col: Math.max(0, Math.min(coord.col, this._maxCols - 1)),
    };
  }
}

function same(a: CellCoord, b: CellCoord): boolean {
  return a.row === b.row && a.col === b.col;
}

/** `delta` visible lines from a line of `count`, or as far as there are some. */
function step(from: number, delta: number, count: number, isHidden: (line: number) => boolean): number {
  const dir = Math.sign(delta);
  let line = Math.max(0, Math.min(from, count - 1));
  for (let remaining = Math.abs(delta); remaining > 0; remaining--) {
    let next = line + dir;
    while (next >= 0 && next < count && isHidden(next)) next += dir;
    if (next < 0 || next >= count) break;
    line = next;
  }
  return line;
}

/**
 * Find the target of a Ctrl/Cmd+Arrow jump, following spreadsheet semantics:
 *
 * - From a filled cell whose neighbour is also filled: move to the last
 *   filled cell of that contiguous run.
 * - Otherwise: move to the next filled cell in that direction, or to the
 *   grid edge if there is none.
 *
 * @param from - Starting cell
 * @param dRow - Row direction (-1, 0, or 1)
 * @param dCol - Column direction (-1, 0, or 1)
 * @param rows - Grid row count
 * @param cols - Grid column count
 * @param isFilled - Whether the cell at (row, col) has content
 * @param isSkipped - Cells to step over as if absent (e.g. rows hidden by a filter)
 * @returns The cell to jump to (equal to `from` when already at the edge)
 */
export function findDataEdge(
  from: CellCoord,
  dRow: number,
  dCol: number,
  rows: number,
  cols: number,
  isFilled: (row: number, col: number) => boolean,
  isSkipped: (row: number, col: number) => boolean = () => false
): CellCoord {
  const inBounds = (r: number, c: number) => r >= 0 && r < rows && c >= 0 && c < cols;
  // The next cell in the direction that isn't skipped, or null past the edge
  const step = (p: CellCoord): CellCoord | null => {
    let r = p.row + dRow;
    let c = p.col + dCol;
    while (inBounds(r, c) && isSkipped(r, c)) {
      r += dRow;
      c += dCol;
    }
    return inBounds(r, c) ? { row: r, col: c } : null;
  };
  let cur: CellCoord = { row: from.row, col: from.col };
  let next = step(cur);
  if (!next) return cur;

  if (isFilled(cur.row, cur.col) && isFilled(next.row, next.col)) {
    while (next && isFilled(next.row, next.col)) {
      cur = next;
      next = step(cur);
    }
    return cur;
  }

  cur = next;
  next = step(cur);
  while (!isFilled(cur.row, cur.col) && next) {
    cur = next;
    next = step(cur);
  }
  return cur;
}
