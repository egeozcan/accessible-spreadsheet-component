/** Row heights, hidden rows and columns, and default sizes: what the user and the API do with them. */
import { type Axis, changeHidden, lineSize, setDefaultSizes, setRowHeights } from '../../lines/commands.js';
import type { LineAxis } from '../../utils/line-ranges.js';
import type { ObjectsHost } from '../objects-host.js';

/** What it needs of the grid beside what every feature may use. */
export interface LinesHost {
  /** Where the rows or columns of the sheet shown are */
  axis(axis: Axis): LineAxis;
}

export class LinesExtension {
  constructor(
    private readonly _host: ObjectsHost,
    private readonly _lines: LinesHost
  ) {}

  private get _sheet(): string {
    return this._host.selection.sheet;
  }

  private _checkLines(method: string, axis: Axis, index: number, count: number): void {
    const { count: size } = this._lines.axis(axis);
    if (!Number.isInteger(index) || index < 0 || !Number.isInteger(count) || count < 1 || index + count > size) {
      const what = axis === 'row' ? 'rows' : 'columns';
      throw new RangeError(`${method}: ${what} ${index} to ${index + count - 1} are not all in the grid (${size} ${what})`);
    }
  }

  setRowHeights(heights: Record<number, number | null>): boolean {
    const { count } = this._lines.axis('row');
    const rows = Object.entries(heights).map(([key, height]) => {
      const row = Number(key);
      if (!Number.isInteger(row) || row < 0 || row >= count) throw new RangeError(`setRowHeights: row ${key} is outside the grid (${count} rows)`);
      return { row, height: height === null ? null : this._checkSize('setRowHeights', `the height of row ${key}`, 'row', height) };
    });
    return this._host.run(setRowHeights(this._sheet, rows), { source: 'programmatic' });
  }

  private _checkSize(method: string, what: string, axis: Axis, size: number): number {
    if (typeof size === 'number' && Number.isFinite(size) && size > 0) return lineSize(axis, size);
    throw new RangeError(`${method}: ${what} must be a positive number or null`);
  }

  setDefaultSizes({ rowHeight, colWidth }: { rowHeight?: number | null; colWidth?: number | null }): boolean {
    const check = (what: string, axis: Axis, size: number | null | undefined) =>
      size === null || size === undefined ? size : this._checkSize('setDefaultSizes', what, axis, size);
    const sizes = { rowHeight: check('rowHeight', 'row', rowHeight), colWidth: check('colWidth', 'col', colWidth) };
    return this._host.run(setDefaultSizes(this._sheet, sizes), { source: 'programmatic' });
  }

  /** Hide or show rows or columns for the API. */
  changeHidden(method: string, axis: Axis, change: 'hide' | 'unhide', index: number, count: number): boolean {
    this._checkLines(method, axis, index, count);
    if (change === 'hide' && !this._leavesOne(axis, index, index + count - 1)) return false;
    return this._host.run(changeHidden(this._sheet, axis, change, [[index, index + count - 1]]), { source: 'programmatic' });
  }

  /** Whether a row (column) outside these is shown: the last one can't be hidden. */
  private _leavesOne(axis: Axis, from: number, to: number): boolean {
    const lines = this._lines.axis(axis);
    return lines.next(-1, 1) < from || lines.next(lines.count, -1) > to;
  }
}
