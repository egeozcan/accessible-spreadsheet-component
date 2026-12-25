/**
 * Merged cells. A stored merge is an id and a range; which of them count
 * (`effectiveMerges`) and what a cell is because of them (`MergeIndex`) is
 * worked out from the list, the same way by everyone.
 */
import type { CellCoord, SelectionRange, SheetMerge } from '../types.js';
import { field, fitRange, inRange, isRecord, moveRange, sameRange } from '../objects/collection.js';
import { fieldReader } from '../objects/fields.js';
import type { NormalizeContext, ObjectKind } from '../objects/kind.js';
import { RangeIndex } from '../objects/range-index.js';
import { type LineAxis, lineAxis } from '../utils/line-ranges.js';

/** One cell is no merge. */
export function isSingleCell({ start, end }: SelectionRange): boolean {
  return start.row === end.row && start.col === end.col;
}

function normalize(input: unknown, ctx: NormalizeContext): SheetMerge | null {
  if (!isRecord(input)) return ctx.problem(ctx.path, 'must be an object'), null;
  const id = fieldReader(input, ctx).id();
  const range = ctx.check.range(field(input, 'range'), `${ctx.path}.range`, ctx.rows, ctx.cols);
  if (id === undefined || !range) return null;
  if (isSingleCell(range)) return ctx.problem(`${ctx.path}.range`, 'must be more than one cell'), null;
  return { id, range };
}

/** The merge with another range, null when that is no longer a merge. */
function withRange(merge: SheetMerge, range: SelectionRange | null): SheetMerge | null {
  if (range === merge.range) return merge;
  return range && !isSingleCell(range) ? { ...merge, range } : null;
}

/** They stay in place on a sort, as in Excel. */
export const MERGES: ObjectKind<SheetMerge> = {
  key: 'merges',
  limit: 10_000,
  lastWriterWins: true,
  normalize,
  adjust: (merge, change) => withRange(merge, moveRange(merge.range, change)),
  fit: (merge, rows, cols) => withRange(merge, fitRange(merge.range, rows, cols)),
  mapFormulas: (merge) => merge,
};

/** The merges in effect, with their index. Kept as long as the list is. */
interface Effective {
  merges: readonly SheetMerge[];
  index: RangeIndex;
}

const EFFECTIVE = new WeakMap<readonly SheetMerge[], Effective>();

function effective(list: readonly SheetMerge[]): Effective {
  const known = EFFECTIVE.get(list);
  if (known) return known;
  // In order of their ids, as every list of objects is
  const index = new RangeIndex(list.map((m) => m.range), true);
  const merges = list.filter((merge, i) => {
    if (index.anyIn(merge.range) >= 0) return false;
    index.add(i);
    return true;
  });
  const made = { merges, index: new RangeIndex(merges.map((m) => m.range)) };
  EFFECTIVE.set(list, made);
  return made;
}

/**
 * The merges of a sheet that are in effect: in order of their ids, one that
 * overlaps an earlier one isn't. Two people can merge overlapping cells at
 * once, and everyone gets the same answer from the list alone.
 */
export function effectiveMerges(list: readonly SheetMerge[]): readonly SheetMerge[] {
  return effective(list).merges;
}

/** What a cell in a merge belongs to. */
export interface MergedCell {
  id: string;
  range: SelectionRange;
  /** The top left cell: it has the value, the format and the comment */
  anchor: CellCoord;
  /** The first visible cell: it is shown, focused and active. The anchor, unless its row or column is hidden; null when all of the merge is */
  display: CellCoord | null;
  /** How many visible rows and columns it covers */
  rows: number;
  cols: number;
}

/** The merges in effect on a sheet, for asking about cells. Cheap to make again when lines are hidden or shown. */
export class MergeIndex {
  private readonly _merges: readonly SheetMerge[];
  private readonly _index: RangeIndex;
  readonly rows: LineAxis;
  readonly cols: LineAxis;

  /** @param axes - The sheet's size, or which lines of it are hidden (the grid gives its `AxisLayout`s) */
  constructor(list: readonly SheetMerge[], axes: { rows: number | LineAxis; cols: number | LineAxis }) {
    const { merges, index } = effective(list);
    this._merges = merges;
    this._index = index;
    this.rows = typeof axes.rows === 'number' ? lineAxis(axes.rows, []) : axes.rows;
    this.cols = typeof axes.cols === 'number' ? lineAxis(axes.cols, []) : axes.cols;
  }

  get size(): number {
    return this._merges.length;
  }

  /** The merge a cell is in. */
  mergeAt({ row, col }: CellCoord): MergedCell | null {
    if (this._merges.length === 0) return null;
    const found = this._index.at(row, col);
    if (found < 0) return null;
    const { id, range } = this._merges[found];
    const { start, end } = range;
    const top = this.rows.isHidden(start.row) ? this.rows.next(start.row, 1) : start.row;
    const left = this.cols.isHidden(start.col) ? this.cols.next(start.col, 1) : start.col;
    const shown = top >= 0 && top <= end.row && left >= 0 && left <= end.col;
    return {
      id,
      range,
      anchor: start,
      display: shown ? { row: top, col: left } : null,
      rows: shown ? this.rows.visibleIndex(end.row + 1) - this.rows.visibleIndex(top) : 0,
      cols: shown ? this.cols.visibleIndex(end.col + 1) - this.cols.visibleIndex(left) : 0,
    };
  }

  /** The cell that has the content of a cell: its merge's anchor, or the cell itself. */
  anchorOf(cell: CellCoord): CellCoord {
    return this.mergeAt(cell)?.anchor ?? cell;
  }

  /** The cell a cell is shown as: its merge's first visible one, or the cell itself. */
  displayOf(cell: CellCoord): CellCoord {
    return this.mergeAt(cell)?.display ?? cell;
  }

  /**
   * Going through cells: the cell that has what is shown in one, which is
   * itself, or its merge's anchor where the merge is shown. Null for the
   * other cells of a merge.
   */
  contentAt(cell: CellCoord): CellCoord | null {
    const merge = this.mergeAt(cell);
    if (!merge) return cell;
    const { row, col } = merge.display ?? merge.anchor;
    return row === cell.row && col === cell.col ? merge.anchor : null;
  }

  /** The cells a cell is shown over: from the first visible one of its merge to the end of it, or only itself. */
  spanOf(cell: CellCoord): SelectionRange {
    const merge = this.mergeAt(cell);
    return merge?.display ? { start: merge.display, end: merge.range.end } : { start: cell, end: cell };
  }

  /** Whether another cell is shown over a cell. */
  isCovered(cell: CellCoord): boolean {
    const display = this.mergeAt(cell)?.display;
    return Boolean(display && (display.row !== cell.row || display.col !== cell.col));
  }

  /** The merges that overlap a range: what a window has to draw, or an edit runs into. */
  intersecting(range: SelectionRange): SheetMerge[] {
    const found: SheetMerge[] = [];
    this._index.forEachIn(range, (i) => void found.push(this._merges[i]));
    return found;
  }

  /** The smallest range around one that cuts no merge; the same range when it cuts none. */
  growRange(range: SelectionRange): SelectionRange {
    if (this._merges.length === 0) return range;
    let now = range;
    for (;;) {
      let { row: top, col: left } = now.start;
      let { row: bottom, col: right } = now.end;
      this._index.forEachIn(now, (i) => {
        const { start, end } = this._merges[i].range;
        top = Math.min(top, start.row);
        left = Math.min(left, start.col);
        bottom = Math.max(bottom, end.row);
        right = Math.max(right, end.col);
      });
      const next = { start: { row: top, col: left }, end: { row: bottom, col: right } };
      if (sameRange(next, now)) return now;
      now = next;
    }
  }

  /** Whether a range is exactly one merge: one cell to whoever uses it. */
  isOneMerge(range: SelectionRange): boolean {
    const merge = this.mergeAt(range.start);
    return merge !== null && sameRange(merge.range, range);
  }
}

/** For a sheet without merged cells. */
export const NO_MERGES = new MergeIndex([], { rows: 1, cols: 1 });

/**
 * What keeps the rows of a range from being sorted: a merge over several
 * rows, one that reaches out of the range, or rows merged differently. Null
 * when every row has the same merges, which then stay where they are.
 */
export function sortBlocker(merges: MergeIndex, range: SelectionRange): SheetMerge | null {
  const byRow = new Map<number, Set<string>>();
  const inside = merges.intersecting(range);
  for (const merge of inside) {
    const { start, end } = merge.range;
    if (start.row !== end.row || !inRange(range, start.row, start.col) || !inRange(range, end.row, end.col)) return merge;
    const spans = byRow.get(start.row) ?? new Set<string>();
    byRow.set(start.row, spans.add(`${start.col}:${end.col}`));
  }
  if (inside.length === 0) return null;
  const first = inside[0];
  const like = byRow.get(first.range.start.row)!;
  const same = (spans: Set<string>) => spans.size === like.size && [...spans].every((s) => like.has(s));
  const rows = range.end.row - range.start.row + 1;
  if (byRow.size !== rows) return first;
  return inside.find((m) => !same(byRow.get(m.range.start.row)!)) ?? null;
}
