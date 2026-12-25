/**
 * The rows and columns of a sheet as they are laid out: heights set by hand,
 * lines hidden by hand, default sizes. What an operation, a row or column
 * change and undoing one make of them, as `applyOperations()` does; the
 * values are immutable, so the grid keeps, compares and replaces them.
 */
import type { LwwOperation, SetDefaultSizesOperation, SetHiddenOperation, SetRowHeightsOperation } from '../collab/operation-types.js';
import type { WorkbookSheet } from '../engine/workbook.js';
import type { ColumnResizeDetail, RowResizeDetail, VisibilityChangeDetail } from '../types.js';
import { type LineRange, addLines, fitLines, removeLines, sameLines } from '../utils/line-ranges.js';
import type { StructureChange } from '../utils/references.js';
import { heightsAfterStructureChange, hiddenAfterStructureChange } from '../utils/structure.js';
import type { SheetState, StructureBatch } from './state-types.js';

export type SheetLines = Pick<SheetState, 'rowHeights' | 'hiddenRows' | 'hiddenCols' | 'defaultRowHeight' | 'defaultColWidth'>;
export type LineOperation = SetRowHeightsOperation | SetHiddenOperation | SetDefaultSizesOperation;

const hiddenKey = (axis: 'row' | 'col') => (axis === 'row' ? 'hiddenRows' : 'hiddenCols');

/** The lines of a sheet as the workbook stores them. */
export function storedLines(sheet: WorkbookSheet): SheetLines {
  return {
    rowHeights: new Map(Object.entries(sheet.rowHeights ?? {}).map(([row, height]) => [Number(row), height])),
    hiddenRows: sheet.hiddenRows ?? [],
    hiddenCols: sheet.hiddenCols ?? [],
    defaultRowHeight: sheet.defaultRowHeight ?? null,
    defaultColWidth: sheet.defaultColWidth ?? null,
  };
}

/** What an operation changes; empty when nothing. */
export function writtenLines(
  lines: SheetLines,
  op: LineOperation,
  size: { rows: number; cols: number },
  skip: (op: LineOperation, reason: string) => void
): Partial<SheetLines> {
  switch (op.type) {
    case 'setRowHeights': {
      const rowHeights = new Map(lines.rowHeights);
      let changed = false;
      for (const { row, height } of op.rows) {
        if (row >= size.rows) skip(op, `row ${row} is outside the sheet`);
        else if ((rowHeights.get(row) ?? null) !== height) {
          changed = true;
          if (height === null) rowHeights.delete(row);
          else rowHeights.set(row, height);
        }
      }
      return changed ? { rowHeights } : {};
    }
    case 'setHidden': {
      const key = hiddenKey(op.axis);
      const next = fitLines(op.ranges, op.axis === 'row' ? size.rows : size.cols);
      return sameLines(lines[key], next) ? {} : { [key]: next };
    }
    case 'setDefaultSizes': {
      const out: Partial<SheetLines> = {};
      if (op.rowHeight !== undefined && op.rowHeight !== lines.defaultRowHeight) out.defaultRowHeight = op.rowHeight;
      if (op.colWidth !== undefined && op.colWidth !== lines.defaultColWidth) out.defaultColWidth = op.colWidth;
      return out;
    }
  }
}

/** What lies outside a sheet that was made smaller is dropped. */
export function fittedLines(lines: SheetLines, size: { rows: number; cols: number }): Partial<SheetLines> {
  const out: Partial<SheetLines> = {};
  if ([...lines.rowHeights.keys()].some((row) => row >= size.rows)) {
    out.rowHeights = new Map([...lines.rowHeights].filter(([row]) => row < size.rows));
  }
  const hiddenRows = fitLines(lines.hiddenRows, size.rows);
  if (!sameLines(hiddenRows, lines.hiddenRows)) out.hiddenRows = hiddenRows;
  const hiddenCols = fitLines(lines.hiddenCols, size.cols);
  if (!sameLines(hiddenCols, lines.hiddenCols)) out.hiddenCols = hiddenCols;
  return out;
}

/** Heights and hidden lines that move with their rows or columns, for the batch of the change. */
export function movedLines(lines: SheetLines, change: StructureChange, count: number): Pick<StructureBatch, 'rowHeights' | 'hidden'> {
  const { axis } = change;
  const out: Pick<StructureBatch, 'rowHeights' | 'hidden'> = {};
  if (axis === 'row' && lines.rowHeights.size > 0) {
    out.rowHeights = { before: lines.rowHeights, after: heightsAfterStructureChange(lines.rowHeights, change) };
  }
  const before = lines[hiddenKey(axis)];
  if (before.length > 0) out.hidden = { axis, before, after: hiddenAfterStructureChange(before, change, count) };
  return out;
}

/**
 * Undoing a deletion: the rows or columns that come back are as high and as
 * hidden as they were, whatever happened to the others since. Changes the
 * batch of the insertion that undoes it, and returns what it adds to it.
 *
 * @param recorded - The batch of the deletion
 */
export function restoreLines(lines: SheetLines, fresh: StructureBatch, recorded: StructureBatch, sheet: string): LwwOperation[] {
  const { axis, kind, index, count } = recorded.change;
  if (kind !== 'delete') return [];
  const ops: LwwOperation[] = [];
  const back = [index, index + count - 1] as const;
  if (recorded.rowHeights) {
    const heights = [...recorded.rowHeights.before].filter(([row]) => row >= back[0] && row <= back[1]);
    if (heights.length > 0) {
      const { before, after } = fresh.rowHeights ?? { before: lines.rowHeights, after: lines.rowHeights };
      fresh.rowHeights = { before, after: new Map([...after, ...heights]) };
      ops.push({ type: 'setRowHeights', sheet, rows: heights.map(([row, height]) => ({ row, height })) });
    }
  }
  const now = lines[hiddenKey(axis)];
  const moved = fresh.hidden?.after ?? now;
  const were = (recorded.hidden?.before ?? []).flatMap(([from, to]): LineRange[] =>
    from <= back[1] && to >= back[0] ? [[Math.max(from, back[0]), Math.min(to, back[1])]] : []
  );
  const after = addLines(removeLines(moved, [back]), were);
  if (!sameLines(after, moved)) {
    fresh.hidden = { axis, before: now, after };
    ops.push({ type: 'setHidden', sheet, axis, ranges: after });
  }
  return ops;
}

/** What events tell of a change of a sheet's lines. `base` has the sizes of the style sheet. */
export function lineChanges(
  before: SheetLines,
  after: SheetLines,
  base: { width: number; height: number },
  source: RowResizeDetail['source']
): { rows?: RowResizeDetail; columns?: ColumnResizeDetail; visibility: VisibilityChangeDetail[] } {
  const out: ReturnType<typeof lineChanges> = { visibility: [] };
  const rows: RowResizeDetail['rows'] = [];
  if (before.rowHeights !== after.rowHeights) {
    for (const row of new Set([...before.rowHeights.keys(), ...after.rowHeights.keys()])) {
      const height = after.rowHeights.get(row) ?? null;
      if ((before.rowHeights.get(row) ?? null) !== height) rows.push({ row, height });
    }
    rows.sort((a, b) => a.row - b.row);
  }
  const defaultRow = before.defaultRowHeight !== after.defaultRowHeight;
  if (rows.length > 0 || defaultRow) out.rows = { rows, ...(defaultRow ? { defaultHeight: after.defaultRowHeight ?? base.height } : {}), source };
  if (before.defaultColWidth !== after.defaultColWidth) out.columns = { columns: [], defaultWidth: after.defaultColWidth ?? base.width, source };
  for (const axis of ['row', 'col'] as const) {
    const lines = after[hiddenKey(axis)];
    if (!sameLines(before[hiddenKey(axis)], lines)) out.visibility.push({ axis, hidden: lines.map(([from, to]) => [from, to]), source });
  }
  return out;
}

/** Two sets of custom column widths are the same. */
export function sameWidths(a: ReadonlyMap<number, number>, b: ReadonlyMap<number, number>): boolean {
  if (a.size !== b.size) return false;
  for (const [col, width] of a) if (b.get(col) !== width) return false;
  return true;
}
