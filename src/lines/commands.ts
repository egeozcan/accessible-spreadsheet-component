/**
 * Commands on the rows and columns of a sheet: heights, hiding and showing,
 * default sizes. Each works out what it writes on the sheet as it is when it
 * is made (see `objects/command.ts`), so it is undone, redone and shared as
 * the commands on tables and charts are.
 */
import type { Operation } from '../collab/operation-types.js';
import type { Command, SheetView } from '../objects/command.js';
import { type LineRange, addLines, removeLines, sameLines } from '../utils/line-ranges.js';

export type Axis = 'row' | 'col';

/** What the user does with rows and columns, as `isCommandAllowed()` is asked about it */
export type LineCommand = 'rowHeight' | 'columnWidth' | 'hideRows' | 'unhideRows' | 'hideColumns' | 'unhideColumns';

/** The least and most a row can be high, in px */
export const MIN_ROW_HEIGHT = 12;
export const MAX_ROW_HEIGHT = 2000;
/** The same for the width of a column */
export const MIN_COL_WIDTH = 20;
export const MAX_COL_WIDTH = 2000;
/** One action sets the height of at most so many rows: each is a write of its own to everyone who edits along */
export const MAX_SIZED_ROWS = 10_000;

/** A size as it is stored: whole px, within what the axis allows. */
export function lineSize(axis: Axis, px: number): number {
  const [min, max] = axis === 'row' ? [MIN_ROW_HEIGHT, MAX_ROW_HEIGHT] : [MIN_COL_WIDTH, MAX_COL_WIDTH];
  return Math.round(Math.max(min, Math.min(max, px)));
}

const planned = (sheet: string, plan: (view: SheetView) => Operation[]): Command => ({
  sheet,
  plan(view) {
    const on = view.sheet(sheet);
    const ops = on ? plan(on) : [];
    return ops.length > 0 ? ops : null;
  },
});

/** Give rows a height, or null to let them fit their content again. */
export function setRowHeights(sheet: string, rows: ReadonlyArray<{ row: number; height: number | null }>): Command {
  return planned(sheet, (view) => {
    const changed = rows.filter(({ row, height }) => row < view.rows && view.rowHeight(row) !== height);
    return changed.length > 0 ? [{ type: 'setRowHeights', sheet, rows: changed.map(({ row, height }) => ({ row, height })) }] : [];
  });
}

/** Hide rows or columns by hand, or show those that were. */
export function changeHidden(sheet: string, axis: Axis, change: 'hide' | 'unhide', ranges: readonly LineRange[]): Command {
  return planned(sheet, (view) => {
    const now = view.hidden(axis);
    const next = change === 'hide' ? addLines(now, ranges) : removeLines(now, ranges);
    return sameLines(now, next) ? [] : [{ type: 'setHidden', sheet, axis, ranges: next }];
  });
}

/** Show everything that is hidden by hand on these axes, in one step. */
export function showAll(sheet: string, axes: readonly Axis[]): Command {
  return planned(sheet, (view) =>
    axes.filter((axis) => view.hidden(axis).length > 0).map((axis): Operation => ({ type: 'setHidden', sheet, axis, ranges: [] }))
  );
}

/** Sizes of the rows and columns without one of their own; null for the grid's. A size left out stays. */
export function setDefaultSizes(sheet: string, sizes: { rowHeight?: number | null; colWidth?: number | null }): Command {
  return planned(sheet, (view) => {
    const now = view.defaultSizes();
    const changed: typeof sizes = {};
    if (sizes.rowHeight !== undefined && sizes.rowHeight !== now.rowHeight) changed.rowHeight = sizes.rowHeight;
    if (sizes.colWidth !== undefined && sizes.colWidth !== now.colWidth) changed.colWidth = sizes.colWidth;
    return Object.keys(changed).length > 0 ? [{ type: 'setDefaultSizes', sheet, ...changed }] : [];
  });
}

/** Give every row or column of a sheet a size (null for the grid's): the default, with those that had their own back to it. */
export function setEverySize(sheet: string, axis: Axis, size: number | null): Command {
  return planned(sheet, (view) => {
    const ops: Operation[] = [];
    if (axis === 'row') {
      if (view.defaultSizes().rowHeight !== size) ops.push({ type: 'setDefaultSizes', sheet, rowHeight: size });
      const rows = view.sizedLines('row');
      if (rows.length > 0) ops.push({ type: 'setRowHeights', sheet, rows: rows.map((row) => ({ row, height: null })) });
      return ops;
    }
    if (view.defaultSizes().colWidth !== size) ops.push({ type: 'setDefaultSizes', sheet, colWidth: size });
    const cols = view.sizedLines('col');
    if (cols.length > 0) ops.push({ type: 'setColumnWidths', sheet, columns: cols.map((col) => ({ col, width: null })) });
    return ops;
  });
}
