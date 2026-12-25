/**
 * How merged cells are drawn: which are in view, how large they are and
 * which lines are around them. A merge is drawn in the place of its first
 * visible cell, larger than its row and column, which keep their size.
 */
import type { MergeIndex, MergedCell } from '../merges/merge.js';
import { MergeIndex as Index, NO_MERGES } from '../merges/merge.js';
import { edgeBetween } from '../formats/borders.js';
import type { BorderSide, CellBorders, CellCoord, SheetMerge } from '../types.js';
import type { AxisLayout } from './axis-layout.js';
import type { BorderGrid } from './cell-borders.js';
import { type Pane, placeOf, renderedLines, spanSize } from './window.js';

/** Keeps the index of the sheet's merges until they or its lines change. */
export class MergeMemo {
  private _made: { list: readonly SheetMerge[]; index: MergeIndex } | null = null;

  get(list: readonly SheetMerge[], rows: () => AxisLayout, cols: () => AxisLayout): MergeIndex {
    if (list.length === 0) return NO_MERGES;
    const axes = { rows: rows(), cols: cols() };
    const made = this._made;
    if (made?.list === list && made.index.rows === axes.rows && made.index.cols === axes.cols) return made.index;
    const index = new Index(list, axes);
    this._made = { list, index };
    return index;
  }
}

/** Neighbouring visible lines as one run each. */
function runs(axis: AxisLayout, lines: readonly number[]): Array<[from: number, to: number]> {
  const out: Array<[number, number]> = [];
  for (const line of lines) {
    const last = out[out.length - 1];
    if (last && axis.next(last[1], 1) === line) last[1] = line;
    else out.push([line, line]);
  }
  return out;
}

/** The rows and columns to render, with those where a merge starts that reaches into what is in view. */
export function linesToRender(
  rows: Pane,
  cols: Pane,
  extras: readonly CellCoord[],
  merges: MergeIndex
): { rows: number[]; cols: number[] } {
  const extraRows = extras.map(({ row }) => row);
  const extraCols = extras.map(({ col }) => col);
  const lines = { rows: renderedLines(rows, extraRows), cols: renderedLines(cols, extraCols, true) };
  if (merges.size === 0) return lines;
  const [knownRows, knownCols] = [new Set(lines.rows), new Set(lines.cols)];
  const before = knownRows.size + knownCols.size;
  const colRuns = runs(cols.axis, lines.cols);
  for (const [top, bottom] of runs(rows.axis, lines.rows)) {
    for (const [left, right] of colRuns) {
      for (const { range } of merges.intersecting({ start: { row: top, col: left }, end: { row: bottom, col: right } })) {
        // Between lines that are shown there can be some whose rows or columns are all hidden
        const display = merges.mergeAt(range.start)?.display;
        if (!display) continue;
        knownRows.add(display.row);
        knownCols.add(display.col);
      }
    }
  }
  if (knownRows.size + knownCols.size === before) return lines;
  const sorted = (set: Set<number>) => [...set].sort((a, b) => a - b);
  return { rows: sorted(knownRows), cols: sorted(knownCols) };
}

/** Whether a cell has the content of a merge within its row, which is as high as that needs. Rows that are merged are not fitted to it. */
export function mergedInRow({ anchor, range }: MergedCell, row: number, col: number): boolean {
  return range.end.row === range.start.row && anchor.row === row && anchor.col === col;
}

/** Inline styles of the cell a merge is shown as. */
export function mergedStyles(rows: Pane, cols: Pane, { display, range }: MergedCell): Record<string, string> {
  const { row, col } = display!;
  const height = spanSize(rows, row, range.end.row);
  const styles: Record<string, string> = {
    width: `${spanSize(cols, col, range.end.col)}px`,
    height: `${height}px`,
    // Its row stays as high as it is
    'margin-bottom': `${rows.axis.size(row) - height}px`,
  };
  // Frozen by its column only, it is as high up as the cells of the frozen rows, which it slides under
  if (row >= rows.frozen && col < cols.frozen) {
    const { covered } = placeOf(rows, row, range.end.row);
    if (covered > 0 && range.end.col >= cols.frozen) styles['clip-path'] = `inset(${Math.min(covered, height)}px 0 0 0)`;
  }
  return styles;
}

/**
 * The lines around a merge. They are those stored on the cells along its
 * outline, so that they are there again when it is taken apart; along one
 * side the first one there is drawn.
 */
export function mergedEdges({ display, range }: MergedCell, grid: BorderGrid, rows: AxisLayout, cols: AxisLayout): CellBorders | null {
  const { row: top, col: left } = display!;
  const bottom = rows.isHidden(range.end.row) ? rows.next(range.end.row, -1) : range.end.row;
  const right = cols.isHidden(range.end.col) ? cols.next(range.end.col, -1) : range.end.col;
  const below = grid.nextRow(bottom);
  const after = grid.nextCol(right);
  const at = (row: number, col: number, side: BorderSide) => (row < 0 || col < 0 ? undefined : grid.format(row, col)?.borders?.[side]);
  const along = (from: number, to: number, axis: AxisLayout, edge: (line: number) => ReturnType<typeof edgeBetween>) => {
    for (let line = from; line >= 0 && line <= to; line = axis.next(line, 1)) {
      const found = edge(line);
      if (found) return found;
    }
    return undefined;
  };
  const edges: CellBorders = {};
  const set = (side: BorderSide, edge: ReturnType<typeof along>) => {
    if (edge) edges[side] = edge;
  };
  set('bottom', along(left, right, cols, (c) => edgeBetween(at(bottom, c, 'bottom'), at(below, c, 'top'))));
  set('right', along(top, bottom, rows, (r) => edgeBetween(at(r, right, 'right'), at(r, after, 'left'))));
  if (grid.isFirstRow(top)) set('top', along(left, right, cols, (c) => at(top, c, 'top')));
  if (grid.isFirstCol(left)) set('left', along(top, bottom, rows, (r) => at(r, left, 'left')));
  return Object.keys(edges).length > 0 ? edges : null;
}
