/**
 * The lines around cells as they are drawn: each cell draws its right and
 * bottom edge, and the first row and column their outer one. A line belongs
 * to both cells beside it, whichever has it stored.
 */
import { edgeBetween, edgeCss, edgeWidth } from '../formats/borders.js';
import { type BorderSide, type CellBorders, type CellFormat, type GridData, cellKey } from '../types.js';
import type { AxisLayout } from './axis-layout.js';

/** What the lines of a cell depend on. */
export interface BorderGrid {
  format(row: number, col: number): CellFormat | undefined;
  /** The next visible line, or -1 when there is none */
  nextRow(row: number): number;
  nextCol(col: number): number;
  /** Whether nothing visible is above, or left of, a line */
  isFirstRow(row: number): boolean;
  isFirstCol(col: number): boolean;
}

/** The lines a cell draws, or null when it has none of its own. */
export function edgesOf(row: number, col: number, grid: BorderGrid): CellBorders | null {
  const own = grid.format(row, col)?.borders;
  const nextRow = grid.nextRow(row);
  const nextCol = grid.nextCol(col);
  const below = nextRow < 0 ? undefined : grid.format(nextRow, col)?.borders?.top;
  const after = nextCol < 0 ? undefined : grid.format(row, nextCol)?.borders?.left;
  if (!own && !below && !after) return null;
  const edges: CellBorders = {};
  const bottom = edgeBetween(own?.bottom, below);
  const right = edgeBetween(own?.right, after);
  if (bottom) edges.bottom = bottom;
  if (right) edges.right = right;
  if (own?.top && grid.isFirstRow(row)) edges.top = own.top;
  if (own?.left && grid.isFirstCol(col)) edges.left = own.left;
  return bottom || right || edges.top || edges.left ? edges : null;
}

/** Padding at the sides of a cell's text, in px. */
export const CELL_PADDING = 4;
/** The grid line at the right and bottom of a cell without borders, in px. */
const GRID_LINE = 1;

/**
 * Lines as inline styles of the cell. A line is as wide as its style says;
 * the padding gives way, so that the text stays where it is without them.
 *
 * @param padding - At the left and right of the text, with any indent and what is beside it
 */
export function borderStyles(edges: CellBorders, padding: { left: number; right: number }): Record<string, string> {
  const styles: Record<string, string> = {};
  for (const side of Object.keys(edges) as BorderSide[]) styles[`border-${side}`] = edgeCss(edges[side]);
  if (edges.left) styles['padding-left'] = `${Math.max(1, padding.left - edgeWidth(edges.left))}px`;
  if (edges.right) styles['padding-right'] = `${Math.max(1, padding.right + GRID_LINE - edgeWidth(edges.right))}px`;
  // Cells are filled from their middle: what one end loses, the other gives up too
  const lost = (edges.bottom ? edgeWidth(edges.bottom) - GRID_LINE : 0) - edgeWidth(edges.top);
  if (lost > 0) styles['padding-top'] = `${lost}px`;
  else if (lost < 0) styles['padding-bottom'] = `${-lost}px`;
  return styles;
}

/** The lines of a sheet as it is shown, for `edgesOf()`. For one drawing: it keeps the formats it read. */
export function borderGrid(data: GridData, rows: AxisLayout, cols: AxisLayout): BorderGrid {
  const firstRow = rows.nearest(0);
  const firstCol = cols.nearest(0);
  // Each is asked for by its cell and by the ones above and before it
  const read = new Map<number, CellFormat | undefined>();
  return {
    format: (row, col) => {
      const at = row * cols.count + col;
      const known = read.get(at);
      if (known || read.has(at)) return known;
      const format = data.get(cellKey(row, col))?.format;
      read.set(at, format);
      return format;
    },
    nextRow: (row) => rows.next(row, 1),
    nextCol: (col) => cols.next(col, 1),
    isFirstRow: (row) => row === firstRow,
    isFirstCol: (col) => col === firstCol,
  };
}
