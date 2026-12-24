/**
 * Lines around cells. A line between two cells belongs to both: either may
 * have it stored, `edgeBetween()` says which one is seen, and commands
 * (`borderPreset()`) write both sides.
 */
import type { BorderEdge, BorderSide, BorderStyle, CellBorders, SelectionRange } from '../types.js';
import { luminance, parseColor } from './contrast.js';

export const BORDER_SIDES: readonly BorderSide[] = ['top', 'right', 'bottom', 'left'];

/** Every style, from the lightest to the heaviest. */
export const BORDER_STYLES: readonly BorderStyle[] = ['hair', 'dotted', 'dashed', 'thin', 'medium', 'double', 'thick'];

/** A change to a cell's borders: a side that is left out stays, `null` removes one. */
export type BorderChange = Partial<Record<BorderSide, BorderEdge | null>>;

/** Borders with a change made to them; undefined when no side is left. */
export function mergeBorders(borders: CellBorders | null | undefined, change: BorderChange | null | undefined): CellBorders | undefined {
  const out: CellBorders = {};
  for (const side of BORDER_SIDES) {
    const next = change?.[side];
    const edge = next === undefined ? borders?.[side] : next;
    if (edge) out[side] = { ...edge };
  }
  return Object.keys(out).length > 0 ? out : undefined;
}

/** How dark a line is: 0 for black and for a line without a color of its own, which is drawn in the text color. */
function lightness(edge: BorderEdge): number {
  const color = edge.color === undefined ? null : parseColor(edge.color);
  return color ? luminance(color) : 0;
}

/**
 * The one line seen between two cells that both may have one there: the
 * heavier, then the darker, then that of the right or lower cell.
 *
 * @param a - The left or upper cell's line
 * @param b - The right or lower cell's
 */
export function edgeBetween(a: BorderEdge | null | undefined, b: BorderEdge | null | undefined): BorderEdge | undefined {
  if (!a || !b) return a ?? b ?? undefined;
  const weight = BORDER_STYLES.indexOf(a.style) - BORDER_STYLES.indexOf(b.style);
  if (weight !== 0) return weight > 0 ? a : b;
  return lightness(a) < lightness(b) ? a : b;
}

/**
 * What a border command does to a range: all lines, those around it, those
 * inside it, one side of it, or none (`none` removes all of them).
 */
export type BorderPreset = 'none' | 'all' | 'outline' | 'inside' | 'insideHorizontal' | 'insideVertical' | BorderSide;

/**
 * The changes a border command makes, by cell key. The cells next to the
 * range are among them, since a line on the range's edge is theirs too.
 *
 * @param edge - The line to draw. Ignored by `none`; null removes the lines the preset names
 * @param size - Of the sheet, whose edges have no cells beyond them
 */
export function borderPreset(
  { start, end }: SelectionRange,
  preset: BorderPreset,
  edge: BorderEdge | null,
  size: { rows: number; cols: number } = { rows: Infinity, cols: Infinity }
): Map<string, BorderChange> {
  const line = preset === 'none' ? null : edge;
  const everything = preset === 'none' || preset === 'all';
  const draws = (side: BorderSide) => everything || preset === 'outline' || preset === side;
  const across = everything || preset === 'inside' || preset === 'insideHorizontal';
  const down = everything || preset === 'inside' || preset === 'insideVertical';
  const changes = new Map<string, BorderChange>();
  const set = (row: number, col: number, side: BorderSide) => {
    if (row < 0 || col < 0 || row >= size.rows || col >= size.cols) return;
    const key = `${row}:${col}`;
    let change = changes.get(key);
    if (!change) changes.set(key, (change = {}));
    change[side] = line && { ...line };
  };
  for (let row = start.row; row <= end.row; row++) {
    for (let col = start.col; col <= end.col; col++) {
      if (row === start.row ? draws('top') : across) {
        set(row, col, 'top');
        if (row === start.row) set(row - 1, col, 'bottom');
      }
      if (row === end.row ? draws('bottom') : across) {
        set(row, col, 'bottom');
        if (row === end.row) set(row + 1, col, 'top');
      }
      if (col === start.col ? draws('left') : down) {
        set(row, col, 'left');
        if (col === start.col) set(row, col - 1, 'right');
      }
      if (col === end.col ? draws('right') : down) {
        set(row, col, 'right');
        if (col === end.col) set(row, col + 1, 'left');
      }
    }
  }
  return changes;
}

/** The lines of a range, as the format dialog shows them: around it, and between its rows and columns. */
export type RangeEdge = BorderSide | 'insideHorizontal' | 'insideVertical';

export const RANGE_EDGES: readonly RangeEdge[] = ['top', 'bottom', 'left', 'right', 'insideHorizontal', 'insideVertical'];

/** What a command does to the lines of a range: an edge that is left out stays, `null` removes it. */
export type RangeBorderChange = Partial<Record<RangeEdge, BorderEdge | null>>;

/** `borderPreset()` for several edges at once, each with a line of its own. */
export function changeRangeBorders(
  range: SelectionRange,
  edges: RangeBorderChange,
  size?: { rows: number; cols: number }
): Map<string, BorderChange> {
  const changes = new Map<string, BorderChange>();
  for (const name of RANGE_EDGES) {
    const edge = edges[name];
    if (edge === undefined) continue;
    for (const [key, change] of borderPreset(range, name, edge, size)) changes.set(key, { ...changes.get(key), ...change });
  }
  return changes;
}

/** What a preset does to each line of a range. Lines not named stay; `none` ignores the edge. */
export function presetEdges(preset: BorderPreset, edge: BorderEdge | null): RangeBorderChange {
  if (preset === 'none') return Object.fromEntries(RANGE_EDGES.map((name) => [name, null]));
  const named = RANGE_EDGES.filter((name) => {
    const inside = name === 'insideHorizontal' || name === 'insideVertical';
    return preset === 'all' || preset === name || (preset === 'outline' && !inside) || (preset === 'inside' && inside);
  });
  return Object.fromEntries(named.map((name) => [name, edge]));
}

/**
 * The lines a range has: the edge that all of one kind are, `mixed` where
 * they differ or only some are there, null where there are none.
 *
 * @param cells - The cells in and around the range that have borders; others may be among them
 */
export function bordersOfRange(
  { start, end }: SelectionRange,
  cells: Iterable<readonly [row: number, col: number, borders: CellBorders]>
): Record<RangeEdge, BorderEdge | 'mixed' | null> {
  // Lines by place: `across` above a row, `down` left of a column
  const lines: Record<'across' | 'down', Map<string, BorderEdge>> = { across: new Map(), down: new Map() };
  const add = (axis: 'across' | 'down', row: number, col: number, edge: BorderEdge | undefined, first: boolean) => {
    if (!edge) return;
    if (axis === 'across' ? col < start.col || col > end.col || row < start.row || row > end.row + 1 : row < start.row || row > end.row || col < start.col || col > end.col + 1) return;
    const key = `${row}:${col}`;
    const other = lines[axis].get(key);
    lines[axis].set(key, first ? edgeBetween(edge, other)! : edgeBetween(other, edge)!);
  };
  for (const [row, col, borders] of cells) {
    add('across', row, col, borders.top, false);
    add('across', row + 1, col, borders.bottom, true);
    add('down', row, col, borders.left, false);
    add('down', row, col + 1, borders.right, true);
  }
  const rows = end.row - start.row + 1;
  const cols = end.col - start.col + 1;
  const state = (axis: 'across' | 'down', expected: number, at: (row: number, col: number) => boolean): BorderEdge | 'mixed' | null => {
    const found = [...lines[axis]].filter(([key]) => at(...(key.split(':').map(Number) as [number, number]))).map(([, edge]) => edge);
    if (found.length === 0) return null;
    const [first] = found;
    return found.length === expected && found.every((e) => e.style === first.style && e.color === first.color) ? first : 'mixed';
  };
  return {
    top: state('across', cols, (row) => row === start.row),
    bottom: state('across', cols, (row) => row === end.row + 1),
    left: state('down', rows, (_, col) => col === start.col),
    right: state('down', rows, (_, col) => col === end.col + 1),
    insideHorizontal: state('across', cols * (rows - 1), (row) => row > start.row && row <= end.row),
    insideVertical: state('down', rows * (cols - 1), (_, col) => col > start.col && col <= end.col),
  };
}

const CSS_LINES: Readonly<Record<BorderStyle, string>> = {
  hair: '1px dotted',
  dotted: '2px dotted',
  dashed: '1px dashed',
  thin: '1px solid',
  medium: '2px solid',
  double: '3px double',
  thick: '3px solid',
};

/** What a line takes, in px. */
export function edgeWidth(edge: BorderEdge | null | undefined): number {
  return edge ? parseInt(CSS_LINES[edge.style], 10) : 0;
}

/** A line as a CSS `border-…` value. Without a color of its own it has the grid's text color. */
export function edgeCss(edge: BorderEdge | null | undefined): string {
  return edge ? `${CSS_LINES[edge.style]} ${edge.color ?? 'var(--ls-text-color, #333)'}` : 'none';
}
