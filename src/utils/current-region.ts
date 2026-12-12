import type { SelectionRange } from '../types.js';

type Filled = (row: number, col: number) => boolean;

/**
 * Each edge moves outwards. When it stays on the same line, the last span
 * was empty and is wholly inside the new span. Skip it in a single step.
 */
function scanEdge(filled: Filled) {
  let emptyLine = -1;
  let first = 0;
  let last = 0;
  return (line: number, from: number, to: number) => {
    for (let i = from; i <= to; i++) {
      if (line === emptyLine && i === first) i = last;
      else if (filled(line, i)) return true;
    }
    emptyLine = line;
    first = from;
    last = to;
    return false;
  };
}

/** Expand the rectangle until its border, including the corners, is empty. */
export function currentRegion(
  row: number, col: number, rows: number, cols: number, filled: Filled
): SelectionRange | null {
  const top = scanEdge(filled);
  const bottom = scanEdge(filled);
  const inColumn = (c: number, r: number) => filled(r, c);
  const left = scanEdge(inColumn);
  const right = scanEdge(inColumn);
  let r0 = row;
  let r1 = row;
  let c0 = col;
  let c1 = col;
  let grew: boolean;
  do {
    const span = r1 - r0 + c1 - c0;
    const minCol = Math.max(0, c0 - 1);
    const maxCol = Math.min(cols - 1, c1 + 1);
    if (r0 > 0 && top(r0 - 1, minCol, maxCol)) r0--;
    if (r1 < rows - 1 && bottom(r1 + 1, minCol, maxCol)) r1++;
    const minRow = Math.max(0, r0 - 1);
    const maxRow = Math.min(rows - 1, r1 + 1);
    if (c0 > 0 && left(c0 - 1, minRow, maxRow)) c0--;
    if (c1 < cols - 1 && right(c1 + 1, minRow, maxRow)) c1++;
    grew = r1 - r0 + c1 - c0 > span;
  } while (grew);
  if (r0 === r1 && c0 === c1 && !filled(row, col)) return null;
  return { start: { row: r0, col: c0 }, end: { row: r1, col: c1 } };
}
