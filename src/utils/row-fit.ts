/** Which rows have to be measured to fit their cells: all others are as tall as the default. */
import type { CellFormat } from '../types.js';

/** What a row is in px when nothing says otherwise: `--ls-cell-height` */
export const DEFAULT_ROW_HEIGHT = 28;

/** Line height of cell text for its size, and what is around it */
const LINE = 1.2;
const PADDING = 4;

/** Whether a cell that shows something may need a row taller than `height`: its text wraps, or is too large. */
export function mayNeedHeight(format: CellFormat | undefined, height = DEFAULT_ROW_HEIGHT): boolean {
  return Boolean(format?.wrap) || (format?.fontSize ?? 0) * LINE + PADDING > height;
}
