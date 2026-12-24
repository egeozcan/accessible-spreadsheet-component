/** What reading and writing the sizes of rows and columns share. */
import { GRID_COLUMN, pixelsToWidth } from './units.js';

/** The width of the grid's columns, in a file's units */
export const DEFAULT_WIDTH = pixelsToWidth(GRID_COLUMN);
/** The widest column and the highest row Excel has: in digits and in points */
export const MAX_WIDTH = 255;
export const MAX_HEIGHT = 409.5;
/** `baseColWidth` of a file that has none: columns of 64 px, shown as 8.43 */
export const USUAL_DIGITS = 8;
/** The height a file gives rows that fit their content, in points */
export const USUAL_HEIGHT = 15;

/** Heights in points, fine enough for any hundredth of a px to come back. */
export function pixelsToHeight(px: number): number {
  return Math.round(px * 7500) / 1e4;
}
