/** What reading and writing the sizes of rows and columns share. */
import { GRID_COLUMN, pixelsToWidth } from './units.js';

/** The width of the grid's columns, in a file's units */
export const DEFAULT_WIDTH = pixelsToWidth(GRID_COLUMN);
/** The widest column Excel has, in digits */
export const MAX_WIDTH = 255;
/** `baseColWidth` of a file that has none: columns of 64 px, shown as 8.43 */
export const USUAL_DIGITS = 8;
