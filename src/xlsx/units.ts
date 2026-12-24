/** Lengths as files give them and as the grid has them, in CSS pixels. */

/** Width of a digit in the font widths are counted in (Calibri 11 at 96 dpi). */
const DIGIT = 7;
/** Default size of the grid's cells (`--ls-cell-width`, `--ls-cell-height`), in px. */
export const GRID_COLUMN = 100;
export const GRID_ROW = 28;
const EMU_PER_PIXEL = 9525;

/** Column widths are counted in digits of the default font, padding included. */
export function widthToPixels(width: number): number {
  return Math.round(width * DIGIT);
}

/** A column for so many digits: with room at its sides, in steps of 8 px, as Excel makes them. */
export function digitsToPixels(digits: number): number {
  return Math.ceil((digits * DIGIT + 5) / 8) * 8;
}

export function pixelsToWidth(px: number): number {
  return Math.round((Math.max(1, Math.round(px)) / DIGIT) * 1e6) / 1e6;
}

/** Sizes of fonts and rows are in points, a hundredth of one at the finest. */
export function pointsToPixels(points: number): number {
  return Math.round((points / 0.75) * 100) / 100;
}

export function pixelsToPoints(px: number): number {
  return Math.round(px * 0.75 * 100) / 100;
}

export function emuToPixels(emu: number): number {
  return Math.round(emu / EMU_PER_PIXEL);
}

export function pixelsToEmu(px: number): number {
  return Math.round(px * EMU_PER_PIXEL);
}
