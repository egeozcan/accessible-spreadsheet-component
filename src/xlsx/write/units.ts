/** Lengths of the grid as files have them, and what files have that say nothing of them. */
import { EMU_PER_PIXEL } from '../units.js';

/** The highest row Excel has, in points */
export const MAX_HEIGHT = 409.5;
/** The height a file gives rows that fit their content, in points */
export const USUAL_HEIGHT = 15;

/** Of fonts, in points: a hundredth of one at the finest. */
export function pixelsToPoints(px: number): number {
  return Math.round(px * 0.75 * 100) / 100;
}

/** Heights in points, fine enough for any hundredth of a px to come back. */
export function pixelsToHeight(px: number): number {
  return Math.round(px * 7500) / 1e4;
}

export function pixelsToEmu(px: number): number {
  return Math.round(px * EMU_PER_PIXEL);
}
