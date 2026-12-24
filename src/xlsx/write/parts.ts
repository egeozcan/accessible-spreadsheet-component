/** What writes a worksheet, feature by feature: a function for each `SheetPart` of `../read/parts.ts`. */
import type { SheetWriting } from './sheet.js';
import { writeView } from './view.js';
import { writeTables } from './tables.js';
import { writeFilter } from './filter.js';
import { writeSizes } from './sizes.js';
import { writeProtection } from './protection.js';
import { writeConditional } from './conditional.js';
import { writeSparklines } from './sparklines.js';
import { writeDrawings } from './drawings.js';

/** In the order related parts are read in (`SheetMemo.hash`). */
export const WRITERS: ReadonlyArray<(target: SheetWriting, active: boolean) => void | Promise<void>> = [
  writeView, writeTables, writeFilter, writeSizes, writeProtection, writeConditional, writeSparklines, writeDrawings,
];
