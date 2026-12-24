/**
 * What reads and writes a worksheet, feature by feature. A new feature is a
 * file with a `SheetPart` and a function that writes, listed here; what it
 * claims is then no longer reported as left out (`unsupported.ts`).
 */
import { CONDITIONAL, writeConditional } from './conditional.js';
import { DRAWINGS, writeDrawings } from './drawings.js';
import { FILTER, writeFilter } from './filter.js';
import { PROTECTION, writeProtection } from './protection.js';
import type { SheetPart } from './reading.js';
import { SIZES, writeSizes } from './sizes.js';
import { SPARKLINES_PART, writeSparklines } from './sparklines.js';
import { TABLES_PART, writeTables } from './tables.js';
import { VIEW, writeView } from './view.js';
import type { SheetWriting } from './writing.js';

/** In the order they finish: a filter explains hidden rows before `SIZES` reports the others; drawings need the widths. */
export const READERS: readonly SheetPart[] = [VIEW, TABLES_PART, FILTER, SIZES, PROTECTION, CONDITIONAL, SPARKLINES_PART, DRAWINGS];

/** In the order related parts are read in (`SheetMemo.hash`). */
export const WRITERS: ReadonlyArray<(target: SheetWriting, active: boolean) => void | Promise<void>> = [
  writeView, writeTables, writeFilter, writeSizes, writeProtection, writeConditional, writeSparklines, writeDrawings,
];
