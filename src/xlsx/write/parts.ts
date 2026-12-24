/** What writes a worksheet, feature by feature: a function for each `SheetPart` of `../read/parts.ts`. */
import type { SheetWriting } from './sheet.js';
import { writeView } from './view.js';
import { writeTables } from './tables.js';
import { writeFilter } from './filter.js';
import { writeSizes } from './sizes.js';
import { writeMerges } from './merges.js';
import { writeProtection } from './protection.js';
import { writeConditional } from './conditional.js';
import { writeValidations } from './validation.js';
import { writeSparklines } from './sparklines.js';
import { writeDrawings } from './drawings.js';
import { writeComments } from './comments.js';
import { writeSlicers } from './slicers.js';
import { writeScenarios } from './scenarios.js';

/** In the order related parts are read in (`SheetMemo.hash`). */
export const WRITERS: ReadonlyArray<(target: SheetWriting, active: boolean) => void | Promise<void>> = [
  writeView, writeTables, writeComments, writeSlicers, writeFilter, writeSizes, writeMerges, writeScenarios, writeProtection, writeConditional, writeValidations, writeSparklines,
  writeDrawings,
];
