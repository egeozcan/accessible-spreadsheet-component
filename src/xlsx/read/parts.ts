/**
 * What reads a worksheet, feature by feature. A new feature is a file with
 * a `SheetPart`, listed here; what it claims is then no longer reported as
 * left out (`unsupported.ts`). Its other half is in `../write/parts.ts`.
 */
import type { SheetPart } from './sheet.js';
import { VIEW } from './view.js';
import { TABLES_PART } from './tables.js';
import { FILTER } from './filter.js';
import { SIZES } from './sizes.js';
import { PROTECTION } from './protection.js';
import { CONDITIONAL } from './conditional.js';
import { SPARKLINES_PART } from './sparklines.js';
import { DRAWINGS } from './drawings.js';

/** In the order they finish: a filter explains hidden rows before `SIZES` reports the others; drawings need the widths. */
export const READERS: readonly SheetPart[] = [VIEW, TABLES_PART, FILTER, SIZES, PROTECTION, CONDITIONAL, SPARKLINES_PART, DRAWINGS];
