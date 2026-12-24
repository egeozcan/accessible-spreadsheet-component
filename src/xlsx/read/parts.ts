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
import { MERGES_PART } from './merges.js';
import { PROTECTION } from './protection.js';
import { CONDITIONAL } from './conditional.js';
import { VALIDATION } from './validation.js';
import { SPARKLINES_PART } from './sparklines.js';
import { DRAWINGS } from './drawings.js';
import { COMMENTS_PART } from './comments.js';
import { SLICERS_PART } from './slicers.js';
import { SCENARIOS_PART } from './scenarios.js';
import { PIVOT_TABLES } from './pivot-tables.js';

/** In the order they finish: filters explain hidden rows before `SIZES` takes the others; drawings need the sizes, slicers the drawings, protection what there is to protect. */
export const READERS: readonly SheetPart[] = [
  VIEW, PIVOT_TABLES, TABLES_PART, COMMENTS_PART, FILTER, SIZES, MERGES_PART, SCENARIOS_PART, CONDITIONAL, VALIDATION, SPARKLINES_PART, DRAWINGS, SLICERS_PART, PROTECTION,
];
