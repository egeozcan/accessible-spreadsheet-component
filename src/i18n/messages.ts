/**
 * User-visible text: the messages of the grid and its parts, in English and
 * Turkish. Developer-facing errors (`RangeError`, `TypeError` from the API)
 * are not messages and stay English. What works without the grid (the engine,
 * the chart, the converter) takes its messages from `localize.ts` and `ns/`,
 * so that it doesn't load these.
 */
import { type Localization, type Localizer, localizer } from './localize.js';
import type { SpreadsheetStrings, SpreadsheetStringsOverride } from './strings.js';
import { enStrings } from './strings-en.js';
import { trStrings } from './strings-tr.js';

export { Localization, formatMessage, mergeStrings } from './localize.js';
export type { Message, MessageParams, PluralMessage } from './localize.js';

const ALL: Localizer<SpreadsheetStrings> = localizer(enStrings, trStrings);

/** English, with no locale asked for: today's behaviour. */
export const DEFAULT_LOCALIZATION: Localization = ALL.standard;

/**
 * The localisation for a `locale` attribute and a `strings` override. No
 * locale and no override give `DEFAULT_LOCALIZATION` itself.
 */
export function resolveLocalization(
  locale: string | null | undefined,
  overrides?: SpreadsheetStringsOverride | null
): Localization {
  return ALL.resolve(locale, overrides);
}
