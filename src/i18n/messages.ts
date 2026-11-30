/**
 * User-visible text: messages, plurals and the resolved localisation a grid
 * hands to its parts. Developer-facing errors (`RangeError`, `TypeError` from
 * the API) are not messages and stay English.
 */
import { type LocaleDefinition, resolveLocale } from '../locale/locale.js';
import type { SpreadsheetStrings, SpreadsheetStringsOverride } from './strings.js';
import { enStrings } from './strings-en.js';
import { trStrings } from './strings-tr.js';

/**
 * A message with forms for different counts, chosen with `Intl.PluralRules`
 * for the `count` parameter. `zero` is used for a count of 0 when present,
 * whatever the language's rules say.
 */
export interface PluralMessage {
  zero?: string;
  one?: string;
  two?: string;
  few?: string;
  many?: string;
  other: string;
}

/** A message: text with `{name}` placeholders, or a plural message. */
export type Message = string | PluralMessage;

/** Values for a message's `{name}` placeholders; `count` also picks a plural form. */
export type MessageParams = Record<string, string | number>;

const pluralRules = new Map<string, Intl.PluralRules>();

function pluralRulesFor(tag: string): Intl.PluralRules {
  let rules = pluralRules.get(tag);
  if (!rules) {
    rules = new Intl.PluralRules(tag);
    pluralRules.set(tag, rules);
  }
  return rules;
}

/**
 * A message as text: the plural form for `params.count` (if the message has
 * forms), with every `{name}` that has a parameter replaced by it. Unknown
 * placeholders are left as they are.
 */
export function formatMessage(message: Message, params: MessageParams | undefined, tag = 'en-US'): string {
  let text: string;
  if (typeof message === 'string') {
    text = message;
  } else {
    const count = Number(params?.count ?? 0);
    if (count === 0 && message.zero !== undefined) text = message.zero;
    else text = message[pluralRulesFor(tag).select(count)] ?? message.other;
  }
  if (!params || !text.includes('{')) return text;
  return text.replace(/\{(\w+)\}/g, (whole, name: string) =>
    Object.prototype.hasOwnProperty.call(params, name) ? String(params[name]) : whole
  );
}

/** The string table for a locale: Turkish for `tr`, English for everything else. */
export function stringsFor(locale: LocaleDefinition): SpreadsheetStrings {
  return locale.tag.toLowerCase().split('-')[0] === 'tr' ? trStrings : enStrings;
}

/** `base` with each namespace's messages replaced by those `overrides` has. */
export function mergeStrings(base: SpreadsheetStrings, overrides: SpreadsheetStringsOverride | null | undefined): SpreadsheetStrings {
  if (!overrides) return base;
  const out = { ...base } as unknown as Record<string, Record<string, unknown>>;
  for (const [ns, messages] of Object.entries(overrides)) {
    if (!Object.prototype.hasOwnProperty.call(base, ns) || !messages || typeof messages !== 'object') continue;
    const merged = { ...out[ns] };
    for (const [key, message] of Object.entries(messages)) {
      if (Object.prototype.hasOwnProperty.call(merged, key) && message !== undefined) merged[key] = message;
    }
    out[ns] = merged;
  }
  return out as unknown as SpreadsheetStrings;
}

/**
 * What a grid and its parts show text with: the locale (numbers, dates,
 * formula syntax), its messages, and whether a locale was asked for at all
 * (`explicit`: without one, the grid behaves exactly as before localisation
 * existed, the browser's collator included).
 */
export class Localization {
  constructor(
    readonly locale: LocaleDefinition,
    readonly strings: SpreadsheetStrings,
    readonly explicit: boolean
  ) {}

  /** The locale's BCP-47 tag (`en-US`, `tr-TR`). */
  get tag(): string {
    return this.locale.tag;
  }

  /** A message as text, in this locale's plural rules. */
  t(message: Message, params?: MessageParams): string {
    return formatMessage(message, params, this.locale.tag);
  }
}

/** English, with no locale asked for: today's behaviour. */
export const DEFAULT_LOCALIZATION = new Localization(resolveLocale(undefined), enStrings, false);

/**
 * The localisation for a `locale` attribute and a `strings` override. No
 * locale and no override give `DEFAULT_LOCALIZATION` itself.
 */
export function resolveLocalization(
  locale: string | null | undefined,
  overrides?: SpreadsheetStringsOverride | null
): Localization {
  if (!locale && !overrides) return DEFAULT_LOCALIZATION;
  const def = resolveLocale(locale || undefined);
  return new Localization(def, mergeStrings(stringsFor(def), overrides), !!locale);
}
