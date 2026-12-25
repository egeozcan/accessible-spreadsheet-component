/**
 * How messages become text, without the messages: what the engine, the chart
 * and the converter need, which have only their own (`localizer()`). The
 * grid's, all of them, are in `messages.ts`.
 */
import { type LocaleDefinition, resolveLocale } from '../locale/locale.js';
import type { SpreadsheetStrings } from './strings.js';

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
export function formatMessage(message: Message, params?: MessageParams, tag = 'en-US'): string {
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

/** Messages to replace, by part; those of a part that `S` hasn't got are left out. */
type Overrides = { [part: string]: object | undefined };

/** `base` with each namespace's messages replaced by those `overrides` has. */
export function mergeStrings<S extends object>(base: S, overrides: Overrides | null | undefined): S {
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
  return out as unknown as S;
}

/**
 * What a grid and its parts show text with: the locale (numbers, dates,
 * formula syntax), its messages, and whether a locale was asked for at all
 * (`explicit`: without one, the grid behaves exactly as before localisation
 * existed, the browser's collator included). `S` is the messages it has.
 */
export class Localization<S extends object = SpreadsheetStrings> {
  constructor(
    readonly locale: LocaleDefinition,
    readonly strings: S,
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

/** Localisations with messages in English and Turkish. */
export interface Localizer<S extends object> {
  /** English, with no locale asked for */
  readonly standard: Localization<S>;
  /** For a `locale` attribute and a `strings` override; without either `standard` itself */
  resolve(locale: string | null | undefined, overrides?: Overrides | null): Localization<S>;
}

/** Turkish for `tr`, English for everything else. */
export function localizer<S extends object>(en: S, tr: S): Localizer<S> {
  const standard = new Localization(resolveLocale(undefined), en, false);
  return {
    standard,
    resolve(locale, overrides) {
      if (!locale && !overrides) return standard;
      const def = resolveLocale(locale || undefined);
      return new Localization(def, mergeStrings(def.tag.toLowerCase().split('-')[0] === 'tr' ? tr : en, overrides), !!locale);
    },
  };
}
