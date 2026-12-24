import { type NumberFormatOptions, dateToSerial } from '../types.js';
import type { LocaleDefinition } from '../locale/locale.js';
import { canonicalizeFormula } from './formula-locale.js';

/** A typed value recognised as a number, with the format Excel would give it. */
export interface ParsedInput {
  /** The plain number to store as the cell's raw value, e.g. `"0.15"` for `15%` */
  value: string;
  /** The number format the input implies */
  numberFormat: NumberFormatOptions;
}

const CURRENCY_SYMBOLS = ['$', '€', '£', '¥'];

/** Digits with optional thousands separators in groups of three, and decimals. */
const GROUPED = /^(\d{1,3}(?:,\d{3})+|\d+)(\.\d+)?$/;
const PLAIN = /^(\d+)?(\.\d+)?$/;

/** Count the decimals of a number written as text (`"1.50"` → 2). */
function decimalsOf(fraction: string | undefined): number {
  return fraction ? fraction.length - 1 : 0;
}

/** `text` times 10^exp as a string, without float noise (`1.1`, -2 → `"0.011"`). */
function shiftDecimal(text: string, exp: number): string {
  return String(parseFloat(`${text}e${exp}`));
}

function parseTime(h: string, m: string, s: string | undefined): number | null {
  const hours = Number(h);
  const minutes = Number(m);
  const seconds = s === undefined ? 0 : Number(s);
  if (hours > 23 || minutes > 59 || seconds > 59) return null;
  return (hours * 3600 + minutes * 60 + seconds) / 86400;
}

/** Serial for an ISO-ordered date, or null when the day doesn't exist (2026-02-30). */
function parseDate(y: string, mo: string, d: string): number | null {
  const year = Number(y);
  const month = Number(mo) - 1;
  const day = Number(d);
  if (month < 0 || month > 11 || day < 1) return null;
  const serial = dateToSerial(year, month, day);
  // dateToSerial rolls overflowing days into the next month; reject those
  if (dateToSerial(year, month + 1, 1) <= serial) return null;
  return serial;
}

/** A year-first date (optionally with a time) or a time of day, as `parseInput` reads them. */
function yearFirstDateOrTime(text: string): ParsedInput | null {
  // Date, optionally with a time
  const date = /^(\d{4})[-/](\d{1,2})[-/](\d{1,2})(?:[ T](\d{1,2}):(\d{2})(?::(\d{2}))?)?$/.exec(text);
  if (date) {
    const day = parseDate(date[1], date[2], date[3]);
    if (day === null) return null;
    if (date[4] === undefined) {
      return { value: String(day), numberFormat: { type: 'date', datePattern: 'YYYY-MM-DD' } };
    }
    const time = parseTime(date[4], date[5], date[6]);
    if (time === null) return null;
    return {
      value: String(day + time),
      numberFormat: { type: 'date', datePattern: date[6] === undefined ? 'YYYY-MM-DD HH:mm' : 'YYYY-MM-DD HH:mm:ss' },
    };
  }

  // Time of day
  const time = /^(\d{1,2}):(\d{2})(?::(\d{2}))?$/.exec(text);
  if (time) {
    const t = parseTime(time[1], time[2], time[3]);
    if (t === null) return null;
    return {
      value: String(t),
      numberFormat: { type: 'date', datePattern: time[3] === undefined ? 'HH:mm' : 'HH:mm:ss' },
    };
  }

  return null;
}

/**
 * Recognise typed input that Excel would store as a number with a format:
 *
 * - percentages: `15%`, `-2.5 %` → 0.15 / -0.025 as a percent
 * - currency: `$1,200`, `-€3.50`, `£-3` → a currency number with that symbol
 * - grouped numbers: `1,234,567.8` → a number with thousands separators
 * - dates: `2026-01-05`, `2026/1/5` → a date serial shown as `YYYY-MM-DD`
 * - times: `14:30`, `9:05:30` → a fraction of a day shown as `HH:mm(:ss)`
 * - both: `2026-01-05 14:30`
 *
 * Only unambiguous, year-first dates are recognised (`1/5/2026` could be
 * January or May). Returns null for anything else, including plain numbers,
 * which need no format. Leading and trailing spaces are ignored.
 */
export function parseInput(input: string): ParsedInput | null {
  const text = input.trim();
  if (text === '' || text.startsWith('=')) return null;

  // Percent
  const pct = /^([+-]?)\s*(\d[\d,]*(?:\.\d+)?|\.\d+)\s*%$/.exec(text);
  if (pct) {
    const digits = pct[2];
    const m = GROUPED.exec(digits) ?? PLAIN.exec(digits);
    if (!m) return null;
    const value = shiftDecimal(pct[1] + digits.replace(/,/g, ''), -2);
    return { value, numberFormat: { type: 'percent', decimals: decimalsOf(m[2]) } };
  }

  // Currency: sign before or after the symbol
  const cur = /^([+-]?)(\S)\s?([+-]?)(\d[\d,]*(?:\.\d+)?|\.\d+)$/.exec(text);
  if (cur && CURRENCY_SYMBOLS.includes(cur[2]) && !(cur[1] && cur[3])) {
    const digits = cur[4];
    const m = GROUPED.exec(digits) ?? PLAIN.exec(digits);
    if (!m) return null;
    const sign = cur[1] === '-' || cur[3] === '-' ? '-' : '';
    const value = String(Number(sign + digits.replace(/,/g, '')));
    return {
      value,
      numberFormat: { type: 'currency', decimals: decimalsOf(m[2]) > 0 ? 2 : 0, currencySymbol: cur[2] },
    };
  }

  // Grouped number (a comma is required; plain numbers need no format)
  const grouped = /^([+-]?)(\d{1,3}(?:,\d{3})+)(\.\d+)?$/.exec(text);
  if (grouped) {
    const value = String(Number(grouped[1] + grouped[2].replace(/,/g, '') + (grouped[3] ?? '')));
    return { value, numberFormat: { type: 'number', decimals: decimalsOf(grouped[3]), thousandsSep: true } };
  }

  return yearFirstDateOrTime(text);
}

/** Typed input read in a locale: the canonical raw value, and the format it implies, if any. */
export interface LocalParsedInput {
  /** The raw value to store, canonical (`"1234.56"` for tr `1.234,56`, `'="1.5"'` for tr `1.5`) */
  value: string;
  numberFormat?: NumberFormatOptions;
}

function escapeRegExp(text: string): string {
  return text.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

/** The patterns typed numbers are read with in a locale. */
function localPatterns(locale: LocaleDefinition) {
  const d = escapeRegExp(locale.number.decimal);
  const g = escapeRegExp(locale.number.group);
  const number = `\\d[\\d${g}]*(?:${d}\\d+)?|${d}\\d+`;
  const symbols = [...locale.currency.symbols].sort((a, b) => b.length - a.length).map(escapeRegExp).join('|');
  return {
    grouped: new RegExp(`^(\\d{1,3}(?:${g}\\d{3})+|\\d+)(${d}\\d+)?$`),
    plain: new RegExp(`^(\\d+)?(${d}\\d+)?$`),
    percent: new RegExp(`^([+-]?)\\s*(${number})\\s*%$`),
    percentFirst: new RegExp(`^([+-]?)\\s*%\\s*(?:([+-])\\s*)?(${number})$`),
    currency: new RegExp(`^([+-]?)(${symbols})\\s?([+-]?)(${number})$`),
    currencyAfter: new RegExp(`^([+-]?)(${number})\\s?(${symbols})$`),
    groupedNumber: new RegExp(`^([+-]?)(\\d{1,3}(?:${g}\\d{3})+)(${d}\\d+)?$`),
    plainNumber: new RegExp(`^[+-]?(?:\\d+(?:${d}\\d*)?|${d}\\d+)(?:[eE][+-]?\\d+)?$`),
    dayFirst: new RegExp(
      `^(\\d{1,2})([${locale.date.separators.map(escapeRegExp).join('')}])(\\d{1,2})\\2(\\d{4}|\\d{2})(?: (\\d{1,2}):(\\d{2})(?::(\\d{2}))?)?$`
    ),
  };
}

const patternCache = new WeakMap<LocaleDefinition, ReturnType<typeof localPatterns>>();

function patternsFor(locale: LocaleDefinition): ReturnType<typeof localPatterns> {
  let patterns = patternCache.get(locale);
  if (!patterns) {
    patterns = localPatterns(locale);
    patternCache.set(locale, patterns);
  }
  return patterns;
}

/** Digits written in a locale (`1.234,5`) as canonical ones (`1234.5`). */
function canonicalDigits(text: string, locale: LocaleDefinition): string {
  return text.split(locale.number.group).join('').replace(locale.number.decimal, '.');
}

/** What canonical raw text reads as a number (`1.5`, `-.5`, `1e3`), which a locale may write differently. */
export const CANONICAL_NUMBER = /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?$/i;

/** A text formula that keeps `text` as text when stored (`="1.5"`). */
function textFormula(text: string): string {
  return `="${text.replace(/"/g, '""')}"`;
}

/**
 * The two-digit year window of the `DATE` function: 0-29 are 2000-2029,
 * 30-99 are 1930-1999.
 */
function windowYear(year: string): string {
  if (year.length !== 2) return year;
  const yy = Number(year);
  return String(yy <= 29 ? 2000 + yy : 1900 + yy);
}

/**
 * Typed input read the way a reader of `locale` writes it, as `parseInput`
 * reads en-US input (for en-US the result is exactly `parseInput`'s).
 *
 * - numbers with the locale's separators: tr `1.234,56` (grouped, so it gets
 *   a number format) and `1234,56` (stored as `1234.56`, no format)
 * - percentages with the sign after, or first where the locale puts it
 *   there: tr `%15`, `% 15`, `15%`
 * - currency with any of the locale's symbols, before the number, or after
 *   it where the locale places one there: tr `₺1.200`, `1.200 ₺`, `1.200 TL`
 * - dates in the locale's order with one of its separators, the year in four
 *   digits or two (the window of `DATE`), optionally with a time: tr
 *   `30.11.2026`, `30/11/26 14:30`; year-first dates and times as in en-US
 *
 * Text that the locale reads as text but that canonical raw text would read
 * as a number (tr `1.5`) is returned as the text formula `="1.5"`, so it
 * stays text. Returns null when the text can be stored as typed: text, plain
 * numbers already canonical, formulas (convert those with
 * `canonicalizeFormula`). Days that do not exist (`31.02.2026`) stay text.
 */
export function parseLocalInput(input: string, locale: LocaleDefinition): LocalParsedInput | null {
  const text = input.trim();
  if (text === '' || text.startsWith('=')) return null;
  const p = patternsFor(locale);
  const digitsFormat = (digits: string) => p.grouped.exec(digits) ?? p.plain.exec(digits);

  // Percent: sign after the number, or first where the locale writes it so
  const pct = p.percent.exec(text);
  const pctFirst = !pct && locale.percent === 'prefix' ? p.percentFirst.exec(text) : null;
  if (pct || (pctFirst && !(pctFirst[1] && pctFirst[2]))) {
    const sign = pct ? pct[1] : pctFirst![1] || (pctFirst![2] ?? '');
    const digits = pct ? pct[2] : pctFirst![3];
    const m = digitsFormat(digits);
    if (!m) return null;
    const value = shiftDecimal(sign + canonicalDigits(digits, locale), -2);
    return { value, numberFormat: { type: 'percent', decimals: decimalsOf(m[2]) } };
  }

  // Currency: symbol first (sign before or after it), or after the number
  const cur = p.currency.exec(text);
  const symbolAfter =
    locale.currency.sign.position === 'after' || locale.currency.alphabetic.position === 'after';
  const after = !cur && symbolAfter ? p.currencyAfter.exec(text) : null;
  if ((cur && !(cur[1] && cur[3])) || after) {
    const sign = cur ? (cur[1] || cur[3]) : after![1];
    const digits = cur ? cur[4] : after![2];
    const symbol = cur ? cur[2] : after![3];
    const m = digitsFormat(digits);
    if (!m) return null;
    const value = String(Number((sign === '-' ? '-' : '') + canonicalDigits(digits, locale)));
    return {
      value,
      numberFormat: { type: 'currency', decimals: decimalsOf(m[2]) > 0 ? 2 : 0, currencySymbol: symbol },
    };
  }

  // Grouped number (a group separator is required)
  const grouped = p.groupedNumber.exec(text);
  if (grouped) {
    const value = String(Number(grouped[1] + canonicalDigits(grouped[2] + (grouped[3] ?? ''), locale)));
    return { value, numberFormat: { type: 'number', decimals: decimalsOf(grouped[3]), thousandsSep: true } };
  }

  // Day-first or month-first date, optionally with a time
  const local = locale.date.order === 'YMD' ? null : p.dayFirst.exec(text);
  if (local) {
    const [day, month] = locale.date.order === 'DMY' ? [local[1], local[3]] : [local[3], local[1]];
    const serial = parseDate(windowYear(local[4]), month, day);
    if (serial === null) return null;
    if (local[5] === undefined) return { value: String(serial), numberFormat: { type: 'date', datePattern: locale.date.pattern } };
    const time = parseTime(local[5], local[6], local[7]);
    if (time === null) return null;
    const timePattern = local[7] === undefined ? ' HH:mm' : ' HH:mm:ss';
    return { value: String(serial + time), numberFormat: { type: 'date', datePattern: locale.date.pattern + timePattern } };
  }

  const dateOrTime = yearFirstDateOrTime(text);
  if (dateOrTime) return dateOrTime;

  // A plain number needs no format, only canonical separators
  if (p.plainNumber.test(text)) {
    const value = text.replace(locale.number.decimal, '.');
    return value === text ? null : { value };
  }
  return CANONICAL_NUMBER.test(text) ? { value: textFormula(input) } : null;
}

/**
 * What to store for a value pasted from outside, written in `locale`:
 * formulas and plain or grouped numbers are made canonical (tr `1.234,5` is
 * `1234.5`, `=SUM(A1;1,5)` is `=SUM(A1,1.5)`); percentages, currency and dates
 * stay text, as they do in en-US; text that would read back as a number
 * becomes a text formula (tr `1.5` is `="1.5"`). In en-US nothing changes.
 */
export function canonicalLiteral(text: string, locale: LocaleDefinition): string {
  if (text.startsWith('=')) return canonicalizeFormula(text, locale).text;
  const { decimal, group } = locale.number;
  if (decimal === '.' && group === ',') return text;
  const trimmed = text.trim();
  const p = patternsFor(locale);
  const grouped = p.groupedNumber.exec(trimmed);
  if (grouped) return String(Number(grouped[1] + canonicalDigits(grouped[2] + (grouped[3] ?? ''), locale)));
  if (p.plainNumber.test(trimmed)) return trimmed.replace(decimal, '.');
  return CANONICAL_NUMBER.test(trimmed) ? textFormula(text) : text;
}
