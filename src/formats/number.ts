/** Numbers in a `NumberFormatOptions`, and without one: what cells, chart axes and pivot tables show. */
import { numberToText } from '../engine/values.js';
import type { LocaleDefinition } from '../locale/locale.js';
import type { NumberFormatOptions } from '../types.js';
import { dateSerialToDate } from '../utils/date-serial.js';
import { parseFormatCode } from './code.js';
import { decimalOf, exponentialText, fixedText, shifted } from './decimal.js';
import { renderNumber } from './render.js';

/**
 * Format a numeric value according to the given number format options.
 * Rounded as Excel and custom codes do: on 15 digits, half away from zero.
 *
 * @param value - The numeric value to format
 * @param opts - Formatting options (type, decimals, currency symbol, thousands separator)
 * @param locale - How the reader writes numbers (separators, percent and currency
 *   placement; month and day names of a custom code); without it, the canonical
 *   en-US text. The patterns of the 'date' type are not localised.
 * @returns The formatted string representation
 */
export function formatNumber(value: number, opts: NumberFormatOptions, locale?: LocaleDefinition): string {
  if (opts.type !== 'date' && !Number.isFinite(value)) return String(value);
  const decimals = clampDecimals(opts.decimals);
  const number = decimalOf(value);
  const sign = value < 0 ? '-' : '';
  const fixed = (n: typeof number) => fixedText(n, decimals);
  const grouped = (text: string) => (opts.thousandsSep === false ? text : addThousandsSep(text));
  const local = (text: string) => (locale ? localizeDigits(text, locale) : text);
  switch (opts.type) {
    case 'percent': {
      const text = local(fixed(shifted(number, 2)));
      return `${isZero(text) ? '' : sign}${locale?.percent === 'prefix' ? `%${text}` : `${text}%`}`;
    }
    case 'scientific': {
      const text = exponentialText(number, decimals);
      return sign + (locale ? text.replace('.', locale.number.decimal) : text);
    }
    case 'currency': {
      const symbol = opts.currencySymbol ?? '$';
      const text = local(grouped(fixed(number)));
      const minus = isZero(text) ? '' : sign;
      if (!locale) return `${minus}${symbol}${text}`;
      const placement = /\p{L}/u.test(symbol) ? locale.currency.alphabetic : locale.currency.sign;
      const space = placement.space ? '\u00a0' : '';
      return placement.position === 'before' ? `${minus}${symbol}${space}${text}` : `${minus}${text}${space}${symbol}`;
    }
    case 'number': {
      const text = local(grouped(fixed(number)));
      return (isZero(text) ? '' : sign) + text;
    }
    case 'date':
      return formatDateSerial(value, opts.datePattern ?? 'YYYY-MM-DD');
    case 'custom': {
      const parsed = parseFormatCode(opts.code ?? 'General');
      if (parsed) return renderNumber(value, parsed, locale).text;
      return locale ? formatGeneral(value, locale) : numberToText(value);
    }
  }
}

/**
 * Decimal places as formats can have them: a whole number from
 * 0 to 20 (2 when missing or not a number), so a format from saved data can
 * never make a text of any length.
 */
function clampDecimals(decimals: number | undefined): number {
  if (typeof decimals !== 'number' || Number.isNaN(decimals)) return 2;
  return Math.min(20, Math.max(0, Math.trunc(decimals)));
}

/** Render a date serial number with a `YYYY-MM-DD`-style pattern. */
function formatDateSerial(serial: number, pattern: string): string {
  if (!Number.isFinite(serial)) return String(serial);
  // With a time, rounded to the second as HOUR() and MINUTE() do
  const d = dateSerialToDate(/H|mm|ss/.test(pattern) ? Math.round(serial * 86_400) / 86_400 : serial);
  const pad = (n: number, len = 2) => String(n).padStart(len, '0');
  const tokens: Record<string, string> = {
    YYYY: pad(d.getUTCFullYear(), 4),
    YY: pad(d.getUTCFullYear() % 100),
    MM: pad(d.getUTCMonth() + 1),
    M: String(d.getUTCMonth() + 1),
    DD: pad(d.getUTCDate()),
    D: String(d.getUTCDate()),
    HH: pad(d.getUTCHours()),
    H: String(d.getUTCHours()),
    mm: pad(d.getUTCMinutes()),
    ss: pad(d.getUTCSeconds()),
  };
  return pattern.replace(/YYYY|YY|MM|M|DD|D|HH|H|mm|ss/g, (t) => tokens[t]);
}

/**
 * A number without a format as the reader writes it: the engine's canonical
 * text (`1234.5`, `1.5e-7`) with the locale's decimal separator, ungrouped.
 */
export function formatGeneral(value: number, locale: LocaleDefinition): string {
  return numberToText(value).replace('.', locale.number.decimal);
}

/** Canonical number text (`1,234.5`) with the locale's separators (`1.234,5`). */
function localizeDigits(text: string, locale: LocaleDefinition): string {
  return text.replace(/[.,]/g, (c) => (c === '.' ? locale.number.decimal : locale.number.group));
}

/** Whether a number was rounded to zero, which gets no minus sign. */
const isZero = (text: string): boolean => !/[1-9]/.test(text);

function addThousandsSep(numStr: string): string {
  const [intPart, decPart] = numStr.split('.');
  const withCommas = intPart.replace(/\B(?=(\d{3})+(?!\d))/g, ',');
  return decPart !== undefined ? `${withCommas}.${decPart}` : withCommas;
}
