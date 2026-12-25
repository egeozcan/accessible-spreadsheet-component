/**
 * A number in a column too narrow for it, as Excel shows it: rounded or in
 * scientific form without a number format, `####` with one. Never cut off,
 * since a part of a number reads as another number.
 */
import type { LocaleDefinition } from '../locale/locale.js';
import type { NumberFormatOptions } from '../types.js';
import { numberToText } from '../engine/values.js';
import { decimalOf } from './decimal.js';
import { formatGeneral, formatNumber } from './number.js';

/**
 * The text to show for a number in `width` px: the whole text where it fits.
 * What screen readers, copying and the formula bar get stays the whole value.
 *
 * @param format - The cell's number format; undefined for General
 * @param measure - The width of a text in the cell's font, in px
 * @param locale - The reader's; without it the text is canonical
 */
export function fitNumber(
  value: number,
  format: NumberFormatOptions | undefined,
  width: number,
  measure: (text: string) => number,
  locale?: LocaleDefinition
): string {
  const fits = (text: string) => measure(text) <= width;
  const general = !format || (format.type === 'custom' && (format.code ?? 'General').toLowerCase() === 'general');
  const full = general ? (locale ? formatGeneral(value, locale) : numberToText(value)) : formatNumber(value, format, locale);
  if (fits(full)) return full;
  if (general && Number.isFinite(value)) {
    const shorter = roundedToFit(value, fits, locale);
    if (shorter !== null) return shorter;
  }
  const mark = measure('#');
  return '#'.repeat(mark > 0 ? Math.max(1, Math.floor(width / mark)) : 1);
}

/** The longest of `texts(n)`, for n from `most` down to 0, that fits; null when not even the last does. Wider with every n. */
function longest(most: number, text: (n: number) => string, fits: (text: string) => boolean): string | null {
  if (!fits(text(0))) return null;
  let [low, high] = [0, most + 1];
  while (high - low > 1) {
    const middle = (low + high) >> 1;
    if (fits(text(middle))) low = middle;
    else high = middle;
  }
  return text(low);
}

function roundedToFit(value: number, fits: (text: string) => boolean, locale: LocaleDefinition | undefined): string | null {
  const { digits, point } = decimalOf(value);
  const shown = (code: string) => formatNumber(value, { type: 'custom', code }, locale);
  // `0.###` leaves no zeros at the end, but the point
  const separator = locale?.number.decimal ?? '.';
  const tidy = (text: string) => {
    const short = text.endsWith(separator) ? text.slice(0, -separator.length) : text;
    return short === '-0' ? '0' : short;
  };
  const decimals = Math.min(20, Math.max(0, digits.length - point));
  const rounded = () => (Math.abs(value) < 1e15 ? longest(decimals, (n) => tidy(shown(n === 0 ? '0' : `0.${'#'.repeat(n)}`)), fits) : null);
  const scientific = () => longest(Math.max(0, digits.length - 1), (n) => shown(n === 0 ? '0E+00' : `0.${'0'.repeat(n)}E+00`), fits);
  // 0.00001234 keeps more of its digits in scientific form, and is not 0 while there is room to say so
  if (Math.abs(value) < 1e-4) return scientific() ?? rounded();
  const text = rounded();
  return text === null || text === '0' ? (scientific() ?? text) : text;
}
