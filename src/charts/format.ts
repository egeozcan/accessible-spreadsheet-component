/** Numbers of a chart as text: like the cells they come from, and shorter along an axis. */
import { type NumberFormatOptions, formatNumber } from '../types.js';
import { localNumberText, numberToText } from '../engine/values.js';
import { numberFormatKind } from '../formats/options.js';
import type { LocaleDefinition } from '../locale/locale.js';
import type { Scale } from './scale.js';

/** A value in its number format and the reader's locale; null for canonical text. */
export function valueText(value: number, format: NumberFormatOptions | null | undefined, locale: LocaleDefinition | null): string {
  if (format) return formatNumber(value, format, locale ?? undefined);
  const text = numberToText(value);
  return locale ? localNumberText(text, locale) : text;
}

const COMPACT = [
  [1e12, 'T'],
  [1e9, 'B'],
  [1e6, 'M'],
  [1e3, 'K'],
] as const;

/** The texts of a scale's ticks: no more decimals than the steps need, `1.5M` for large numbers. */
export function tickTexts(scale: Scale, format: NumberFormatOptions | null | undefined, locale: LocaleDefinition | null): string[] {
  const { ticks, decimals } = scale;
  const kind = numberFormatKind(format);
  if (format?.type === 'custom') {
    // In the source's own code, unless it rounds ticks to the same text
    const texts = ticks.map((t) => formatNumber(t, format, locale ?? undefined));
    if (kind === 'date' || new Set(texts).size === texts.length) return texts;
  }
  if (format && kind === 'date') return ticks.map((t) => formatNumber(t, format, locale ?? undefined));
  if (kind === 'percent') return ticks.map((t) => valueText(t, { type: 'percent', decimals: Math.max(0, decimals - 2) }, locale));
  const largest = Math.max(...ticks.map(Math.abs), 0);
  const smallest = Math.min(...ticks.filter((t) => t !== 0).map(Math.abs));
  if (kind === 'scientific' || largest >= 1e15 || (largest > 0 && largest < 1e-4)) {
    return ticks.map((t) => (t === 0 ? '0' : valueText(t, { type: 'scientific', decimals: 1 }, locale)));
  }
  // Without a format the cells show no separators either: years stay 2021
  const like: NumberFormatOptions = format?.type === 'currency' ? format : { type: 'number', ...(format ? {} : { thousandsSep: false }) };
  const unit = largest >= 100_000 ? COMPACT.find(([size]) => largest >= size && smallest >= size / 10) : undefined;
  if (!unit || !locale || locale.tag.startsWith('en')) {
    const [size, suffix] = unit ?? [1, ''];
    const places = unit ? (ticks.every((t) => Number.isInteger(t / size)) ? 0 : 1) : decimals;
    // Rounding must not make two ticks read the same
    if (!unit || ticks.every((t) => Math.abs((t / size) * 10 - Math.round((t / size) * 10)) < 1e-6)) {
      return ticks.map((t) => {
        const text = formatNumber(t / size, { ...like, decimals: places }, locale ?? undefined);
        return t === 0 || !suffix ? text : text.replace(/\d(?!.*\d)/, (d) => d + suffix);
      });
    }
  }
  return ticks.map((t) => formatNumber(t, { ...like, decimals }, locale ?? undefined));
}

/** Width of a text in px, near enough to lay out labels without measuring (sans-serif, `size` px). */
export function textWidth(text: string, size = 12): number {
  let units = 0;
  for (const c of text) units += /[ilI.,:;'|!]/.test(c) ? 0.3 : /[A-ZMWmw%@]/.test(c) ? 0.72 : c.codePointAt(0)! > 0x2e80 ? 1 : 0.56;
  return Math.ceil(units * size);
}

/** A text cut to a width, with an ellipsis. */
export function fitText(text: string, width: number, size = 12): string {
  if (textWidth(text, size) <= width) return text;
  const chars = [...text];
  while (chars.length > 1 && textWidth(`${chars.join('')}…`, size) > width) chars.pop();
  return `${chars.join('').trimEnd()}…`;
}
