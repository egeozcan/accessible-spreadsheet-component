/** Between number format codes and the simple `NumberFormatOptions` types that say the same. */
import { numberToText } from '../engine/values.js';
import type { LocaleDefinition } from '../locale/locale.js';
import type { NumberFormatOptions } from '../types.js';
import { type FormatSection, type FormatToken, MAX_FORMAT_CODE_LENGTH, parseFormatCode } from './code.js';

const decimalsCode = (decimals: number | undefined): string => {
  const places = typeof decimals !== 'number' || Number.isNaN(decimals) ? 2 : Math.min(20, Math.max(0, Math.trunc(decimals)));
  return places === 0 ? '' : `.${'0'.repeat(places)}`;
};

/** Text for a code: quoted, but for the characters codes show as they are. */
function literalCode(text: string): string {
  return text.replace(/[^ \-/:,.]+/g, (run) =>
    run.split('"').map((part) => (part === '' ? '' : `"${part}"`)).join('\\"')
  );
}

const DATE_TOKENS: Readonly<Record<string, string>> = {
  YYYY: 'yyyy', YY: 'yy', MM: 'mm', M: 'm', DD: 'dd', D: 'd', HH: 'hh', H: 'h', mm: 'mm', ss: 'ss',
};

function datePatternCode(pattern: string): string {
  return pattern
    .split(/(YYYY|YY|MM|M|DD|D|HH|H|mm|ss)/)
    .map((part, i) => (i % 2 === 1 ? DATE_TOKENS[part] : literalCode(part)))
    .join('');
}

function symbolCode(symbol: string): string {
  if (symbol === '$') return '$';
  // `[$€]` says that it is a currency; a `-` or `]` would end the symbol there
  return symbol === '' || /[-[\]]/.test(symbol) ? literalCode(symbol) : `[$${symbol}]`;
}

/** The code (en-US) of a number format; `General` for none. */
export function formatCodeOf(options: NumberFormatOptions | null | undefined): string {
  if (!options) return 'General';
  const decimals = decimalsCode(options.decimals);
  const whole = options.thousandsSep === false ? '0' : '#,##0';
  switch (options.type) {
    case 'number':
      return whole + decimals;
    case 'percent':
      return `0${decimals}%`;
    case 'scientific':
      return `0${decimals}E+00`;
    case 'currency':
      return symbolCode(options.currencySymbol ?? '$') + whole + decimals;
    case 'date':
      return datePatternCode(options.datePattern ?? 'YYYY-MM-DD');
    case 'custom':
      return options.code ?? 'General';
  }
}

/** The characters a pattern of the `date` type would take for a part of the date. */
const PATTERN_LETTER = /[YMDHms]/;

function datePatternOf(tokens: readonly FormatToken[]): string | null {
  let pattern = '';
  for (const token of tokens) {
    if (token.t === 'text' && !PATTERN_LETTER.test(token.text)) pattern += token.text;
    else if (token.t === 'date' && !token.elapsed && token.raw === token.raw[0].repeat(token.length)) {
      const { unit, length } = token;
      if (unit === 'year' && length <= 2) pattern += 'YY';
      else if (unit === 'year') pattern += 'YYYY';
      else if (length > 2) return null;
      else if (unit === 'month') pattern += 'M'.repeat(length);
      else if (unit === 'day') pattern += 'D'.repeat(length);
      else if (unit === 'hour') pattern += 'H'.repeat(length);
      else if (length === 2 && (unit === 'minute' || unit === 'second')) pattern += unit === 'minute' ? 'mm' : 'ss';
      else return null;
    }
    // A language says nothing where there are no names
    else if (token.t !== 'symbol' || token.text !== '') return null;
  }
  return pattern.length <= 64 ? pattern : null;
}

const isCurrencySymbol = (token: FormatToken | undefined): token is FormatToken & { text: string } =>
  (token?.t === 'symbol' && token.text !== '' && token.text.length <= 8) || (token?.t === 'text' && /^\p{Sc}$/u.test(token.text));

function simpleNumber(section: FormatSection): NumberFormatOptions | null {
  const [first] = section.tokens;
  const symbol = isCurrencySymbol(first) ? first.text : null;
  const shape = (symbol === null ? section.tokens : section.tokens.slice(1)).map((t) => (t.t === 'text' || t.t === 'symbol' ? 'x' : t.raw)).join('');
  const m = /^(#,##)?0(?:\.(0{1,20}))?(%)?$/.exec(shape);
  if (!m) return null;
  const [, group, fraction = '', percent] = m;
  const decimals = fraction.length;
  if (percent) return group || symbol !== null ? null : { type: 'percent', decimals };
  if (symbol !== null) return { type: 'currency', decimals, currencySymbol: symbol, ...(group ? {} : { thousandsSep: false }) };
  return { type: 'number', decimals, thousandsSep: Boolean(group) };
}

/** `0.00;-0.00` says what `0.00` does. */
function sameWithMinus(first: FormatSection, second: FormatSection): boolean {
  const text = ({ tokens }: FormatSection) => tokens.map((t) => t.raw).join('');
  return new Set([`-${text(first)}`, `\\-${text(first)}`]).has(text(second));
}

/**
 * The number format for a code: a simple type where one says the same
 * (`0.00%` is `percent`), else `custom` with the code. `0.00E+00` stays a
 * code: the `scientific` type writes `1.23e+3`, not `1.23E+03`. The simple
 * types keep their own rounding of an exact half and of parts of a second.
 * Undefined for `General`, which is no number format; null for a code that can't be read.
 */
export function optionsForCode(code: string): NumberFormatOptions | undefined | null {
  const parsed = parseFormatCode(code);
  if (!parsed) return null;
  const custom: NumberFormatOptions = { type: 'custom', code };
  const [section, second, third] = parsed.numbers;
  const plainText = !parsed.text || (parsed.text.tokens.length === 1 && parsed.text.kind === 'text');
  if (!section || third || !plainText || section.color || section.condition || (second && !sameWithMinus(section, second))) return custom;
  if (section.kind === 'general' && section.tokens.length === 1) return undefined;
  if (section.kind === 'date' && !second) {
    const datePattern = datePatternOf(section.tokens);
    return datePattern === null ? custom : { type: 'date', datePattern };
  }
  return simpleNumber(section) ?? custom;
}

/** What kind of value a number format is for. */
export type NumberFormatKind = 'general' | 'number' | 'currency' | 'percent' | 'scientific' | 'fraction' | 'date' | 'text';

/** The kind of a number format, a custom code's read from the code: `0.0%` is `percent`, `d mmm` is `date`. */
export function numberFormatKind(options: NumberFormatOptions | null | undefined): NumberFormatKind {
  if (!options) return 'general';
  if (options.type !== 'custom') return options.type;
  const parsed = parseFormatCode(options.code ?? 'General');
  if (!parsed) return 'general';
  const section = parsed.numbers.find((s) => s.kind !== 'literal');
  if (!section) return parsed.numbers.length === 0 ? 'text' : 'general';
  if (section.kind !== 'number') return section.kind as NumberFormatKind;
  if (section.shift > 0) return 'percent';
  const currency = section.tokens.some((t) => (t.t === 'symbol' && t.text !== '') || (t.t === 'text' && /\p{Sc}/u.test(t.text)));
  return currency ? 'currency' : 'number';
}

/**
 * The simple format a number with a custom percent or date code is edited
 * in, as Excel does: `12.5%`, `2026-01-05 14:30:00`, in full whatever the
 * code shows of it. Undefined for one that is edited as a plain number.
 */
export function editingFormat(options: NumberFormatOptions | null | undefined, value: number, locale?: LocaleDefinition): NumberFormatOptions | undefined {
  const kind = numberFormatKind(options);
  if (kind === 'percent') {
    const decimals = /\.(\d+)$/.exec(numberToText(value * 100))?.[1].length ?? 0;
    return { type: 'percent', decimals };
  }
  if (kind !== 'date' || value < 0) return undefined;
  const date = locale ? locale.date.pattern : 'YYYY-MM-DD';
  const time = Number.isInteger(value) ? '' : 'HH:mm:ss';
  return { type: 'date', datePattern: value < 1 && time ? time : `${date} ${time}`.trim() };
}

/** Whether a `custom` format's code can be stored: read, not empty and not too long. */
export function isStorableCode(code: unknown): code is string {
  return typeof code === 'string' && code !== '' && code.length <= MAX_FORMAT_CODE_LENGTH && parseFormatCode(code) !== null;
}
