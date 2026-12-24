/**
 * A value shown with a parsed number format code. Pure, and the same on every
 * runtime: names and separators come from the locale definition, never from
 * the runtime's own locale data.
 */
import { numberToText } from '../engine/values.js';
import { EN_US, type LocaleDefinition, findLocale } from '../locale/locale.js';
import { DATE_SERIAL_EPOCH_MS, MS_PER_DAY } from '../utils/date-serial.js';
import type { ConditionOperator, FormatSection, FormatToken, ParsedFormat } from './code.js';
import { decimalOf, roundDecimal, shifted } from './decimal.js';

export interface RenderedFormat {
  /** What is shown, without the characters a `*x` fills the cell with */
  text: string;
  /** `[Red]`: the color to show it in, as the code has it (`#ff0000`); it may not be readable on the cell's background */
  color?: string;
  /** The color's name in codes (`Red`, `Color 10`), to say it in words */
  colorName?: string;
  /** `*x`: this character is repeated over the width that is left, at index `at` of `text` */
  fill?: { char: string; at: number };
  /** A negative number shown without a minus sign, by color or brackets only: say it another way too */
  negative?: true;
  /**
   * Excel shows no value here but `#` over the cell's width: a negative date
   * or time, one after 9999, or a number no section is for. `text` is `########`
   */
  unshowable?: true;
}

/** The first serial after 9999-12-31. */
const END_OF_DATES = 2_958_466;
const UNSHOWABLE: RenderedFormat = Object.freeze({ text: '########', unshowable: true });

const TESTS: Readonly<Record<ConditionOperator, (value: number, limit: number) => boolean>> = {
  '<': (a, b) => a < b,
  '<=': (a, b) => a <= b,
  '>': (a, b) => a > b,
  '>=': (a, b) => a >= b,
  '=': (a, b) => a === b,
  '<>': (a, b) => a !== b,
};

const PLAIN: FormatSection = { kind: 'general', tokens: [{ t: 'general', raw: 'General', at: 0 }], group: false, shift: 0 };

/** The section for a number, or null when none is for it. */
export function sectionFor(value: number, numbers: readonly FormatSection[]): FormatSection | null {
  const [first, second, third] = numbers;
  if (!first) return PLAIN;
  const meets = (section: FormatSection, otherwise: boolean) =>
    section.condition ? TESTS[section.condition.op](value, section.condition.value) : otherwise;
  if (!second) return meets(first, true) ? first : PLAIN;
  if (!third) return meets(first, value >= 0) ? first : meets(second, true) ? second : null;
  return meets(first, value > 0) ? first : meets(second, value < 0) ? second : third;
}

/**
 * Whether a section is for negative numbers: it then says itself how they
 * look, and gets no minus. With a condition only `[<0]` is; a section that
 * other numbers can reach too keeps the minus, so that -5 never reads as 5.
 */
function isForNegatives(section: FormatSection, numbers: readonly FormatSection[]): boolean {
  if (section.condition) {
    const { op, value } = section.condition;
    return (op === '<' || op === '<=') && value === 0;
  }
  if (section !== numbers[1]) return false;
  const first = numbers[0].condition;
  return numbers.length > 2 || !first || (first.value === 0 && (first.op === '>' || first.op === '>='));
}

/** Text built from left to right, remembering where its filling character is. */
class Builder {
  text = '';
  fill: { char: string; at: number } | undefined;

  /** The text in one piece: put together from many it takes 30 bytes for each of them until it is read. */
  whole(): string {
    if (this.text.length > 50) this.text.charCodeAt(0);
    return this.text;
  }

  /** Adds what a token shows whatever the value is; false for one that shows part of it. */
  literal(token: FormatToken): boolean {
    switch (token.t) {
      case 'text':
      case 'symbol':
        this.text += token.text;
        return true;
      case 'space':
        this.text += ' ';
        return true;
      case 'fill':
        this.fill ??= { char: token.char, at: this.text.length };
        return true;
      case 'percent':
        this.text += '%';
        return true;
      case 'color':
      case 'condition':
      case 'ignored':
      case 'scale':
      case 'group':
        return true;
      default:
        return false;
    }
  }
}

const BLANKS: Readonly<Record<'0' | '#' | '?', string>> = { '0': '0', '#': '', '?': ' ' };

type DigitToken = Extract<FormatToken, { t: 'digit' }>;

const digitsOf = (section: FormatSection, part: DigitToken['part']): DigitToken[] =>
  section.tokens.filter((t): t is DigitToken => t.t === 'digit' && t.part === part);

/** Whole-number digits over their placeholders, from the right; the first one takes all that are left. Gives what each shows. */
function placeWhole(digits: string, places: readonly DigitToken[], group = ''): string[] {
  return places.map((token, i) => {
    const place = places.length - 1 - i;
    if (i > 0 && place >= digits.length && !group) return BLANKS[token.char];
    let text = '';
    // The first placeholder also has the digits no placeholder is there for
    for (let p = i === 0 ? Math.max(place, digits.length - 1) : place; p >= place; p--) {
      const digit = digits[digits.length - 1 - p] ?? BLANKS[token.char];
      text += digit;
      if (group && p > 0 && p % 3 === 0 && digit !== '') text += digit === ' ' ? ' ' : group;
    }
    return text;
  });
}

/** Decimal digits over their placeholders; zeros at the end only where a `0` asks for them. */
function placeFraction(digits: string, places: readonly DigitToken[]): string[] {
  const out = new Array<string>(places.length).fill('');
  let trailing = true;
  for (let i = places.length - 1; i >= 0; i--) {
    if (digits[i] !== '0' || places[i].char === '0') trailing = false;
    out[i] = trailing ? BLANKS[places[i].char] : digits[i];
  }
  return out;
}

function renderNumberSection(value: number, section: FormatSection, locale: LocaleDefinition, out: Builder): void {
  const whole = digitsOf(section, 'int');
  const decimals = digitsOf(section, 'dec');
  let number = shifted(decimalOf(value), section.shift);
  let exponent = 0;
  if (section.kind === 'scientific') {
    // As many digits before the point as there are placeholders, the exponent a multiple of that (##0.0E+0)
    const step = Math.max(1, whole.length);
    const scale = (n: typeof number) => (n.digits === '' ? 0 : whole.length === 0 ? n.point : Math.floor((n.point - 1) / step) * step);
    exponent = scale(number);
    const mantissa = roundDecimal(shifted(number, -exponent), decimals.length);
    // 9.99 rounded to 10.0 is 1.00 of the next exponent
    if (mantissa.whole.length > whole.length) {
      number = { digits: '1', point: number.point + 1 };
      exponent = scale(number);
    }
    number = shifted(number, -exponent);
  }
  const rounded = roundDecimal(number, decimals.length);
  // In the order of their placeholders in the section
  const texts = [
    ...placeWhole(rounded.whole, whole, section.group ? locale.number.group : ''),
    ...placeFraction(rounded.fraction, decimals),
    ...(section.kind === 'scientific' ? placeWhole(exponent === 0 ? '' : String(Math.abs(exponent)), digitsOf(section, 'exp')) : []),
  ];
  const { tokens } = section;
  let next = 0;
  for (let i = 0; i < tokens.length; i++) {
    const token = tokens[i];
    if (token.t === 'digit') {
      // Those beside each other at once: a code can have hundreds
      const from = i;
      while (tokens[i + 1]?.t === 'digit') i++;
      out.text += texts.slice(next, (next += i + 1 - from)).join('');
    } else if (token.t === 'point') {
      // Without a placeholder before it (.00), the whole part still shows
      if (whole.length === 0) out.text += rounded.whole;
      out.text += locale.number.decimal;
    } else if (token.t === 'exp') out.text += `E${exponent < 0 ? '-' : token.plus ? '+' : ''}`;
    else out.literal(token);
  }
}

/** The last convergent of the number's continued fraction with a denominator up to `limit`, as Excel picks fractions. */
function toFraction(value: number, limit: number): [number, number] {
  let [p2, p1, q2, q1] = [0, 1, 1, 0];
  let rest = value;
  for (;;) {
    const a = Math.floor(rest);
    const [p, q] = [a * p1 + p2, a * q1 + q2];
    if (q > limit) return [p1, q1];
    [p2, p1, q2, q1] = [p1, p, q1, q];
    if (rest - a < 5e-8) return [p1, q1];
    rest = 1 / (rest - a);
  }
}

function renderFraction(value: number, section: FormatSection, locale: LocaleDefinition, out: Builder): void {
  const whole = digitsOf(section, 'int');
  const over = digitsOf(section, 'num');
  const under = digitsOf(section, 'den');
  const { digits, point } = shifted(decimalOf(value), section.shift);
  const amount = Number(`0.${digits || '0'}e${point}`);
  const fixed = section.tokens.find((t) => t.t === 'den')?.value;
  // Parts too large for a fraction to say anything have none
  let [numerator, denominator] = amount >= 1e15 ? [amount, 1] : fixed ? [Math.round(amount * fixed), fixed] : toFraction(amount, 10 ** Math.min(under.length, 5) - 1);
  let units = 0;
  if (whole.length > 0) {
    units = Math.floor(numerator / denominator);
    numerator -= units * denominator;
  }
  const wholeText = (n: number) => (n === 0 ? '' : roundDecimal(decimalOf(n), 0).whole);
  // 5 with "# ?/?" is "5" and blanks where the fraction would be
  const blank = whole.length > 0 && numerator === 0 && !over.some((t) => t.char === '0');
  const shown = placeWhole(wholeText(units), whole, section.group ? locale.number.group : '');
  if (blank && shown.every((text) => text.trim() === '')) shown[whole.length - 1] = '0';
  const texts = new Map<FormatToken, string>(whole.map((token, i) => [token, shown[i]]));
  placeWhole(numerator === 0 && !blank ? '0' : wholeText(numerator), over).forEach((text, i) => texts.set(over[i], text));
  // The denominator starts at the slash
  const bottom = String(denominator);
  const zeros = under.some((t) => t.char === '0') ? under.length : 0;
  const spaces = under.filter((t) => t.char === '?').length;
  if (under[0]) texts.set(under[0], bottom.padStart(zeros, '0').padEnd(spaces));
  for (const token of section.tokens) {
    let text: string;
    if (token.t === 'slash') text = '/';
    else if (token.t === 'den') text = bottom.padEnd(token.raw.length);
    else if (token.t === 'digit') text = texts.get(token) ?? '';
    else {
      out.literal(token);
      continue;
    }
    const part = token.t === 'digit' && token.part === 'int';
    out.text += blank && !part ? ' '.repeat(text.length) : text;
  }
}

function pad(n: number, length: number): string {
  return String(n).padStart(length, '0');
}

/** The names of months, days and the time of day: of the section's own language where it is a registered one. */
function namesFor(section: FormatSection, locale: LocaleDefinition): LocaleDefinition['date'] {
  return ((section.language !== undefined && findLocale(section.language)) || locale).date;
}

const TIME_UNITS: ReadonlySet<string> = new Set(['hour', 'minute', 'second']);

function renderDate(value: number, section: FormatSection, locale: LocaleDefinition, out: Builder): void {
  const names = namesFor(section, locale);
  const { tokens } = section;
  const digits = Math.max(0, ...tokens.map((t) => (t.t === 'subsecond' ? t.digits : 0)));
  // The millisecond absorbs float drift. A time is rounded to the second, as HOUR() and MINUTE() do, or to the
  // fraction of it that is shown; its minutes and hours are not rounded, and a date alone stays on its day
  let ms = Math.round(value * MS_PER_DAY);
  if (tokens.some((t) => t.t === 'dayPeriod' || (t.t === 'date' && TIME_UNITS.has(t.unit)))) {
    const step = 1000 / 10 ** digits;
    ms = Math.round(ms / step) * step;
  }
  const date = new Date(DATE_SERIAL_EPOCH_MS + ms);
  const hours = date.getUTCHours();
  const half = tokens.some((t) => t.t === 'dayPeriod');
  for (const token of tokens) {
    if (token.t === 'dayPeriod') {
      const [am, pm] = names.dayPeriods ?? ['AM', 'PM'];
      const letter = hours < 12 ? 'A' : 'P';
      out.text += token.short ? (token.upper ? letter : letter.toLowerCase()) : hours < 12 ? am : pm;
    } else if (token.t === 'subsecond') {
      out.text += locale.number.decimal + pad(date.getUTCMilliseconds(), 3).slice(0, token.digits);
    } else if (token.t === 'date') out.text += dateText(token, date, ms, names, half);
    else out.literal(token);
  }
}

function dateText(
  { unit, length, elapsed }: Extract<FormatToken, { t: 'date' }>,
  date: Date,
  ms: number,
  names: LocaleDefinition['date'],
  half: boolean
): string {
  if (elapsed) return pad(Math.floor(ms / (unit === 'hour' ? 3_600_000 : unit === 'minute' ? 60_000 : 1000)), length);
  const two = Math.min(length, 2);
  const month = date.getUTCMonth();
  const day = date.getUTCDay();
  const year = date.getUTCFullYear();
  switch (unit) {
    case 'year':
      return length <= 2 ? pad(year % 100, 2) : pad(year, 4);
    case 'buddhist':
      return length <= 2 ? pad((year + 543) % 100, 2) : pad(year + 543, 4);
    // Western codes have no name for it
    case 'era':
      return '';
    case 'month':
      if (length <= 2) return pad(month + 1, two);
      return length === 3 ? names.monthsShort[month] : length === 5 ? [...names.months[month]][0] : names.months[month];
    case 'day':
      if (length <= 2) return pad(date.getUTCDate(), two);
      return length === 3 ? names.daysShort[day] : names.days[day];
    case 'hour': {
      const hours = date.getUTCHours();
      return pad(half ? hours % 12 || 12 : hours, two);
    }
    case 'minute':
      return pad(date.getUTCMinutes(), two);
    case 'second':
      return pad(date.getUTCSeconds(), two);
  }
}

/** Whether a text for a negative number has a minus sign: at its start or end, or by its number. */
function showsMinus(text: string): boolean {
  return /^[^\p{L}\p{N}]*[-−]|[^\p{L}\p{N}][-−][^\p{L}\p{N}]*\p{N}|\p{N}[^\p{L}\p{N}]*[-−][^\p{N}]*$/u.test(text);
}

const withColor = (section: FormatSection, result: RenderedFormat): RenderedFormat => {
  if (section.color) {
    result.color = section.color.css;
    result.colorName = section.color.name;
  }
  return result;
};

/**
 * A number shown with a parsed code.
 *
 * @param locale - The reader's: separators and names. Without it the text is canonical (en-US)
 */
export function renderNumber(value: number, parsed: ParsedFormat, locale: LocaleDefinition = EN_US): RenderedFormat {
  if (!Number.isFinite(value)) return { text: String(value) };
  const section = sectionFor(value, parsed.numbers);
  if (!section) return { ...UNSHOWABLE };
  const minus = value < 0 && !isForNegatives(section, parsed.numbers);
  if (section.kind === 'date' && (minus || Math.abs(value) >= END_OF_DATES)) return withColor(section, { ...UNSHOWABLE });
  const out = new Builder();
  if (minus && section.tokens.length > 0) out.text = '-';
  const amount = Math.abs(value);
  if (section.kind === 'date') renderDate(amount, section, locale, out);
  else if (section.kind === 'fraction') renderFraction(amount, section, locale, out);
  else if (section.kind === 'number' || section.kind === 'scientific') renderNumberSection(amount, section, locale, out);
  else {
    for (const token of section.tokens) {
      if (token.t === 'general') out.text += generalText(amount, section.shift, locale);
      else out.literal(token);
    }
  }
  const result: RenderedFormat = { text: out.whole() };
  if (out.fill) result.fill = out.fill;
  if (value < 0 && out.text !== '' && !showsMinus(out.text)) result.negative = true;
  return withColor(section, result);
}

/** `General` as Excel writes it: 15 digits, exponents as `1.5E-07`. */
export function generalText(value: number, shift = 0, locale: LocaleDefinition = EN_US): string {
  const { digits, point } = shifted(decimalOf(value), shift);
  const text = numberToText(shift === 0 ? value : Number(`0.${digits || '0'}e${point}`));
  return text
    .replace(/e([+-])(\d+)$/, (_, sign: string, exponent: string) => `E${sign}${exponent.padStart(2, '0')}`)
    .replace('.', locale.number.decimal);
}

/** Text shown with a parsed code: through its text section, else as it is. */
export function renderText(text: string, parsed: ParsedFormat): RenderedFormat {
  const section = parsed.text;
  if (!section) return { text };
  if (section.kind !== 'text' && section.kind !== 'literal') return withColor(section, { text });
  const out = new Builder();
  for (const token of section.tokens) {
    if (token.t === 'at') out.text += text;
    else out.literal(token);
  }
  return withColor(section, { text: out.whole(), ...(out.fill ? { fill: out.fill } : {}) });
}
