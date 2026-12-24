/** Number formats as the format dialog offers them: a category with a few choices, and the code those make. */
import type { NumberFormatOptions } from '../types.js';
import { parseFormatCode } from './code.js';
import { formatCodeOf, numberFormatKind, optionsForCode } from './options.js';

export const FORMAT_CATEGORIES = [
  'general', 'number', 'currency', 'accounting', 'date', 'time', 'percent', 'fraction', 'scientific', 'text', 'custom',
] as const;
export type FormatCategory = (typeof FORMAT_CATEGORIES)[number];

/** How negative numbers look. All but `minus` leave the sign out, so the grid says "minus" to screen readers. */
export const NEGATIVE_STYLES = ['minus', 'red', 'brackets', 'red-brackets'] as const;
export type NegativeStyle = (typeof NEGATIVE_STYLES)[number];

export interface FormatChoice {
  category: FormatCategory;
  decimals: number;
  thousands: boolean;
  /** For currency and accounting; may be empty */
  symbol: string;
  negatives: NegativeStyle;
  /** For dates, times, fractions and custom formats, in the stored en-US form */
  code: string;
}

export const DATE_CODES: readonly string[] = [
  'yyyy-mm-dd', 'm/d/yyyy', 'dd/mm/yyyy', 'dd.mm.yyyy', 'd-mmm-yy', 'd mmmm yyyy', 'mmmm d, yyyy', 'dddd, d mmmm yyyy', 'mmm yyyy', 'yyyy-mm-dd hh:mm',
];
export const TIME_CODES: readonly string[] = ['hh:mm', 'hh:mm:ss', 'h:mm AM/PM', 'h:mm:ss AM/PM', '[h]:mm:ss', 'mm:ss.0'];
export const FRACTION_CODES: readonly string[] = ['# ?/?', '# ??/??', '# ???/???', '# ?/2', '# ?/4', '# ?/8', '# ??/16', '# ?/10', '# ??/100'];
/** What the symbol list always has */
export const CURRENCY_SYMBOLS: readonly string[] = ['$', '€', '£', '¥', '₺', '₹', 'CHF'];

export const DEFAULT_CHOICE: FormatChoice = { category: 'general', decimals: 2, thousands: true, symbol: '$', negatives: 'minus', code: 'General' };

const places = (decimals: number, char = '0') => char.repeat(Math.max(0, Math.min(20, Math.trunc(decimals) || 0)));
const point = (decimals: number) => (places(decimals) ? `.${places(decimals)}` : '');

function withNegatives(base: string, negatives: NegativeStyle): string {
  switch (negatives) {
    case 'minus':
      return base;
    case 'red':
      return `${base};[Red]${base}`;
    case 'brackets':
      return `${base}_);(${base})`;
    case 'red-brackets':
      return `${base}_);[Red](${base})`;
  }
}

/** A currency symbol as codes write it: `$`, `[$€]`. */
const symbolCode = (symbol: string) => (symbol === '' ? '' : formatCodeOf({ type: 'currency', currencySymbol: symbol, decimals: 0, thousandsSep: false }).slice(0, -1));

/** The code (en-US) of a choice. */
export function codeOfChoice({ category, decimals, thousands, symbol, negatives, code }: FormatChoice): string {
  const amount = (thousands ? '#,##0' : '0') + point(decimals);
  switch (category) {
    case 'general':
      return 'General';
    case 'number':
      return withNegatives(amount, negatives);
    case 'currency':
      return withNegatives(symbolCode(symbol) + amount, negatives);
    case 'accounting': {
      // The symbol at the left edge, the number at the right one, zero as a dash
      const s = symbolCode(symbol);
      const number = `#,##0${point(decimals)}`;
      return `_(${s}* ${number}_);_(${s}* (${number});_(${s}* "-"${places(decimals, '?')}_);_(@_)`;
    }
    case 'percent':
      return `0${point(decimals)}%`;
    case 'scientific':
      return `0${point(decimals)}E+00`;
    case 'text':
      return '@';
    default:
      return code;
  }
}

/** The number format of a choice; undefined for General, null when its code can't be read. */
export function formatOfChoice(choice: FormatChoice): NumberFormatOptions | undefined | null {
  return optionsForCode(codeOfChoice(choice));
}

/** The choice that makes a number format, `custom` when no other category has it. */
export function choiceOfFormat(options: NumberFormatOptions | undefined, defaults: FormatChoice = DEFAULT_CHOICE): FormatChoice {
  const code = formatCodeOf(options);
  const kind = numberFormatKind(options);
  if (kind === 'general' && (!options || code.toLowerCase() === 'general')) return { ...defaults, category: 'general', code };
  // The older type writes `1.23e+3`, which no code does: it is offered as what comes nearest
  const found: FormatChoice = { ...defaults, category: 'custom', code, decimals: /\.([0?]+)/.exec(code)?.[1].length ?? 0, thousands: code.includes('#,##0') };
  const tokens = parseFormatCode(code)?.numbers[0]?.tokens ?? [];
  const symbol = tokens.find((t) => (t.t === 'symbol' && t.text !== '') || (t.t === 'text' && /^\p{Sc}$/u.test(t.text)));
  found.symbol = symbol && 'text' in symbol ? symbol.text : '';
  if (kind === 'date') {
    const units = tokens.flatMap((t) => (t.t === 'date' && !t.elapsed ? t.unit : []));
    return { ...found, category: units.some((u) => u === 'year' || u === 'month' || u === 'day') ? 'date' : 'time' };
  }
  if (kind === 'fraction' && FRACTION_CODES.includes(code)) return { ...found, category: 'fraction' };
  // Whichever category writes exactly this code
  for (const category of ['number', 'currency', 'accounting', 'percent', 'scientific', 'text'] as const) {
    if (category === 'currency' && found.symbol === '') continue;
    for (const negatives of category === 'number' || category === 'currency' ? NEGATIVE_STYLES : (['minus'] as const)) {
      const choice: FormatChoice = { ...found, category, negatives };
      if (codeOfChoice(choice) === code) return choice;
    }
  }
  return found;
}
