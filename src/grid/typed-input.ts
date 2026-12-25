/**
 * What the user types and what an editor starts from: the text of a cell in
 * the reader's own way of writing, and that text back as what is stored.
 * Everything stored stays canonical (en-US).
 */
import { type CellData, type CellFormat, formatNumber } from '../types.js';
import { editingFormat, numberFormatKind } from '../formats/options.js';
import type { LocaleDefinition } from '../locale/locale.js';
import { todaySerial } from '../utils/date-serial.js';
import { canonicalizeFormula, localizeFormula } from '../utils/formula-locale.js';
import { parseInput, parseLocalInput } from '../utils/input-parse.js';
import { lineBreaks, plainBreaks } from '../utils/line-breaks.js';
import { listItemsOf, listToFormula, listToText, looksLikeList, parseListText } from '../utils/list.js';
import { type InputRule, choiceInput } from './validation.js';

/** The cell that is typed into, or whose text is edited. */
export interface InputCell {
  /** What is in it now */
  cell: CellData | undefined;
  /** The validation rule on it */
  rule: InputRule | null;
  /** The reader's locale; null when none is set */
  locale: LocaleDefinition | null;
  /** `raw-input`: what is typed gets no format of its own */
  rawInput: boolean;
  /** What it shows the reader */
  shownText(): string;
}

/** Typed text as it is stored, with the number format it implies, or why it can't be stored as meant. */
export interface TypedInput {
  value: string;
  format?: CellFormat;
  problem?: 'strayDecimalSeparator';
}

/** What canonical raw text reads as a plain number (`1.5`, `-.5`, `1e3`). */
const CANONICAL_NUMBER_TEXT = /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?$/i;
const PLAIN_NUMBER = /^[+-]?(\d+(?:\.\d*)?|\.\d+)$/;

/**
 * How typed input is stored: `15%`, `$1,200`, `2026-01-05` and the like
 * become a number, and the cell gets the number format the input implies,
 * unless it already has a number format of that type (so a custom date pattern
 * survives typing a new date). A plain number typed into a percent cell is a
 * percentage, as with Excel's automatic percent entry: `13` and `0.13` both
 * store 0.13 (numbers of 1 or more are divided by 100). With `rawInput`, or
 * for anything else, the value is stored as typed and `format` is undefined.
 *
 * Text becomes a list (several values in the cell) when `asList` is set
 * (a list's items were edited, or Ctrl+J), and when comma-separated text is
 * typed right below a list (`above` gives what is stored there), as Excel
 * continues a column of lists.
 *
 * Text with more line breaks than the cell had gets wrapped, or they would
 * not show. Like Excel, such text is never read as a number or a date, which
 * would drop them. Formulas keep theirs as typed and are not wrapped.
 */
export function readTyped(value: string, into: Typing): TypedInput {
  const { cell } = into;
  const stored = cell?.rawValue ?? '';
  // Fields know no other line breaks than \n: text nobody changed stays as it was
  if (stored.includes('\r') && value === editText(into)) return { value: stored };
  const read = readText(value, into);
  if (read.value.startsWith('=') || cell?.format?.wrap || lineBreaks(read.value) <= lineBreaks(stored)) return read;
  return { ...read, format: { ...cell?.format, ...read.format, wrap: true } };
}

type Typing = InputCell & { asList: boolean; above(): string };

function readText(value: string, into: Typing): TypedInput {
  const { cell, rule, locale, rawInput } = into;
  // A listed label is text even when it resembles a date, number, formula or multi-item list.
  if (rule?.type === 'list') return { value: choiceInput(rule, value) };
  // Committing exactly the text the edit started from keeps the stored
  // value, so a no-op edit never rewrites an odd canonical formula
  if (locale && cell && cell.rawValue !== '' && value === editText(into)) return { value: cell.rawValue };

  const list = readList(value, into);
  if (list) return { value: list };
  if (locale && value.startsWith('=')) {
    const { text, problems } = canonicalizeFormula(value, locale);
    return problems.length > 0 ? { value: text, problem: 'strayDecimalSeparator' } : { value: text };
  }
  if (lineBreaks(value) > 0) return { value };
  if (rawInput) {
    // A locale still writes plain numbers canonically; only format inference is off
    const parsed = locale && parseLocalInput(value, locale);
    return { value: parsed && !parsed.numberFormat ? parsed.value : value };
  }
  const existing = cell?.format;
  const type = numberFormatKind(existing?.numberFormat);
  if (type === 'percent') {
    const text = value.trim();
    const plain = locale ? text.replace(locale.number.decimal, '.') : text;
    if (PLAIN_NUMBER.test(plain) && !(locale && text.includes(locale.number.group))) {
      return { value: Math.abs(Number(plain)) >= 1 ? String(parseFloat(`${plain}e-2`)) : String(Number(plain)) };
    }
  }
  const parsed = locale ? parseLocalInput(value, locale) : parseInput(value);
  if (!parsed) return { value };
  if (!parsed.numberFormat || type === parsed.numberFormat.type) return { value: parsed.value };
  return { value: parsed.value, format: { ...existing, numberFormat: parsed.numberFormat } };
}

/** Typed text as the formula that stores a list, or null when it is not one. */
function readList(value: string, { asList, above, locale, rawInput }: Typing): string | null {
  const text = value.trim();
  if (text === '' || text.startsWith('=')) return null;
  const separator = locale ? locale.listSeparator.trim() : ',';
  const decimal = locale ? locale.number.decimal : '.';
  if (!asList && (rawInput || lineBreaks(value) > 0 || !looksLikeList(text, separator, decimal) || listItemsOf(above()) === null)) return null;
  const items = parseListText(text, separator, decimal);
  return items.length > 0 ? listToFormula(items) : null;
}

/**
 * The text the inline editor starts with for a cell. Percent and date cells
 * holding a plain number are edited as displayed (`15%`, `2026-01-05`), as in
 * Excel, when that text reads back as the same number; everything else is
 * edited as its raw value. With a locale, the raw value is written as the
 * reader writes it: numbers with its decimal separator, formulas in its
 * syntax (`=SUM(A1;1,5)`), lists with its separator, and a text formula kept
 * only to stay text (`="1.5"`) as the text itself.
 */
export function editText(of: InputCell): string {
  return plainBreaks(textToEdit(of));
}

function textToEdit({ cell, rule, locale, rawInput, shownText }: InputCell): string {
  const raw = cell?.rawValue ?? '';
  // The literal that keeps one choice as text can itself name a different choice.
  const label = rule?.type === 'list' ? rule.labelsByLiteral.get(raw) : undefined;
  if (label !== undefined) return label;
  // A list is edited as its items: Ann, Bob
  const items = listItemsOf(raw);
  if (items) return locale ? listToText(items, locale.listSeparator.trim(), locale.number.decimal) : listToText(items);

  const asShown = (): string | null => (rawInput || cell?.type !== 'number' ? null : editedNumber(cell, shownText, locale));
  const reads = (value: string | undefined) => value !== undefined && Math.abs(Number(value) - Number(raw)) < 1e-9;
  if (locale) {
    if (raw.startsWith('=')) {
      // `="1.5"`: text that only a formula keeps from reading as a number
      const kept = /^="([^"]*)"$/.exec(raw);
      return kept && parseLocalInput(kept[1], locale)?.value === raw ? kept[1] : localizeFormula(raw, locale);
    }
    if (!CANONICAL_NUMBER_TEXT.test(raw)) return raw;
    const local = raw.replace('.', locale.number.decimal);
    const shown = asShown();
    if (shown === null) return local;
    const parsed = parseLocalInput(shown, locale);
    return parsed?.numberFormat && reads(parsed.value) ? shown : local;
  }
  const shown = raw.startsWith('=') ? null : asShown();
  return shown !== null && reads(parseInput(shown)?.value) ? shown : raw;
}

/** A percent or date literal as it is edited: as displayed, and with a custom code in full. Null for other numbers. */
function editedNumber(cell: CellData, shownText: () => string, locale: LocaleDefinition | null): string | null {
  const format = cell.format?.numberFormat;
  if (format?.type === 'percent' || format?.type === 'date') return shownText();
  if (format?.type !== 'custom') return null;
  const value = Number(cell.rawValue);
  const plain = editingFormat(format, value, locale ?? undefined);
  return plain ? formatNumber(value, plain, locale ?? undefined) : null;
}

/**
 * Today's date as `YYYY-MM-DD` (or a locale's typed pattern, tr
 * `DD.MM.YYYY`), which typed input reads back as a date (Ctrl+;).
 */
export function todayText(locale?: LocaleDefinition | null): string {
  const d = new Date();
  if (locale) return formatNumber(todaySerial(), { type: 'date', datePattern: locale.date.pattern });
  const pad = (n: number) => String(n).padStart(2, '0');
  return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
}

/** The current time as `HH:mm`, which typed input reads back as a time (Ctrl+Shift+;). */
export function currentTimeText(): string {
  const d = new Date();
  const pad = (n: number) => String(n).padStart(2, '0');
  return `${pad(d.getHours())}:${pad(d.getMinutes())}`;
}
