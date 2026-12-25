/**
 * What a validation rule asks for in words, and its limits and choices as a
 * reader writes them. Rules are stored in canonical text: `=46356` for a
 * date, `10%` and `2026-11-30` for choices.
 */
import type { CellCoord, NumberFormatOptions, SheetValidation, SheetValidationType } from '../types.js';
import { formatNumber } from '../types.js';
import { isErrorCode } from '../engine/values.js';
import type { Localization } from '../i18n/messages.js';
import type { LocaleDefinition } from '../locale/locale.js';
import { parseInput, parseLocalInput } from '../utils/input-parse.js';
import { literalFor } from '../utils/literal.js';
import { localizeFormula } from '../utils/formula-locale.js';
import type { ValidationFormulas } from './check.js';
import { formulaAt, takesTwo } from './rule.js';

/** The locale a reader asked for; null for canonical text. */
export function readerLocale(l10n: Localization): LocaleDefinition | null {
  return l10n.explicit ? l10n.locale : null;
}

/** Longer lists are not read out in a message */
const LISTED = 8;

function read(text: string, locale: LocaleDefinition | null): { value: string; numberFormat?: NumberFormatOptions } | null {
  const parsed = locale ? parseLocalInput(text, locale) : parseInput(text);
  // Text that only canonically reads as a number comes back as a formula
  return parsed && !parsed.value.startsWith('=') ? parsed : null;
}

function asNumber(text: string, locale: LocaleDefinition | null): number | null {
  const plain = text.trim();
  if (plain === '') return null;
  const parsed = locale ? parseLocalInput(plain, locale) : parseInput(plain);
  const n = Number(parsed?.value ?? plain);
  return Number.isFinite(n) ? n : null;
}

const plainText = (n: number, locale: LocaleDefinition | null): string => (locale ? String(n).replace('.', locale.number.decimal) : String(n));

/** A number of a rule as its reader writes it: a date or time for a rule about those. */
export function limitText(type: SheetValidationType, n: number, locale: LocaleDefinition | null): string {
  if (type !== 'date' && type !== 'time') return plainText(n, locale);
  const seconds = Math.round((n % 1) * 86400);
  const clock = seconds === 0 && type === 'date' ? '' : seconds % 60 === 0 ? 'HH:mm' : 'HH:mm:ss';
  const day = type === 'time' && n >= 0 && n < 1 ? '' : (locale?.date.pattern ?? 'YYYY-MM-DD');
  const text = formatNumber(n, { type: 'date', datePattern: [day, clock].filter(Boolean).join(' ') }, locale ?? undefined);
  const back = asNumber(text, locale);
  return back !== null && Math.abs(back - n) < 1e-6 ? text : plainText(n, locale);
}

/** A limit someone typed as a number, or null when it isn't one. */
export function readLimit(text: string, locale: LocaleDefinition | null): number | null {
  return asNumber(text, locale);
}

/** A choice written in a rule, as its reader sees it. */
export function choiceText(choice: string, locale: LocaleDefinition | null): string {
  if (!locale) return choice;
  const parsed = parseInput(choice);
  if (parsed) {
    const text = formatNumber(Number(parsed.value), choiceFormat(parsed.numberFormat, locale), locale);
    return read(text, locale)?.value === parsed.value ? text : choice;
  }
  return choice.trim() !== '' && Number.isFinite(Number(choice)) ? choice.replace('.', locale.number.decimal) : choice;
}

/** Dates in the reader's own order */
function choiceFormat(format: NumberFormatOptions, locale: LocaleDefinition): NumberFormatOptions {
  return format.type === 'date' && format.datePattern ? { ...format, datePattern: format.datePattern.replace('YYYY-MM-DD', locale.date.pattern) } : format;
}

/** A choice as its reader typed it, in canonical text. */
export function readChoice(text: string, locale: LocaleDefinition | null): string {
  const parsed = locale && read(text, locale);
  if (!parsed) return text;
  const { value, numberFormat } = parsed;
  if (!numberFormat) return value;
  const datePattern = numberFormat.datePattern?.replace(locale.date.pattern, 'YYYY-MM-DD');
  const canonical = formatNumber(Number(value), datePattern ? { ...numberFormat, datePattern } : numberFormat);
  return parseInput(canonical)?.value === value ? canonical : value;
}

/** What a choice written in a rule puts into a cell. */
export function choiceLiteral(choice: string): { value: string; numberFormat?: NumberFormatOptions } {
  if (choice.startsWith('=') || isErrorCode(choice)) return { value: literalFor(choice, 'text') };
  return parseInput(choice) ?? { value: choice };
}

/** A limit at a cell: its value, or the formula while that gives no number. */
function limitAt(rule: SheetValidation, formula: string, cell: CellCoord, formulas: ValidationFormulas, locale: LocaleDefinition | null): string {
  const moved = formulaAt(rule, formula, cell);
  const result = formulas.evaluate(moved, cell);
  const value = typeof result === 'string' ? undefined : result.values[0];
  if (typeof value === 'number') return limitText(rule.type, value, locale);
  return (locale ? localizeFormula(moved, locale) : moved).slice(1);
}

/** What a rule asks for at one of its cells, for when it has no message of its own. */
export function ruleText(rule: SheetValidation, cell: CellCoord, formulas: ValidationFormulas, l10n: Localization): string {
  const strings = l10n.strings.validation;
  const { type, values, formula1 = '', formula2 = '', operator = 'between' } = rule;
  const locale = readerLocale(l10n);
  if (type === 'any') return l10n.t(strings.types.any);
  if (type === 'custom') return l10n.t(strings.notAllowed);
  if (type === 'list') {
    if (!values || values.length > LISTED) return l10n.t(strings.chooseFromList);
    return l10n.t(strings.chooseOneOf, { values: values.map((v) => choiceText(v, locale)).join(l10n.locale.listSeparator) });
  }
  return l10n.t((type === 'textLength' ? strings.askLength : strings.ask)[operator], {
    what: type === 'textLength' ? '' : l10n.t(strings.kinds[type]),
    min: limitAt(rule, formula1, cell, formulas, locale),
    max: takesTwo(operator) ? limitAt(rule, formula2, cell, formulas, locale) : '',
  });
}

/** What is said and shown for a value a rule doesn't allow: its own message, or what it asks for. */
export function errorText(rule: SheetValidation, cell: CellCoord, formulas: ValidationFormulas, l10n: Localization): { title?: string; message: string } {
  const { title, text } = rule.error ?? {};
  return { ...(title ? { title } : {}), message: text ?? ruleText(rule, cell, formulas, l10n) };
}
