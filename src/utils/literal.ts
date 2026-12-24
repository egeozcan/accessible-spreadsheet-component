/**
 * Writing values into cells so they read back exactly as given. A cell's
 * `rawValue` is read as a number, boolean, error code or formula when it
 * looks like one (`00123` is 123, `TRUE` a boolean, `=A1` a formula), so
 * text that would read as something else is stored as a text formula.
 */
import { type CellData, type CellFormat, dateToSerial } from '../types.js';
import { ERROR_CODE_LIST } from '../engine/parser.js';

/**
 * What to write into a cell so it holds a value of the given type as a
 * value. Text that would be read back as something else (`00456` as a
 * number, `TRUE`, `#N/A`, `=A1`) is written as a text formula, `="00456"`,
 * so it stays text.
 */
export function literalFor(value: string, type: CellData['type']): string {
  if (type !== 'text' || value === '') return value;
  const readsAsOther =
    value.startsWith('=') ||
    // Whitespace alone would display as an empty cell. The empty string was handled above.
    !isNaN(Number(value)) ||
    /^(true|false)$/i.test(value) ||
    ERROR_CODE_LIST.includes(value);
  // With a string for the replacement V8 keeps the result in pieces, at thirty times the memory of the text
  return readsAsOther ? `="${value.replace(/"/g, () => '""')}"` : value;
}

/** A value as host data gives it. */
export type LiteralValue = string | number | boolean | Date | null | undefined;

/** A cell to store: its raw value and format. */
export interface LiteralCell {
  rawValue: string;
  format?: CellFormat;
}

/**
 * A cell that holds `value` exactly: text stays text (`00123`, `TRUE`,
 * `=A1` included; only text that is an error code, `#N/A`, still reads as
 * that error, shown as the same text), numbers keep every digit, booleans are TRUE /
 * FALSE, a `Date` (read in local time, like NOW()) becomes a date serial
 * with a date format unless `format` has a number format, and null or
 * undefined is an empty cell. A number that is not finite becomes the
 * error a formula would give (`#VALUE!` for NaN, `#NUM!` for infinities).
 *
 * @param value - The value
 * @param format - The cell's format, kept as given
 */
export function literalCell(value: LiteralValue, format?: CellFormat): LiteralCell {
  const cell = (rawValue: string, fmt: CellFormat | undefined = format): LiteralCell =>
    fmt ? { rawValue, format: fmt } : { rawValue };
  if (value === null || value === undefined) return cell('');
  if (typeof value === 'string') return cell(literalFor(value, 'text'));
  if (typeof value === 'boolean') return cell(value ? 'TRUE' : 'FALSE');
  if (typeof value === 'number') {
    if (Number.isNaN(value)) return cell('#VALUE!');
    return cell(Number.isFinite(value) ? String(value) : '#NUM!');
  }
  const time = value.getTime();
  if (Number.isNaN(time)) return cell('#VALUE!');
  const serial =
    dateToSerial(value.getFullYear(), value.getMonth(), value.getDate(), value.getHours(), value.getMinutes(), value.getSeconds()) +
    value.getMilliseconds() / 86_400_000;
  if (format?.numberFormat) return cell(String(serial));
  const hasTime = serial % 1 !== 0;
  return cell(String(serial), {
    ...format,
    numberFormat: { type: 'date', datePattern: hasTime ? 'YYYY-MM-DD HH:mm:ss' : 'YYYY-MM-DD' },
  });
}
