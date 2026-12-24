/**
 * What every module that computes arrays shares: the registrar built-ins are
 * registered through, array conversion and size limits, and the layout a
 * pivot function attaches to its result. No function lives here.
 */
import type { FormulaContext, NumberFormatOptions } from '../types.js';
import { RangeValue } from './values.js';
import { room, tick } from './watch.js';

/** What the numbers of a list add up to; `min` and `max` mean nothing without any. */
export interface Totals {
  sum: number;
  count: number;
  min: number;
  max: number;
}

/**
 * Registers built-ins. `kinds` has one letter per argument, the last one
 * repeating (or the group after `|` repeating):
 * `n` single value, blank as 0 · `t` single value, blank as "" ·
 * `v` single value, blank as undefined and errors as their code ·
 * `a` array or value as is (a blank cell as 0) · `b` like `a`, but a blank
 * cell stays undefined · `r` reference as is · `x` like `a`, but an
 * error in the argument is captured as an `ArgumentError` · `s` like `b`,
 * but a reference comes as a `RangeReader` · `y` like `x`, but a reference
 * comes as a `RangeReader`.
 * Arrays given for `n`/`t`/`v` arguments call the function per element.
 */
export interface Registrar {
  def(
    name: string,
    kinds: string,
    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    fn: (ctx: FormulaContext, ...args: any[]) => unknown,
    opts?: { arity?: [number, number]; volatile?: boolean }
  ): void;
  /**
   * An aggregate: receives every value of its arguments in one list (arrays
   * and nested arrays flattened, blanks dropped). `propagate` makes an error
   * anywhere in the arguments the result.
   *
   * As in Excel, only direct arguments are coerced: of the values that come
   * through a reference or an array, only numbers and errors reach `fn`
   * (text such as `1.5`, or `1,5` in a tr workbook, and booleans in a range
   * never count). `allValues` passes them all, for the functions that count
   * text and booleans in ranges (the A-variants, COUNTA, CONCAT). `total`
   * gives the same from the totals of a range, where they are known.
   */
  agg(name: string, fn: (values: unknown[]) => unknown, opts?: { propagate?: boolean; allValues?: boolean; total?: (totals: Totals) => number }): void;
}

/** What `SUBTOTAL` and `AGGREGATE` leave out of the references they read: bits, combined with `|`. */
export const SKIP = { filtered: 1, hidden: 2, subtotals: 4, aggregates: 8 } as const;

/** A reference whose values are read by the function itself, which knows what to leave out. */
export class RangeReader {
  /** @param read - Its values; cells that `skip` (`SKIP`) leaves out are blank */
  constructor(readonly read: (skip: number) => RangeValue) {}
}

/** What a row or column of a pivot's numbers is. */
export interface LayoutGroup {
  /** One group, the subtotal of an outer group, or everything */
  kind: 'item' | 'subtotal' | 'grand';
  /** Its label on every level, `''` below a subtotal's own; for `grand` the word for the total */
  labels: unknown[];
  /** How many levels it is a group of: all for an item, 0 for everything */
  depth: number;
  /** Rows: which of the stacked functions (`functions`); columns: which of the value columns (`values`) */
  value: number;
}

/** What the rows and columns of a GROUPBY or PIVOTBY result are. Everything else about the result is values. */
export interface ArrayLayout {
  /** Rows above the numbers, columns left of them */
  headerRows: number;
  labelCols: number;
  /** First of the header rows with the column fields' labels */
  labelRow: number;
  /** Names of the fields, `''` where none is known */
  rowFields: string[];
  colFields: string[];
  /** Names of the value columns: the field, the function, or both */
  values: string[];
  /** Names of the functions whose results are below each other; empty when they are side by side */
  functions: string[];
  rows: LayoutGroup[];
  cols: LayoutGroup[];
}

/** Number formats for a pivot's values, and for the labels of its row and then column fields. */
export interface SpillFormats {
  valueFormats: ReadonlyArray<NumberFormatOptions | null>;
  labelFormats: ReadonlyArray<NumberFormatOptions | null>;
}

/** The format of the cell at a place in a pivot, counted from its first cell. */
export function layoutFormat(layout: ArrayLayout, formats: SpillFormats, row: number, col: number): NumberFormatOptions | null | undefined {
  const { headerRows, labelCols, rowFields, colFields } = layout;
  if (row >= headerRows && col >= labelCols) return formats.valueFormats[layout.cols[col - labelCols]?.value];
  if (row >= headerRows) return formats.labelFormats[col];
  const level = row - layout.labelRow;
  return col >= labelCols && level >= 0 && level < colFields.length ? formats.labelFormats[rowFields.length + level] : undefined;
}

/** Any value as a `RangeValue` (a scalar becomes 1×1). */
export function asArray(arg: unknown): RangeValue {
  if (arg instanceof RangeValue) return arg;
  if (Array.isArray(arg)) return RangeValue.column(arg);
  return new RangeValue([arg], 1, 1);
}

/** Numbers in ascending order; the same way as `sort()` with a comparison, but many times faster. */
export function ascending(numbers: readonly number[]): number[] {
  tick(2 * numbers.length);
  return Array.from(Float64Array.from(numbers).sort());
}

/** The most cells an array result may have; larger ones are #NUM!. Checked before allocating. */
export const MAX_ARRAY_CELLS = 10_000_000;
export function checkArraySize(rows: number, cols: number): void {
  if (!(rows * cols <= MAX_ARRAY_CELLS)) throw new Error('#NUM!');
  // Whoever asks is about to fill it
  tick(rows * cols);
  room(8 * rows * cols);
}
