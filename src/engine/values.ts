/**
 * The values formulas compute with: scalars (number, string, boolean,
 * `undefined` for a blank cell), error codes (strings such as `#N/A`),
 * arrays (`RangeValue`, whose elements can themselves be arrays), references
 * (`RefValue`) and functions made by LAMBDA (`LambdaValue`).
 *
 * A scalar error is thrown as an `Error` whose message is the code; inside an
 * array it is stored as the code string.
 */
import { CHARS_PER_STEP, tick } from './watch.js';
import type { CellArray, CellArrayItem } from '../types.js';
import { EN_US, type LocaleDefinition } from '../locale/locale.js';
import { ERROR_CODE_LIST, type Node } from './parser.js';

export const ERROR_CODES: ReadonlySet<string> = new Set(ERROR_CODE_LIST);

export function isErrorCode(v: unknown): v is string {
  // Looking up a long text means reading all of it
  return typeof v === 'string' && v.length < 20 && v.startsWith('#') && ERROR_CODES.has(v);
}

/** Map a thrown value to a spreadsheet error code. */
export function toErrorCode(e: unknown): string {
  const msg = e instanceof Error ? e.message : '';
  return msg.startsWith('#') && ERROR_CODES.has(msg) ? msg : '#ERROR!';
}

/**
 * A 2D array of values with shape information: what a range reference
 * (`A1:B5`), an array literal (`{1,2;3,4}`) or an array function produces.
 * `values` is row-major. An element can be a number, string, boolean,
 * `undefined` (blank), an error code string, or a nested `RangeValue`.
 */
export class RangeValue {
  readonly values: unknown[];
  readonly rows: number;
  readonly cols: number;
  /** What its rows and columns are, when a pivot function made it. Whatever is computed from it is a new array without one */
  layout?: import('./arrays.js').ArrayLayout;
  /** About how many bytes it takes, once that was counted (`arrayBytes()`) */
  bytes?: number;

  constructor(values: unknown[], rows: number, cols: number) {
    this.values = values;
    this.rows = rows;
    this.cols = cols;
  }

  get(row: number, col: number): unknown {
    return this.values[row * this.cols + col];
  }

  getRow(row: number): unknown[] {
    const start = row * this.cols;
    return this.values.slice(start, start + this.cols);
  }

  getCol(col: number): unknown[] {
    const result: unknown[] = [];
    for (let r = 0; r < this.rows; r++) {
      result.push(this.values[r * this.cols + col]);
    }
    return result;
  }

  /** A column (n×1) from a list of values. */
  static column(values: unknown[]): RangeValue {
    return new RangeValue(values, values.length, 1);
  }

  /** A row (1×n) from a list of values. */
  static row(values: unknown[]): RangeValue {
    return new RangeValue(values, 1, values.length);
  }
}

/** A sheet as the engine sees it. */
export interface EngineSheet {
  id: number;
  name: string;
  data: Map<string, import('../types.js').CellData>;
  /** Grid size; whole-column/row references span it */
  rows: number;
  cols: number;
  /** Cached extent of the cells that hold anything; null until needed */
  used: { rows: number; cols: number } | null;
}

/**
 * A reference to a rectangle of cells on one sheet. Functions that work on
 * references (ROW, OFFSET, the `:` operator, ...) receive it as is; everything
 * else receives the values it points to.
 */
export class RefValue {
  constructor(
    readonly sheet: EngineSheet,
    readonly top: number,
    readonly left: number,
    readonly bottom: number,
    readonly right: number,
    /** Whole-column (`A:C`) or whole-row (`1:3`) reference; its values are trimmed to the used part of the sheet */
    readonly whole: 'cols' | 'rows' | null = null,
    /** Written as a range (`A1:A1`), so it reads as an array even when it covers one cell */
    readonly area = false
  ) {}

  get rows(): number {
    return this.bottom - this.top + 1;
  }

  get cols(): number {
    return this.right - this.left + 1;
  }

  /** Whether this is a reference to one cell, which reads as that cell's value */
  get isCell(): boolean {
    return !this.area && this.top === this.bottom && this.left === this.right;
  }
}

/** Variable bindings of LET and LAMBDA, innermost first. */
export interface Scope {
  name: string;
  value: unknown;
  parent: Scope | null;
}

/** A function made by LAMBDA. */
export class LambdaValue {
  constructor(
    readonly params: string[],
    readonly body: Node,
    readonly scope: Scope | null,
    /** Runs the body with the given argument values */
    readonly call: (args: unknown[]) => unknown,
    /** The name of the built-in or custom function it stands for (`SUM` given as a value) */
    readonly builtin?: string
  ) {}
}

/**
 * How a calculation reads and writes numbers, dates and text: the workbook's
 * calculation locale (`calcLocale`), never the viewer's. The canonical
 * conventions (en-US) are exactly the engine's behaviour without a locale.
 * Built by `calcConventionsFor()` (`calc-locale.ts`).
 */
export interface CalcConventions {
  readonly locale: LocaleDefinition;
  /** en-US: numbers read and written as stored (`1.5`), the engine's own behaviour */
  readonly canonical: boolean;
  /** UPPER, PROPER */
  readonly upper: (s: string) => string;
  /** LOWER, PROPER, month names */
  readonly lower: (s: string) => string;
  /**
   * Text folded for case-insensitive comparison of values (`=`, lookups,
   * criteria, wildcards): `foldCase` in en-US; Turkish casing in tr, where
   * `I` is the capital of `ı` and `İ` of `i`. Identifiers (sheet and defined
   * names) always use `foldCase`, so names mean the same in every workbook.
   */
  readonly fold: (s: string) => string;
  /** Between the values of an array written as text (`ARRAYTOTEXT`, an array joined with `&`) */
  readonly listSeparator: string;
  /** Text order of SORT / SORTBY; null orders by `foldCase` code units */
  readonly compare: ((a: string, b: string) => number) | null;
}

export const CANONICAL_CONVENTIONS: CalcConventions = Object.freeze({
  locale: EN_US,
  canonical: true,
  upper: (s: string) => s.toUpperCase(),
  lower: (s: string) => s.toLowerCase(),
  fold: (s: string) => foldCase(s),
  listSeparator: ', ',
  compare: null,
});

/**
 * The conventions of the evaluation running now. Many functions coerce
 * without a context, so the engine sets this at the entry of every pass and
 * puts the previous one back when it ends (engines with different locales
 * can share a process, and one can call another from a custom function).
 */
let current: CalcConventions = CANONICAL_CONVENTIONS;

export function calcConventions(): CalcConventions {
  return current;
}

/** Make `next` the current conventions; returns the ones it replaces, to put back. */
export function swapCalcConventions(next: CalcConventions): CalcConventions {
  const previous = current;
  current = next;
  return previous;
}

/**
 * Number text in the locale's separators read as canonical number text:
 * its decimal separator becomes `.`, its group separator `,`, and any other
 * `.` or `,` a character no number has.
 */
export function canonicalNumberText(text: string, locale: LocaleDefinition): string {
  const { decimal, group } = locale.number;
  let out = '';
  for (const c of text) out += c === decimal ? '.' : c === group ? ',' : c === '.' || c === ',' ? '\u0000' : c;
  return out;
}

/** Canonical number text (`1,234.5`) in the locale's separators (`1.234,5`). */
export function localNumberText(text: string, locale: LocaleDefinition): string {
  return text.replace(/[.,]/g, (c) => (c === '.' ? locale.number.decimal : locale.number.group));
}

/**
 * Plain number text in a locale: `1,5`, `-1.234,5`, `1,5E3` in Turkish, groups
 * of three only (`1.5` is not a number there). NaN when it is not one.
 */
function localPlainNumber(text: string, locale: LocaleDefinition): number {
  const m = /^([+-]?)(\d{1,3}(?:,\d{3})+|\d*)(\.\d*)?([eE][+-]?\d+)?$/.exec(canonicalNumberText(text.trim(), locale));
  if (!m || !/\d/.test(m[2] + (m[3] ?? ''))) return NaN;
  return Number(m[1] + m[2].replace(/,/g, '') + (m[3] ?? '') + (m[4] ?? ''));
}

/**
 * `Number(text)` as the calculation reads it: canonically exactly
 * `Number(text)`; in another locale its plain number text (blank text is 0,
 * as with `Number`), anything else NaN.
 */
export function textNumber(text: string): number {
  if (current.canonical) return Number(text);
  return text.trim() === '' ? 0 : localPlainNumber(text, current.locale);
}

/** `Number(v)`, with text read in the calculation's locale (`textNumber`). */
export function looseNumber(v: unknown): number {
  return typeof v === 'string' ? textNumber(v) : Number(v);
}

/**
 * The error of a function where a value is wanted: the bare name of a
 * built-in or custom function (`=SUM(A1:A3)*Rate`) is an unknown name there.
 */
export function functionError(v: unknown, otherwise = '#VALUE!'): string {
  return v instanceof LambdaValue && v.builtin !== undefined ? '#NAME?' : otherwise;
}

/**
 * Coerce an operand of an arithmetic operator to a number.
 * Empty values are 0 and booleans are 1/0 (Excel semantics); anything else
 * that is not numeric is a #VALUE! error rather than a silent NaN. Text is
 * read in the calculation's locale (`"1,5"` in Turkish).
 */
export function toNumber(v: unknown): number {
  if (typeof v === 'number') return v;
  if (typeof v === 'boolean') return v ? 1 : 0;
  if (v === undefined || v === null || v === '') return 0;
  if (typeof v === 'string') {
    if (ERROR_CODES.has(v)) throw new Error(v);
    const n = textNumber(v);
    if (v.trim() !== '' && !isNaN(n)) return n;
  }
  throw new Error(functionError(v));
}

/** Text of a scalar as the `&` operator and text functions see it: numbers in the calculation's locale. */
export function toText(v: unknown): string {
  if (v === undefined || v === null) return '';
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
  if (typeof v === 'number') return current.canonical ? numberToText(v) : localNumberText(numberToText(v), current.locale);
  if (v instanceof RangeValue) {
    if (current.canonical) return arrayToText(v);
    // Numbers with a decimal comma: the values are separated by the locale's list separator
    const rows: string[] = [];
    for (let r = 0; r < v.rows; r++) rows.push(v.getRow(r).map((x) => (x instanceof RangeValue ? `{${toText(x)}}` : toText(x))).join(current.listSeparator));
    return rows.join(current.listSeparator);
  }
  if (v instanceof LambdaValue) throw new Error(functionError(v));
  return String(v);
}

/** A number as shown in a cell: 15 significant digits, no float noise. */
export function numberToText(n: number): string {
  return Number.isFinite(n) ? String(parseFloat(n.toPrecision(15))) : String(n);
}

/** Truthiness of a condition (IF, AND, FILTER's include, ...). Text other than TRUE/FALSE is #VALUE!. */
export function toBoolean(v: unknown): boolean {
  if (typeof v === 'boolean') return v;
  if (typeof v === 'number') return v !== 0;
  if (v === undefined || v === null || v === '') return false;
  if (typeof v === 'string') {
    if (ERROR_CODES.has(v)) throw new Error(v);
    const upper = v.toUpperCase();
    if (upper === 'TRUE') return true;
    if (upper === 'FALSE') return false;
    const n = textNumber(v);
    if (v.trim() !== '' && !isNaN(n)) return n !== 0;
  }
  return !!v;
}

/** Interpret a literal cell's raw text as a value (number, boolean or text). */
export function literalValue(raw: string): unknown {
  if (raw === '') return undefined;
  const num = Number(raw);
  if (!isNaN(num) && raw.trim() !== '') return num;
  const upper = raw.toUpperCase();
  if (upper === 'TRUE') return true;
  if (upper === 'FALSE') return false;
  return raw;
}

/** Every scalar in a value, going into arrays and nested arrays (row-major). */
export function flattenDeep(value: unknown, out: unknown[] = []): unknown[] {
  if (value instanceof RangeValue) {
    for (const v of value.values) flattenDeep(v, out);
  } else {
    out.push(value);
  }
  return out;
}

/**
 * Text shown for an array kept in one cell: items separated by `, `, rows
 * by `; `, nested arrays in braces. It is a display value, so numbers are
 * canonical whatever the calculation's locale. A function has no text, and
 * showing a cell can't fail: it is the error it would be alone.
 */
export function arrayToText(value: RangeValue): string {
  const item = (v: unknown): string =>
    v instanceof RangeValue ? `{${arrayToText(v)}}` : typeof v === 'number' ? numberToText(v) : v instanceof LambdaValue ? functionError(v) : toText(v);
  const rows: string[] = [];
  for (let r = 0; r < value.rows; r++) {
    rows.push(value.getRow(r).map(item).join(', '));
  }
  // A column reads as a plain list
  return value.cols === 1 ? rows.join(', ') : rows.join('; ');
}

/** The plain-data form of an array, as exposed on `CellData.array`. */
export function toCellArray(value: RangeValue): CellArray {
  const values: CellArrayItem[] = value.values.map((v) => {
    if (v instanceof RangeValue) return toCellArray(v);
    if (v === undefined || v === null) return null;
    if (typeof v === 'number' || typeof v === 'boolean' || typeof v === 'string') return v;
    return v instanceof LambdaValue ? functionError(v) : String(v);
  });
  return { rows: value.rows, cols: value.cols, values };
}

/** Whether two plain-data arrays are the same. */
export function cellArraysEqual(a: CellArray | undefined, b: CellArray | undefined): boolean {
  if (a === b) return true;
  if (!a || !b || a.rows !== b.rows || a.cols !== b.cols) return false;
  for (let i = 0; i < a.values.length; i++) {
    const x = a.values[i];
    const y = b.values[i];
    if (x === y) continue;
    if (x && y && typeof x === 'object' && typeof y === 'object') {
      if (!cellArraysEqual(x, y)) return false;
    } else {
      return false;
    }
  }
  return true;
}

/**
 * Text as compared ignoring case, the same in every locale: lower case, with
 * the `i̇` (i + U+0307) that `İ` lowercases to folded to `i`, so `İSTANBUL`
 * equals `istanbul`. Every character folds to as many UTF-16 code units as it
 * has, so positions in the folded text are positions in the original (unless
 * it holds a decomposed `İ`). The dotless `ı` stays apart from `i`.
 */
export function foldCase(s: string): string {
  return s.toLowerCase().replace(/i\u0307/g, 'i');
}

/** A value's text folded for comparison in the calculation's locale (see `CalcConventions.fold`). */
export function foldText(s: string): string {
  tick(s.length / CHARS_PER_STEP);
  return current.fold(s);
}

/** Excel's `=` for two scalars: numbers by value, text ignoring case, blank equal to 0 and "". */
export function scalarsEqual(a: unknown, b: unknown): boolean {
  if (a === undefined || a === null) a = typeof b === 'string' ? '' : typeof b === 'boolean' ? false : 0;
  if (b === undefined || b === null) b = typeof a === 'string' ? '' : typeof a === 'boolean' ? false : 0;
  if (typeof a === 'string' && typeof b === 'string') return foldText(a) === foldText(b);
  if (typeof a === 'boolean' || typeof b === 'boolean') return a === b;
  const isNum = (v: unknown) => typeof v === 'number' || (typeof v === 'string' && v.trim() !== '' && !isNaN(textNumber(v)));
  if (isNum(a) && isNum(b)) return looseNumber(a) === looseNumber(b);
  return false;
}
