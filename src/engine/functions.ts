/**
 * Built-in formula functions that only need their argument values. Functions
 * that work on references, evaluate lazily or call lambdas live in
 * `formula-engine.ts`.
 */
import { type FormulaContext, dateSerialToDate, dateToSerial } from '../types.js';
import type { LocaleDefinition } from '../locale/locale.js';
import { parseFormatCode } from '../formats/code.js';
import { canonicalizeFormatCode } from '../formats/localize.js';
import { renderNumber, renderText } from '../formats/render.js';
import { registerMathBuiltins } from './functions-math.js';
import { registerStatsBuiltins } from './functions-stats.js';
import { registerDistributionsBuiltins } from './functions-distributions.js';
import { registerTextBuiltins } from './functions-text.js';
import { registerDatetimeBuiltins } from './functions-datetime.js';
import { registerFinancialBuiltins } from './functions-financial.js';
import { registerLogicalInfoBuiltins } from './functions-logical-info.js';
import { parseDateText } from './functions-datetime.js';
import {
  RangeValue,
  calcConventions,
  canonicalNumberText,
  flattenDeep,
  foldText,
  isErrorCode,
  localNumberText,
  looseNumber,
  scalarsEqual,
  textNumber,
  toBoolean,
  toNumber,
  toText,
} from './values.js';
import { CHARS_PER_STEP, tick } from './watch.js';
import { type Registrar, MAX_ARRAY_CELLS, asArray, ascending, checkArraySize } from './arrays.js';

// Moved to arrays.ts; kept here so existing imports keep working
export { type Registrar, MAX_ARRAY_CELLS, asArray, checkArraySize };

/**
 * Serial of the local wall-clock time: what NOW() gives unless the engine
 * was given a clock. Computed from date fields rather than a timestamp
 * difference, so the timezone offset in effect in 1899 (often a non-whole-hour
 * local mean time) doesn't skew the result.
 */
function localNowSerial(): number {
  const now = new Date();
  return (
    dateToSerial(now.getFullYear(), now.getMonth(), now.getDate(), now.getHours(), now.getMinutes(), now.getSeconds()) +
    now.getMilliseconds() / 86_400_000
  );
}

/** A captured argument error; the function rethrows it only if it uses the argument. */
export class ArgumentError {
  constructor(readonly code: string) {}
}

/**
 * Ordering used by approximate-match lookups: numbers compare numerically,
 * text compares case-insensitively, and values of different kinds are
 * incomparable (NaN), so they never match.
 */
function lookupCompare(a: unknown, b: unknown): number {
  const isNum = (v: unknown) => typeof v === 'number';
  if (a === undefined || b === undefined) return NaN;
  if (isNum(a) && isNum(b)) return Number(a) - Number(b);
  if (isNum(a) || isNum(b) || typeof a === 'boolean' || typeof b === 'boolean') return NaN;
  const as = foldText(String(a));
  const bs = foldText(String(b));
  return as < bs ? -1 : as > bs ? 1 : 0;
}

/**
 * Index of the last value <= `lookup` in an ascending list, stopping at the
 * first larger value; values of a different kind are skipped. -1 if none.
 */
function approximateMatch(values: unknown[], lookup: unknown): number {
  let match = -1;
  for (let i = 0; i < values.length; i++) {
    tick();
    const cmp = lookupCompare(values[i], lookup);
    if (isNaN(cmp)) continue;
    if (cmp > 0) break;
    match = i;
  }
  return match;
}

/** The criterion operand read last: one is tested against many cells */
let lastOperand: { target: string; conventions: unknown; number: number } | null = null;

/** The number a criterion operand stands for: 5, 1e3, 10%, $1,000, 1/1/2025, 14:30; NaN for plain text. */
function criterionNumber(target: string): number {
  const conventions = calcConventions();
  if (lastOperand?.target !== target || lastOperand.conventions !== conventions) {
    lastOperand = { target, conventions, number: operandNumber(target) };
  }
  return lastOperand.number;
}

function operandNumber(target: string): number {
  const plain = textNumber(target);
  if (!isNaN(plain) || target.trim() === '') return plain;
  try {
    return parseNumberText(target.trim());
  } catch {
    const parsed = parseDateText(target.trim());
    return parsed ? (parsed.date ?? 0) + (parsed.time ?? 0) : NaN;
  }
}

/**
 * Helper to check if a value matches a criteria string.
 * Supports operator prefixes: <>, >=, <=, >, <, =
 * Without operator prefix, does exact match (case-insensitive for strings).
 */
export function matchesCriteria(value: unknown, criteria: string): boolean {
  // "=" matches only a truly empty cell, "<>" anything that is not (a "" result is not empty)
  if (criteria === '=') return value === undefined;
  if (criteria === '<>') return value !== undefined;
  let op = '=';
  let target = criteria;

  if (criteria.startsWith('<>')) {
    op = '<>';
    target = criteria.substring(2);
  } else if (criteria.startsWith('>=')) {
    op = '>=';
    target = criteria.substring(2);
  } else if (criteria.startsWith('<=')) {
    op = '<=';
    target = criteria.substring(2);
  } else if (criteria.startsWith('>')) {
    op = '>';
    target = criteria.substring(1);
  } else if (criteria.startsWith('<')) {
    op = '<';
    target = criteria.substring(1);
  } else if (criteria.startsWith('=')) {
    op = '=';
    target = criteria.substring(1);
  }

  // A logical criterion matches logical cells only, never the text "TRUE"
  if (op === '=' || op === '<>') {
    const word = foldText(target.trim());
    if (word === 'true' || word === 'false') {
      const same = typeof value === 'boolean' && value === (word === 'true');
      return op === '=' ? same : !same;
    }
  }

  const numTarget = criterionNumber(target);
  const numValue = looseNumber(value);
  const targetNumeric = !isNaN(numTarget) && target.trim() !== '';
  // A logical is not a number for criteria: COUNTIF(range, 1) does not count TRUE
  const valueNumeric = typeof value !== 'boolean' && !isNaN(numValue) && String(value).trim() !== '';
  const bothNumeric = targetNumeric && valueNumeric;

  // Relational operators only compare like with like: a number criterion matches number cells
  // only (numeric text and logicals are skipped), a text criterion matches text cells only
  const relational = op !== '=' && op !== '<>';
  if (relational) {
    if (targetNumeric ? typeof value !== 'number' : typeof value !== 'string' || isErrorCode(value)) return false;
  }

  const valLower = foldText(String(value));
  const targetLower = foldText(target);

  // Text equality supports Excel wildcards: * (any run), ? (one char), ~ escapes.
  const wildcard = (op === '=' || op === '<>') && !bothNumeric ? compileWildcard(target) : null;

  // Wildcards only ever match text (Excel: COUNTIF(range, "*") counts text
  // cells) — not numbers, booleans, or error values carried as strings.
  const wildcardMatch = () =>
    typeof value === 'string' && !isErrorCode(value) && wildcardMatches(wildcard!, value);

  switch (op) {
    case '=':
      if (bothNumeric) return numValue === numTarget;
      if (wildcard) return wildcardMatch();
      return valLower === targetLower;
    case '<>':
      // Numeric text counts as different from the number it spells, unlike in equality
      if (targetNumeric && !bothNumeric) return true;
      if (bothNumeric) return typeof value === 'number' ? numValue !== numTarget : true;
      if (wildcard) return !wildcardMatch();
      return valLower !== targetLower;
    case '>':
      return bothNumeric ? numValue > numTarget : valLower > targetLower;
    case '<':
      return bothNumeric ? numValue < numTarget : valLower < targetLower;
    case '>=':
      return bothNumeric ? numValue >= numTarget : valLower >= targetLower;
    case '<=':
      return bothNumeric ? numValue <= numTarget : valLower <= targetLower;
    default:
      return false;
  }
}

export type WildcardToken = { kind: 'lit'; ch: string } | { kind: 'any' } | { kind: 'star' };

/**
 * Compile an Excel wildcard pattern (`*` any run, `?` one character, `~`
 * escapes the next `*`, `?` or `~`) into tokens for `wildcardMatches`.
 * Returns null when the pattern has no wildcard syntax at all.
 */
let lastPattern: string | undefined;
let lastTokens: WildcardToken[] | null = null;

export function compileWildcard(pattern: string): WildcardToken[] | null {
  if (!/[*?~]/.test(pattern)) return null;
  // A lookup tests one pattern against many cells: compile it once
  if (pattern === lastPattern) return lastTokens;
  const tokens: WildcardToken[] = [];
  // Split into code points before folding each one, so each stays one
  // character for `?`, folded as wildcardMatches folds the text
  const chars = [...pattern];
  for (let i = 0; i < chars.length; i++) {
    const ch = chars[i];
    if (ch === '~' && i + 1 < chars.length && '*?~'.includes(chars[i + 1])) {
      tokens.push({ kind: 'lit', ch: foldText(chars[++i]) });
    } else if (ch === '*') {
      // Consecutive stars are equivalent to one
      if (tokens[tokens.length - 1]?.kind !== 'star') tokens.push({ kind: 'star' });
    } else if (ch === '?') {
      tokens.push({ kind: 'any' });
    } else {
      tokens.push({ kind: 'lit', ch: foldText(ch) });
    }
  }
  lastPattern = pattern;
  lastTokens = tokens;
  return tokens;
}

/** A run of literals and `?` between stars: `null` stands for "any one character". */
export type WildSegment = Array<string | null>;

/** The star-separated segments of a wildcard pattern (empty ones left out) and whether it starts or ends with a star. */
type SegmentedPattern = { segments: WildSegment[]; leading: boolean; trailing: boolean };
const segmented = new WeakMap<WildcardToken[], SegmentedPattern>();

export function wildcardSegments(tokens: WildcardToken[]): SegmentedPattern {
  const cached = segmented.get(tokens);
  if (cached) return cached;
  const segments: WildSegment[] = [[]];
  for (const tok of tokens) {
    if (tok.kind === 'star') segments.push([]);
    else segments[segments.length - 1].push(tok.kind === 'any' ? null : tok.ch);
  }
  const result = {
    segments: segments.filter((seg) => seg.length > 0),
    leading: tokens.length > 0 && tokens[0].kind === 'star',
    trailing: tokens.length > 0 && tokens[tokens.length - 1].kind === 'star',
  };
  segmented.set(tokens, result);
  return result;
}

/** Whether `seg` matches `text` exactly at `at`. */
export function segmentAt(seg: WildSegment, text: string[], at: number): boolean {
  if (at < 0 || at + seg.length > text.length) return false;
  for (let k = 0; k < seg.length; k++) if (seg[k] !== null && seg[k] !== text[at + k]) return false;
  return true;
}

/**
 * Leftmost position >= `start` where `seg` matches and ends by `limit`, or -1. A segment of
 * plain characters is searched with Knuth-Morris-Pratt (linear); one with `?` tries each position.
 */
export function findSegment(seg: WildSegment, text: string[], start: number, limit = text.length): number {
  const m = seg.length;
  if (seg.includes(null)) {
    // Segments with `?` are tried position by position; cap the work so one formula cannot stall the sheet
    if ((limit - start) * m > 10_000_000) throw new Error('#VALUE!');
    let at = start;
    while (at + m <= limit && !segmentAt(seg, text, at)) at++;
    tick(((at - start + 1) * m) / CHARS_PER_STEP);
    return at + m <= limit ? at : -1;
  }
  const fail = new Array<number>(m).fill(0);
  for (let i = 1, k = 0; i < m; i++) {
    while (k > 0 && seg[i] !== seg[k]) k = fail[k - 1];
    if (seg[i] === seg[k]) k++;
    fail[i] = k;
  }
  let k = 0;
  let i = start;
  for (; i < limit && k < m; i++) {
    while (k > 0 && text[i] !== seg[k]) k = fail[k - 1];
    if (text[i] === seg[k]) k++;
  }
  tick((i - start + m) / 10);
  return k === m ? i - m : -1;
}

/**
 * Case-insensitive whole-string wildcard match. The pattern's segments between stars are placed
 * leftmost-first (the first anchored at the start and the last at the end unless the pattern
 * starts or ends with a star), each found with a linear search, so the cost stays O(pattern +
 * text) for plain segments — unlike a RegExp, which can backtrack exponentially on "*a*a*a*b".
 */
export function wildcardMatches(tokens: WildcardToken[], value: string): boolean {
  const { segments, leading, trailing } = wildcardSegments(tokens);
  // Too short to hold every segment: no match, without looking at the text
  let needed = 0;
  for (const seg of segments) needed += seg.length;
  if (value.length < needed && [...value].length < needed) return false;
  // One code point at a time, as the pattern is (folding the whole text would turn a final Σ into ς)
  tick(value.length);
  const text = [...value].map(foldText);
  if (segments.length === 0) return tokens.length > 0 || text.length === 0; // only stars, or empty
  if (!leading && !trailing && segments.length === 1) {
    return segments[0].length === text.length && segmentAt(segments[0], text, 0);
  }
  let pos = 0;
  let from = 0;
  let until = segments.length;
  let end = text.length;
  if (!leading) {
    if (!segmentAt(segments[0], text, 0)) return false;
    pos = segments[0].length;
    from = 1;
  }
  if (!trailing) {
    const last = segments[segments.length - 1];
    end = text.length - last.length;
    if (end < pos || !segmentAt(last, text, end)) return false;
    until -= 1;
  }
  for (let k = from; k < until; k++) {
    const at = findSegment(segments[k], text, pos, end);
    if (at < 0) return false;
    pos = at + segments[k].length;
  }
  return true;
}

/**
 * A criteria argument as text: a number as the calculation's locale writes it
 * (`COUNTIF(A:A; 1,5)` matches as `"1,5"` reads), anything else as `String()`.
 */
export function criterionText(criteria: unknown): string {
  const conventions = calcConventions();
  if (typeof criteria === 'number' && !conventions.canonical) return localNumberText(String(criteria), conventions.locale);
  return String(criteria);
}

/** Criteria match that also handles empty cells: they match "", "=" and "<>x" (not equal to x), nothing else. */
export function cellMatchesCriteria(value: unknown, criteria: string): boolean {
  if (value === undefined) return criteria === '' || criteria === '=' || (criteria.startsWith('<>') && criteria.length > 2);
  return matchesCriteria(value, criteria);
}

/** The same criterion over the same range is asked for again by formulas next to each other: so many results are kept. */
const MAX_KEPT_CRITERIA = 16;

/**
 * The values of a range by what a criterion of equality finds them with, for
 * `=COUNTIF(A$1:A$1500,A1)` filled down: without it, every formula goes
 * through the whole range. Ranges that grow from one start share one index
 * (`=COUNTIF(A$1:A1,A1)` filled down), which holds the longest so far.
 */
class CriteriaIndex {
  private readonly _byNumber = new Map<number, number[]>();
  /** All with that text, and those of them that read as no number */
  private readonly _byText = new Map<string, { all: number[]; words: number[] }>();
  private readonly _blank: number[] = [];
  /** What going through the first `length` values gave */
  private readonly _kept = new Map<string, { length: number; found: number[] }>();
  private _length = 0;

  /** The positions among `values`, which are the first of those there were, or have them first. */
  positions(values: readonly unknown[], criteria: string): readonly number[] {
    const equal = this.equal(values, criteria);
    if (equal) return equal;
    let kept = this._kept.get(criteria);
    if (!kept) {
      if (this._kept.size >= MAX_KEPT_CRITERIA) this._kept.clear();
      this._kept.set(criteria, (kept = { length: 0, found: [] }));
    }
    if (kept.length < values.length) {
      // A new list: the one there was may be in use
      const found = scan(values, criteria, kept.length);
      kept.found = kept.found.length === 0 ? found : found.length === 0 ? kept.found : kept.found.concat(found);
      kept.length = values.length;
    }
    return upTo(kept.found, values.length);
  }

  /** Those a criterion of equality matches; undefined for one of another kind, or with wildcards. */
  equal(values: readonly unknown[], criteria: string): readonly number[] | undefined {
    this._add(values);
    const equal = this._equal(criteria);
    return equal && upTo(equal, values.length);
  }

  private _add(values: readonly unknown[]): void {
    const from = this._length;
    if (values.length <= from) return;
    this._length = values.length;
    tick(4 * (values.length - from));
    for (let i = from; i < values.length; i++) {
      const value = values[i];
      if (value === undefined) {
        this._blank.push(i);
        continue;
      }
      const text = String(value);
      const number = typeof value === 'boolean' || text.trim() === '' ? NaN : looseNumber(value);
      if (!isNaN(number)) {
        const equal = this._byNumber.get(number);
        if (equal) equal.push(i);
        else this._byNumber.set(number, [i]);
      }
      const folded = foldText(text);
      let same = this._byText.get(folded);
      if (!same) this._byText.set(folded, (same = { all: [], words: [] }));
      same.all.push(i);
      if (isNaN(number)) same.words.push(i);
    }
  }

  private _equal(criteria: string): readonly number[] | undefined {
    if (criteria === '=') return this._blank;
    if (/^[<>]/.test(criteria)) return undefined;
    const target = criteria.replace(/^=/, '');
    const word = foldText(target.trim());
    if (word === 'true' || word === 'false' || compileWildcard(target)) return undefined;
    const number = target.trim() === '' ? NaN : criterionNumber(target);
    const text = this._byText.get(foldText(target));
    if (!isNaN(number)) return merged(this._byNumber.get(number), text?.words);
    return criteria === '' ? merged(this._blank, text?.all) : (text?.all ?? []);
  }
}

/** The positions below `length`, of a list in order. */
function upTo(positions: readonly number[], length: number): readonly number[] {
  if (positions.length === 0 || positions[positions.length - 1] < length) return positions;
  let [low, high] = [0, positions.length];
  while (low < high) {
    const middle = (low + high) >> 1;
    if (positions[middle] < length) low = middle + 1;
    else high = middle;
  }
  tick(low / 10);
  return positions.slice(0, low);
}

/** Two lists of positions as one, in order. */
function merged(a: readonly number[] = [], b: readonly number[] = []): readonly number[] {
  if (a.length === 0 || b.length === 0) return a.length ? a : b;
  return ascending([...a, ...b]);
}

function scan(values: readonly unknown[], criteria: string, from = 0): number[] {
  const found: number[] = [];
  for (let i = from; i < values.length; i++) {
    tick(2);
    if (cellMatchesCriteria(values[i], criteria)) found.push(i);
  }
  return found;
}

/** The ranges criteria were asked about: with no index after the first time, when it isn't worth its making yet */
const INDEXES = new WeakMap<readonly unknown[], { asked: boolean; index?: CriteriaIndex }>();
/** A shorter range is gone through as fast as an index of it is made */
const MIN_INDEXED = 32;

/** Says that `values` starts with all of `first`, another range that is kept: they share an index. */
export function growsFrom(first: readonly unknown[], values: readonly unknown[]): void {
  let known = INDEXES.get(first);
  if (!known) INDEXES.set(first, (known = { asked: false }));
  INDEXES.set(values, known);
}

function indexOf(values: readonly unknown[]): CriteriaIndex | null {
  if (values.length < MIN_INDEXED) return null;
  let known = INDEXES.get(values);
  if (!known) INDEXES.set(values, (known = { asked: false }));
  if (known.asked) return (known.index ??= new CriteriaIndex());
  known.asked = true;
  return null;
}

/** The positions of the values that match a criterion, in order. A list that is asked about must not be changed any more. */
export function matching(values: readonly unknown[], criteria: string): readonly number[] {
  const found = indexOf(values)?.positions(values, criteria) ?? scan(values, criteria);
  tick(found.length);
  return found;
}

/** The values of `other` placed on the shape of `range` from its top-left cell (blank outside `other`); `range` itself if there is no `other`. */
function alignedTo(range: unknown, other: unknown): unknown[] {
  if (other === undefined) return toValueList(range);
  const [rows, cols] = rangeShape(range);
  const source = asArray(other);
  if (source.rows === rows && source.cols === cols) return source.values;
  tick(rows * cols);
  const out: unknown[] = new Array(rows * cols);
  for (let r = 0; r < rows; r++) {
    for (let c = 0; c < cols; c++) out[r * cols + c] = r < source.rows && c < source.cols ? source.get(r, c) : undefined;
  }
  return out;
}

/** [rows, cols] of a range argument; arrays are a column, scalars 1×1. */
function rangeShape(arg: unknown): [number, number] {
  if (arg instanceof RangeValue) return [arg.rows, arg.cols];
  if (Array.isArray(arg)) return [arg.length, 1];
  return [1, 1];
}

/** Flat list of values from a range, array, or single value. */
function toValueList(arg: unknown): unknown[] {
  if (arg instanceof RangeValue) return arg.values;
  if (Array.isArray(arg)) return arg;
  return [arg];
}

/**
 * Evaluate `(criteria_range, criteria)` pairs as used by SUMIFS/COUNTIFS/
 * AVERAGEIFS. Returns the positions that satisfy every pair, in order. Every
 * criteria range must have the same shape as `shapeOf`, otherwise #VALUE!.
 */
export function matchAllCriteria(pairs: unknown[], shapeOf: unknown): readonly number[] {
  if (pairs.length === 0 || pairs.length % 2 !== 0) throw new Error('#VALUE!');
  const [rows, cols] = rangeShape(shapeOf);
  const tests: Array<{ values: unknown[]; criteria: string }> = [];
  for (let p = 0; p < pairs.length; p += 2) {
    const [r, c] = rangeShape(pairs[p]);
    if (r !== rows || c !== cols) throw new Error('#VALUE!');
    tests.push({ values: toValueList(pairs[p]), criteria: criterionText(pairs[p + 1]) });
  }
  // From the shortest list that is at hand, the other pairs only test what is in it
  let first = -1;
  let found: readonly number[] | undefined;
  tests.forEach(({ values, criteria }, i) => {
    const equal = indexOf(values)?.equal(values, criteria);
    if (equal && (!found || equal.length < found.length)) [first, found] = [i, equal];
  });
  if (!found) [first, found] = [0, matching(tests[0].values, tests[0].criteria)];
  return tests.reduce((left, { values, criteria }, i) => {
    tick(2 * left.length);
    return i === first ? left : left.filter((at) => cellMatchesCriteria(values[at], criteria));
  }, found);
}

/**
 * Number text as VALUE reads it: 12, -3.5e2, 1,000, $1,000, 12%; anything else
 * throws. In another calculation locale its own text: `1.234,5`, `%12`,
 * `₺1.200`, `1.200 TL` in Turkish.
 */
export function parseNumberText(text: string): number {
  const conventions = calcConventions();
  if (!conventions.canonical) return parseLocalNumberText(text, conventions.locale);
  // A leading currency symbol: $1,000 and -$5 are numbers
  let str = text;
  // Accounting negatives: (1,234.56)
  let negative = false;
  if (/^\(.*\)$/.test(str)) {
    negative = true;
    str = str.slice(1, -1).trim();
  }
  str = str.replace(/^([+-]?)\s*\$\s*/, '$1');
  let percent = false;
  if (str.endsWith('%')) {
    percent = true;
    str = str.slice(0, -1).trim();
  }
  // Thousands separators must group in threes: 1,000 and 12,345,678.9 are numbers, 1,00 is not
  if (str.includes(',')) {
    if (!/^[+-]?\d{1,3}(,\d{3})+(\.\d*)?$/.test(str)) throw new Error('#VALUE!');
    str = str.replace(/,/g, '');
  }
  if (!/^[+-]?(\d+(\.\d*)?|\.\d+)(e[+-]?\d+)?$/i.test(str)) throw new Error('#VALUE!');
  const num = Number(str);
  return (negative ? -1 : 1) * (percent ? num / 100 : num);
}

/** `parseNumberText` in a locale: its separators, percent sign on either side, its currency symbols before or after. */
function parseLocalNumberText(text: string, locale: LocaleDefinition): number {
  let str = text.trim();
  let negative = false;
  // Accounting negatives: (1.234,56)
  if (/^\(.*\)$/.test(str)) {
    negative = true;
    str = str.slice(1, -1).trim();
  }
  let sign = '';
  const takeSign = () => {
    if (sign === '' && /^[+-]/.test(str)) {
      sign = str[0];
      str = str.slice(1).trim();
    }
  };
  takeSign();
  for (const symbol of locale.currency.symbols) {
    if (str.startsWith(symbol)) {
      str = str.slice(symbol.length).trim();
      takeSign();
      break;
    }
    if (str.endsWith(symbol)) {
      str = str.slice(0, -symbol.length).trim();
      break;
    }
  }
  let percent = false;
  if (str.startsWith('%')) {
    percent = true;
    str = str.slice(1).trim();
  } else if (str.endsWith('%')) {
    percent = true;
    str = str.slice(0, -1).trim();
  }
  const canonical = canonicalNumberText(str, locale);
  // Thousands separators must group in threes: 1.000 and 12.345.678,9 are numbers, 1.5 is not
  if (!/^(\d{1,3}(,\d{3})+|\d+)?(\.\d*)?(e[+-]?\d+)?$/i.test(canonical) || !/\d/.test(canonical.split(/e/i)[0])) {
    throw new Error('#VALUE!');
  }
  const num = Number(canonical.replace(/,/g, ''));
  return (negative !== (sign === '-') ? -1 : 1) * (percent ? num / 100 : num);
}

/** Numbers (or numeric strings) among flattened aggregate arguments; text and booleans are skipped. */
export function numericArgs(args: unknown[]): number[] {
  const nums: number[] = [];
  for (const v of args) {
    if (typeof v === 'number') nums.push(v);
    else if (typeof v === 'string' && v.trim() !== '' && !isNaN(looseNumber(v))) nums.push(looseNumber(v));
  }
  return nums;
}

/**
 * Round `n` to `digits` decimal places with the given rounding function,
 * applied to the magnitude (so ceil rounds away from zero, floor toward it).
 */
function roundMagnitude(n: number, digits: number, round: (x: number) => number): number {
  const factor = Math.pow(10, digits);
  // Neutralise IEEE 754 drift (e.g. 1.005*100 → 100.4999…) before rounding.
  const shifted = parseFloat((Math.abs(n) * factor).toPrecision(15));
  return (Math.sign(n) * round(shifted)) / factor;
}

/** Date serial number argument → Date (UTC fields), rejecting negatives. */
function serialArg(v: unknown): Date {
  const serial = toNumber(v);
  if (serial < 0) throw new Error('#NUM!');
  return dateSerialToDate(Math.floor(serial));
}

/**
 * Exact match as the lookups do it: numbers by value, text ignoring case (with
 * the * ? ~ wildcards when `wildcards`), booleans with booleans. Values of
 * different kinds never match ("2" is not 2, TRUE is not 1).
 */
function looseEquals(cell: unknown, lookup: unknown, wildcards = true): boolean {
  if (typeof cell === 'number' || typeof lookup === 'number') {
    return typeof cell === 'number' && typeof lookup === 'number' && cell === lookup;
  }
  if (typeof cell === 'boolean' || typeof lookup === 'boolean') return cell === lookup;
  if (cell === undefined || lookup === undefined) return cell === lookup;
  const c = String(cell);
  const l = String(lookup);
  if (wildcards) {
    const tokens = compileWildcard(l);
    if (tokens) return !isErrorCode(c) && wildcardMatches(tokens, c);
  }
  return foldText(c) === foldText(l);
}

/**
 * Sort order of values in SORT / SORTBY / XMATCH: numbers, then text
 * (ignoring case), then FALSE, TRUE, then errors; blanks always last.
 */
function sortRank(v: unknown): number {
  if (v === undefined || v === null || v === '') return 4;
  if (typeof v === 'number') return 0;
  if (typeof v === 'boolean') return 2;
  if (isErrorCode(v)) return 3;
  return 1;
}

export function compareForSort(a: unknown, b: unknown, direction: number): number {
  tick();
  const ra = sortRank(a);
  const rb = sortRank(b);
  // Blanks stay last in either direction
  if (ra === 4 || rb === 4) return ra - rb;
  if (ra !== rb) return (ra - rb) * direction;
  if (ra === 0) return ((a as number) - (b as number)) * direction;
  if (ra === 2) return (Number(a) - Number(b)) * direction;
  // Text in the calculation locale's order (Turkish: ı before i, ş after s)
  const collate = calcConventions().compare;
  if (collate) return collate(String(a), String(b)) * direction;
  const as = foldText(String(a));
  const bs = foldText(String(b));
  return (as < bs ? -1 : as > bs ? 1 : 0) * direction;
}

/** A whole number argument; text that is not a number is #VALUE!. */
function intArg(v: unknown, fallback?: number): number {
  if (v === undefined) {
    if (fallback === undefined) throw new Error('#VALUE!');
    return fallback;
  }
  return Math.trunc(toNumber(v));
}

/** Key that is equal for values UNIQUE and HAS treat as the same. */
function identityKey(v: unknown): string {
  tick(2);
  if (v instanceof RangeValue) return 'a:' + v.rows + 'x' + v.cols + ':' + v.values.map(identityKey).join('\u0001');
  if (v === undefined || v === null) return 'b:';
  if (typeof v === 'number') return 'n:' + v;
  if (typeof v === 'boolean') return 'l:' + v;
  return 's:' + foldText(String(v));
}

/** Pick rows (or columns) of an array by index. */
function pickRows(arr: RangeValue, indices: number[]): RangeValue {
  checkArraySize(indices.length, arr.cols);
  const values: unknown[] = [];
  for (const r of indices) for (let c = 0; c < arr.cols; c++) values.push(arr.get(r, c));
  return new RangeValue(values, indices.length, arr.cols);
}

function pickCols(arr: RangeValue, indices: number[]): RangeValue {
  checkArraySize(arr.rows, indices.length);
  const values: unknown[] = [];
  for (let r = 0; r < arr.rows; r++) for (const c of indices) values.push(arr.get(r, c));
  return new RangeValue(values, arr.rows, indices.length);
}

export function transpose(arr: RangeValue): RangeValue {
  const values: unknown[] = [];
  for (let c = 0; c < arr.cols; c++) for (let r = 0; r < arr.rows; r++) values.push(arr.get(r, c));
  return new RangeValue(values, arr.cols, arr.rows);
}

/** 1-based positions (negative counts from the end) → 0-based indices; out of range is #VALUE!. */
function positions(args: unknown[], size: number): number[] {
  const out: number[] = [];
  for (const arg of args) {
    for (const v of flattenDeep(arg)) {
      const n = intArg(v);
      const i = n > 0 ? n - 1 : size + n;
      if (n === 0 || i < 0 || i >= size) throw new Error('#VALUE!');
      out.push(i);
    }
  }
  return out;
}

/**
 * Remove one level of nesting: every element that is an array is laid out
 * in place, as a block. Rows and columns of blocks are padded to a common size.
 */
function flattenOnce(arr: RangeValue, pad: unknown): RangeValue {
  const rowHeights = new Array<number>(arr.rows).fill(1);
  const colWidths = new Array<number>(arr.cols).fill(1);
  for (let r = 0; r < arr.rows; r++) {
    for (let c = 0; c < arr.cols; c++) {
      const v = arr.get(r, c);
      if (v instanceof RangeValue) {
        rowHeights[r] = Math.max(rowHeights[r], v.rows);
        colWidths[c] = Math.max(colWidths[c], v.cols);
      }
    }
  }
  const rowStart: number[] = [];
  const colStart: number[] = [];
  let rows = 0;
  let cols = 0;
  for (const h of rowHeights) {
    rowStart.push(rows);
    rows += h;
  }
  for (const w of colWidths) {
    colStart.push(cols);
    cols += w;
  }
  checkArraySize(rows, cols);
  const values = new Array<unknown>(rows * cols).fill(pad);
  for (let r = 0; r < arr.rows; r++) {
    for (let c = 0; c < arr.cols; c++) {
      const v = arr.get(r, c);
      const block = v instanceof RangeValue ? v : new RangeValue([v], 1, 1);
      for (let br = 0; br < block.rows; br++) {
        for (let bc = 0; bc < block.cols; bc++) {
          values[(rowStart[r] + br) * cols + colStart[c] + bc] = block.get(br, bc);
        }
      }
    }
  }
  return new RangeValue(values, rows, cols);
}

/** Stack arrays below (or beside) each other, padding with #N/A. */
function stack(arrays: unknown[], vertical: boolean): RangeValue {
  const parts = arrays.map(asArray);
  if (parts.length === 0) throw new Error('#VALUE!');
  if (!vertical) return transpose(stack(parts.map(transpose), true));
  const cols = Math.max(...parts.map((p) => p.cols));
  checkArraySize(parts.reduce((sum, p) => sum + p.rows, 0), cols);
  const values: unknown[] = [];
  let rows = 0;
  for (const p of parts) {
    for (let r = 0; r < p.rows; r++) {
      for (let c = 0; c < cols; c++) values.push(c < p.cols ? p.get(r, c) : '#N/A');
    }
    rows += p.rows;
  }
  return new RangeValue(values, rows, cols);
}

/** TAKE / DROP along one axis. `count` is rows/columns from the start (positive) or the end (negative). */
function takeIndices(size: number, count: number | undefined, drop: boolean): number[] {
  const all = Array.from({ length: size }, (_, i) => i);
  if (count === undefined) return all;
  if (drop) {
    const kept = count >= 0 ? all.slice(count) : all.slice(0, Math.max(0, size + count));
    if (kept.length === 0) throw new Error('#CALC!');
    return kept;
  }
  if (count === 0) throw new Error('#CALC!');
  return count > 0 ? all.slice(0, count) : all.slice(Math.max(0, size + count));
}

/** Before looking for one text in another: at worst every character of one is compared with every one of the other. */
export function tickSearch(text: string, wanted: string): void {
  tick(text.length / CHARS_PER_STEP + (text.length * wanted.length) / 1000);
}

/** Split text at any of the delimiters. */
function splitText(text: string, delimiters: string[], ignoreCase: boolean): string[] {
  const delims = delimiters.filter((d) => d !== '');
  if (delims.length === 0) return [text];
  const out: string[] = [];
  const hay = ignoreCase ? foldText(text) : text;
  const needles = ignoreCase ? delims.map(foldText) : delims;
  let start = 0;
  let i = 0;
  while (i < text.length) {
    tick(needles.length);
    const hit = needles.find((d) => hay.startsWith(d, i));
    if (hit !== undefined) {
      out.push(text.slice(start, i));
      i += hit.length;
      start = i;
    } else {
      i++;
    }
  }
  out.push(text.slice(start));
  return out;
}

/** A text that reads as a number, date or time, as VALUE takes it; null for any other. */
function valueOfText(text: string): number | null {
  const str = text.trim();
  if (str === '') return null;
  try {
    return parseNumberText(str);
  } catch {
    // Not a number: a date or time text reads as its serial number
    const parsed = parseDateText(str);
    return parsed ? (parsed.date ?? 0) + (parsed.time ?? 0) : null;
  }
}

/**
 * TEXT: a value shown with a number format code, written and shown in the
 * calculation's locale (Turkish `#.##0,00`, `gg.aa.yyyy`). A code that can't
 * be read gives the plain number.
 */
function textWithFormat(value: unknown, format: unknown): string {
  // A logical value is text to a format, as in Excel
  if (typeof value === 'boolean') value = value ? 'TRUE' : 'FALSE';
  const number = typeof value === 'string' ? valueOfText(value) : Number(value);
  const conventions = calcConventions();
  const locale = conventions.canonical ? undefined : conventions.locale;
  const code = String(format ?? '');
  tick(code.length);
  const stored = locale ? canonicalizeFormatCode(code, locale) : { code, problem: null };
  const parsed = stored.problem ? null : parseFormatCode(stored.code);
  if (number === null || Number.isNaN(number)) return parsed ? renderText(String(value), parsed).text : String(value);
  if (!parsed) return locale ? localNumberText(String(number), locale) : String(number);
  const shown = renderNumber(number, parsed, locale);
  // A negative or too late date: #### in a cell, an error here
  if (shown.unshowable) throw new Error('#VALUE!');
  return shown.text;
}

export function registerPureBuiltins(reg: Registrar, now: () => number = localNowSerial): void {
  const { def, agg } = reg;
  registerMathBuiltins(reg);
  registerStatsBuiltins(reg);
  registerDistributionsBuiltins(reg);
  registerTextBuiltins(reg);
  registerDatetimeBuiltins(reg);
  registerFinancialBuiltins(reg);
  registerLogicalInfoBuiltins(reg);

  // ─── Aggregates ─────────────────────────────────────

  // PERCENTOF(data_subset, data_all): one sum as a share of another
  def('PERCENTOF', 'aa', (_ctx, subset, whole) => {
    const sum = (v: unknown): number => {
      let total = 0;
      for (const x of flattenDeep(asArray(v))) {
        if (isErrorCode(x)) throw new Error(x);
        if (typeof x === 'number') total += x;
      }
      return total;
    };
    const all = sum(whole);
    if (all === 0) throw new Error('#DIV/0!');
    return sum(subset) / all;
  }, { arity: [2, 2] });

  agg('SUM', (args) => args.reduce((sum: number, v) => sum + (looseNumber(v) || 0), 0), { propagate: true });

  agg(
    'AVERAGE',
    (args) => {
      const nums = args.filter((v) => typeof v === 'number' || !isNaN(looseNumber(v)));
      if (nums.length === 0) throw new Error('#DIV/0!');
      const sum = nums.reduce((s: number, v) => s + looseNumber(v), 0);
      return sum / nums.length;
    },
    { propagate: true }
  );

  const extreme = (pick: (a: number, b: number) => number) => (args: unknown[]) => {
    let result: number | undefined;
    for (const v of args) {
      const n = looseNumber(v);
      if (!isNaN(n)) result = result === undefined ? n : pick(result, n);
    }
    return result ?? 0;
  };
  agg('MIN', extreme(Math.min), { propagate: true });
  agg('MAX', extreme(Math.max), { propagate: true });

  agg('COUNT', (args) =>
    args.filter((v) => typeof v === 'number' || (!isNaN(looseNumber(v)) && String(v).trim() !== '')).length
  );

  agg('COUNTA', (args) => args.filter((v) => v !== '' && v !== null && v !== undefined).length, { allValues: true });

  agg('CONCAT', (args) => args.map(toText).join(''), { propagate: true, allValues: true });

  agg(
    'PRODUCT',
    (args) => {
      const nums = numericArgs(args);
      return nums.length ? nums.reduce((p, n) => p * n, 1) : 0;
    },
    { propagate: true }
  );

  agg(
    'MEDIAN',
    (args) => {
      const nums = ascending(numericArgs(args));
      if (nums.length === 0) throw new Error('#NUM!');
      const mid = Math.floor(nums.length / 2);
      return nums.length % 2 ? nums[mid] : (nums[mid - 1] + nums[mid]) / 2;
    },
    { propagate: true }
  );

  // Sample (n - 1) and population (n) variance / standard deviation.
  // Text and booleans in ranges are ignored, as in Excel.
  const variance = (args: unknown[], sample: boolean): number => {
    const nums = numericArgs(args);
    const n = nums.length;
    if (n < (sample ? 2 : 1)) throw new Error('#DIV/0!');
    const mean = nums.reduce((a, b) => a + b, 0) / n;
    const ss = nums.reduce((a, b) => a + (b - mean) ** 2, 0);
    return ss / (sample ? n - 1 : n);
  };
  for (const name of ['VAR', 'VAR.S']) agg(name, (args) => variance(args, true), { propagate: true });
  agg('VAR.P', (args) => variance(args, false), { propagate: true });
  for (const name of ['STDEV', 'STDEV.S']) agg(name, (args) => Math.sqrt(variance(args, true)), { propagate: true });
  agg('STDEV.P', (args) => Math.sqrt(variance(args, false)), { propagate: true });

  // NPV: discounted values starting one period from now; text and blanks skipped.
  def('NPV', 'nb', (_ctx, rate, ...args) => {
    const r = toNumber(rate);
    if (r === -1) throw new Error('#DIV/0!');
    const values = args.flatMap((arg) => flattenDeep(arg)).filter((v) => v !== undefined);
    const error = values.find(isErrorCode);
    if (error !== undefined) throw new Error(error);
    const nums = numericArgs(values);
    if (nums.length === 0) throw new Error('#VALUE!');
    return nums.reduce((sum, v, i) => sum + v / Math.pow(1 + r, i + 1), 0);
  });

  // ─── Basic ──────────────────────────────────────────

  def('ABS', 'n', (_ctx, val) => Math.abs(looseNumber(val)));

  def('ROUND', 'n', (_ctx, val, digits) => {
    const d = looseNumber(digits) || 0;
    const n = looseNumber(val);
    const factor = Math.pow(10, d);
    // Neutralise IEEE 754 drift (e.g. 1.005*100 → 100.4999… → 100.5)
    // then round half away from zero (Excel convention).
    const shifted = parseFloat((Math.abs(n) * factor).toPrecision(15));
    return (Math.sign(n) * Math.round(shifted)) / factor;
  });

  // In the calculation locale's casing: UPPER("istanbul") is İSTANBUL in Turkish
  def('UPPER', 't', (_ctx, val) => calcConventions().upper(toText(val)));
  def('LOWER', 't', (_ctx, val) => calcConventions().lower(toText(val)));
  def('LEN', 't', (_ctx, val) => toText(val).length);
  def('TRIM', 't', (_ctx, val) => toText(val).trim().replace(/ +/g, ' '));

  // ─── Logic ──────────────────────────────────────────

  const everyValue = (args: unknown[], test: (v: unknown) => boolean): void => {
    for (const arg of args) {
      if (arg instanceof RangeValue) {
        for (const v of flattenDeep(arg)) {
          if (v !== undefined && test(v)) return;
        }
      } else if (test(arg)) {
        return;
      }
    }
  };

  def('AND', 'a', (_ctx, ...args) => {
    let result = true;
    everyValue(args, (v) => {
      if (isErrorCode(v)) throw new Error(v);
      if (!v) result = false;
      return !result;
    });
    return result;
  });

  def('OR', 'a', (_ctx, ...args) => {
    let result = false;
    everyValue(args, (v) => {
      if (isErrorCode(v)) throw new Error(v);
      if (v) result = true;
      return result;
    });
    return result;
  });

  def('NOT', 'n', (_ctx, val) => !val);
  def('TRUE', 'n', () => true, { arity: [0, 0] });
  def('FALSE', 'n', () => false, { arity: [0, 0] });
  def('NA', 'n', () => {
    throw new Error('#N/A');
  }, { arity: [0, 0] });

  // ─── Conditional aggregation ────────────────────────

  def('SUMIF', 'ana', (_ctx, range, criteria, sumRange?) => {
    const criteriaStr = criterionText(criteria);
    const rangeArr = toValueList(range);
    // The sum range lines up with the range cell by cell from its top-left corner (a smaller one reads as blank here)
    const sumArr = alignedTo(range, sumRange);

    let total = 0;
    for (const i of matching(rangeArr, criteriaStr)) {
      const v = sumArr[i];
      // An error in a summed cell is the result; text (even numeric-looking) and logicals are skipped
      if (isErrorCode(v)) throw new Error(v);
      if (typeof v === 'number') total += v;
    }
    return total;
  });

  def('COUNTIF', 'an', (_ctx, range, criteria) => {
    return matching(toValueList(range), criterionText(criteria)).length;
  });

  def('AVERAGEIF', 'ana', (_ctx, range, criteria, avgRange?) => {
    const criteriaStr = criterionText(criteria);
    const rangeArr = toValueList(range);
    const avgArr = alignedTo(range, avgRange);

    let total = 0;
    let count = 0;
    for (const i of matching(rangeArr, criteriaStr)) {
      const v = avgArr[i];
      if (isErrorCode(v)) throw new Error(v);
      if (typeof v === 'number') {
        total += v;
        count++;
      }
    }
    if (count === 0) throw new Error('#DIV/0!');
    return total / count;
  });

  def('SUMIFS', 'a|an', (_ctx, sumRange, ...pairs) => {
    const sumValues = toValueList(sumRange);
    let total = 0;
    for (const i of matchAllCriteria(pairs, sumRange)) {
      // An error in a summed cell is the result (Excel), not a silent 0
      const v = sumValues[i];
      if (isErrorCode(v)) throw new Error(v);
      // Text (even numeric-looking) and booleans in the sum range are skipped
      if (typeof v === 'number') total += v;
    }
    return total;
  });

  def('COUNTIFS', '|an', (_ctx, ...pairs) => {
    if (pairs.length === 0) throw new Error('#VALUE!');
    return matchAllCriteria(pairs, pairs[0]).length;
  });

  def('AVERAGEIFS', 'a|an', (_ctx, avgRange, ...pairs) => {
    const avgValues = toValueList(avgRange);
    let total = 0;
    let count = 0;
    for (const i of matchAllCriteria(pairs, avgRange)) {
      const v = avgValues[i];
      if (isErrorCode(v)) throw new Error(v);
      if (typeof v === 'number') {
        total += v;
        count++;
      }
    }
    if (count === 0) throw new Error('#DIV/0!');
    return total / count;
  });

  // ─── Lookup ─────────────────────────────────────────

  def('XLOOKUP', 'vaaxnn', (_ctx, lookupValue, lookupRange, returnRange, ifNotFound?, matchMode?, searchMode?) => {
    if (isErrorCode(lookupValue)) throw new Error(lookupValue);
    // a blank lookup value stays blank: it matches blank entries only, never 0
    if (!(lookupRange instanceof RangeValue) || !(returnRange instanceof RangeValue)) {
      throw new Error('#VALUE!');
    }
    const vertical = lookupRange.cols === 1;
    if (!vertical && lookupRange.rows !== 1) throw new Error('#VALUE!');
    const keys = lookupRange.values;
    if ((vertical ? returnRange.rows : returnRange.cols) !== keys.length) {
      throw new Error('#VALUE!');
    }

    // 0 = exact, -1 = exact or next smaller, 1 = exact or next larger.
    // 2 = exact with wildcards.
    const mode = matchMode === undefined ? 0 : Math.trunc(looseNumber(matchMode));
    if (mode !== 0 && mode !== -1 && mode !== 1 && mode !== 2) throw new Error('#VALUE!');
    // 1 / 2 = first to last, -1 / -2 = last to first (binary search modes
    // give the same answer on sorted data, so they search linearly).
    const search = searchMode === undefined ? 1 : Math.trunc(looseNumber(searchMode));
    if (![1, -1, 2, -2].includes(search)) throw new Error('#VALUE!');

    let best = -1;
    for (let step = 0; step < keys.length; step++) {
      tick();
      const i = search < 0 ? keys.length - 1 - step : step;
      const key = keys[i];
      if (lookupValue === undefined) {
        if (key === undefined) {
          best = i;
          break;
        }
        // No blank entry: "exact or next smaller" falls back to the largest number (a blank sorts last)
        if (mode === -1 && typeof key === 'number' && (best === -1 || key > (keys[best] as number))) best = i;
        continue;
      }
      if (mode === 2) {
        if (looseEquals(key, lookupValue)) {
          best = i;
          break;
        }
        continue;
      }
      // lookupCompare orders numbers and text only; booleans match exactly
      if (typeof lookupValue === 'boolean' || typeof key === 'boolean') {
        if (key === lookupValue) {
          best = i;
          break;
        }
        continue;
      }
      const cmp = lookupCompare(key, lookupValue);
      if (isNaN(cmp)) continue;
      if (cmp === 0) {
        best = i;
        break;
      }
      const closer =
        best === -1 ||
        (mode === -1 ? lookupCompare(keys[i], keys[best]) > 0 : lookupCompare(keys[i], keys[best]) < 0);
      if (((mode === -1 && cmp < 0) || (mode === 1 && cmp > 0)) && closer) {
        best = i;
      }
    }

    if (best === -1) {
      if (ifNotFound instanceof ArgumentError) throw new Error(ifNotFound.code);
      if (ifNotFound !== undefined) return ifNotFound;
      throw new Error('#N/A');
    }
    // A return range with several columns (rows) gives the whole matching row (column)
    if (vertical) {
      return returnRange.cols === 1 ? returnRange.get(best, 0) : RangeValue.row(returnRange.getRow(best));
    }
    return returnRange.rows === 1 ? returnRange.get(0, best) : RangeValue.column(returnRange.getCol(best));
  });

  def('VLOOKUP', 'vann', (_ctx, lookupValue, tableRange, colIndex, exactMatch?) => {
    if (isErrorCode(lookupValue)) throw new Error(lookupValue);
    if (lookupValue === undefined) lookupValue = 0; // the classic lookups read a blank lookup value as 0
    if (!(tableRange instanceof RangeValue)) {
      throw new Error('#VALUE!');
    }
    const colIdx = Math.trunc(looseNumber(colIndex));
    if (colIdx < 1) throw new Error('#VALUE!');
    const tooFar = colIdx > tableRange.cols; // #REF!, but only once a match is found
    // Excel convention: omitted or TRUE/1 = approximate match, FALSE/0 = exact match
    const isExact = exactMatch === false || exactMatch === 0;

    const firstCol = tableRange.getCol(0);
    tick(firstCol.length / 8);
    if (isExact) {
      for (let r = 0; r < firstCol.length; r++) {
        tick();
        if (looseEquals(firstCol[r], lookupValue)) {
          if (tooFar) throw new Error('#REF!');
          return tableRange.get(r, colIdx - 1);
        }
      }
    } else {
      // Approximate match: largest value <= lookupValue (data assumed sorted ascending)
      const r = approximateMatch(firstCol, lookupValue);
      if (r !== -1) {
        if (tooFar) throw new Error('#REF!');
        return tableRange.get(r, colIdx - 1);
      }
    }
    throw new Error('#N/A');
  });

  def('HLOOKUP', 'vann', (_ctx, lookupValue, tableRange, rowIndex, exactMatch?) => {
    if (isErrorCode(lookupValue)) throw new Error(lookupValue);
    if (lookupValue === undefined) lookupValue = 0; // the classic lookups read a blank lookup value as 0
    if (!(tableRange instanceof RangeValue)) {
      throw new Error('#VALUE!');
    }
    const rowIdx = Math.trunc(looseNumber(rowIndex));
    if (rowIdx < 1) throw new Error('#VALUE!');
    const tooFar = rowIdx > tableRange.rows; // #REF!, but only once a match is found
    const isExact = exactMatch === false || exactMatch === 0;

    const firstRow = tableRange.getRow(0);
    if (isExact) {
      for (let c = 0; c < firstRow.length; c++) {
        tick();
        if (looseEquals(firstRow[c], lookupValue)) {
          if (tooFar) throw new Error('#REF!');
          return tableRange.get(rowIdx - 1, c);
        }
      }
    } else {
      const c = approximateMatch(firstRow, lookupValue);
      if (c !== -1) {
        if (tooFar) throw new Error('#REF!');
        return tableRange.get(rowIdx - 1, c);
      }
    }
    throw new Error('#N/A');
  });

  def('MATCH', 'van', (_ctx, lookupValue, rangeArg, matchType?) => {
    if (isErrorCode(lookupValue)) throw new Error(lookupValue);
    if (lookupValue === undefined) lookupValue = 0; // the classic lookups read a blank lookup value as 0
    let arr: unknown[];
    if (rangeArg instanceof RangeValue) {
      arr = rangeArg.values;
    } else if (Array.isArray(rangeArg)) {
      arr = rangeArg;
    } else {
      throw new Error('#VALUE!');
    }

    const mt = matchType !== undefined ? looseNumber(matchType) : 1;

    if (mt === 0) {
      for (let i = 0; i < arr.length; i++) {
        tick();
        if (looseEquals(arr[i], lookupValue)) return i + 1;
      }
      throw new Error('#N/A');
    } else if (mt === 1) {
      // Largest value <= lookupValue (data assumed sorted ascending)
      const match = approximateMatch(arr, lookupValue);
      if (match === -1) throw new Error('#N/A');
      return match + 1;
    } else {
      // mt === -1: Smallest value >= lookupValue (data assumed sorted descending)
      let lastMatch = -1;
      tick(arr.length);
      for (let i = 0; i < arr.length; i++) {
        if (lookupCompare(arr[i], lookupValue) >= 0) {
          lastMatch = i;
        }
      }
      if (lastMatch === -1) throw new Error('#N/A');
      return lastMatch + 1;
    }
  });

  def('XMATCH', 'vann', (_ctx, lookupValue, lookupArray, matchMode?, searchMode?) => {
    if (isErrorCode(lookupValue)) throw new Error(lookupValue);
    // a blank lookup value stays blank: it matches blank entries only, never 0
    const keys = flattenDeep(lookupArray);
    tick(keys.length / 4);
    const mode = intArg(matchMode, 0);
    if (mode !== 0 && mode !== -1 && mode !== 1 && mode !== 2) throw new Error('#VALUE!');
    const search = intArg(searchMode, 1);
    if (![1, -1, 2, -2].includes(search)) throw new Error('#VALUE!');
    let best = -1;
    for (let step = 0; step < keys.length; step++) {
      tick();
      const i = search < 0 ? keys.length - 1 - step : step;
      const key = keys[i];
      if (lookupValue === undefined) {
        if (key === undefined) return i + 1;
        if (mode === -1 && typeof key === 'number' && (best === -1 || key > (keys[best] as number))) best = i;
        continue;
      }
      if (mode === 2) {
        if (looseEquals(key, lookupValue)) return i + 1;
        continue;
      }
      if (typeof lookupValue === 'boolean' || typeof key === 'boolean') {
        if (key === lookupValue) return i + 1;
        continue;
      }
      const cmp = lookupCompare(key, lookupValue);
      if (isNaN(cmp)) continue;
      if (cmp === 0) return i + 1;
      const closer =
        best === -1 ||
        (mode === -1 ? lookupCompare(keys[i], keys[best]) > 0 : lookupCompare(keys[i], keys[best]) < 0);
      if (((mode === -1 && cmp < 0) || (mode === 1 && cmp > 0)) && closer) best = i;
    }
    if (best === -1) throw new Error('#N/A');
    return best + 1;
  });

  // ─── Math ───────────────────────────────────────────

  def('MOD', 'n', (_ctx, num, divisor) => {
    const n = looseNumber(num);
    const d = looseNumber(divisor);
    if (d === 0) throw new Error('#DIV/0!');
    // Excel MOD: n - d * FLOOR(n/d). Result sign follows the divisor,
    // unlike JavaScript's % which follows the dividend.
    return n - d * Math.floor(n / d);
  });

  def('POWER', 'n', (_ctx, base, exp) => power(looseNumber(base), looseNumber(exp)));

  def('CEILING', 'n', (_ctx, num, significance?) => {
    const n = looseNumber(num);
    const sig = significance !== undefined ? looseNumber(significance) : 1;
    if (sig === 0) return 0;
    // Round the quotient to 10 significant digits to neutralise IEEE 754
    // drift (e.g. 0.07/0.01 → 7.000000000000001 → 7) before ceiling.
    const q = parseFloat((n / sig).toPrecision(10));
    return Math.ceil(q) * sig;
  });

  def('FLOOR', 'n', (_ctx, num, significance?) => {
    const n = looseNumber(num);
    const sig = significance !== undefined ? looseNumber(significance) : 1;
    if (sig === 0) return 0;
    const q = parseFloat((n / sig).toPrecision(10));
    return Math.floor(q) * sig;
  });

  // Omitted precision is 0; anything non-numeric is #VALUE! (not a silent 0)
  const precision = (digits: unknown) => (digits === undefined ? 0 : Math.trunc(toNumber(digits)));

  def('ROUNDUP', 'n', (_ctx, val, digits) => roundMagnitude(toNumber(val), precision(digits), Math.ceil));
  def('ROUNDDOWN', 'n', (_ctx, val, digits) => roundMagnitude(toNumber(val), precision(digits), Math.floor));
  def('INT', 'n', (_ctx, val) => Math.floor(toNumber(val)));

  def('SQRT', 'n', (_ctx, val) => {
    const n = toNumber(val);
    if (n < 0) throw new Error('#NUM!');
    return Math.sqrt(n);
  });

  // SUMPRODUCT: equal-shaped arrays multiplied element-wise; non-numbers are 0.
  def('SUMPRODUCT', 'a', (_ctx, ...arrays) => {
    if (arrays.length === 0) throw new Error('#VALUE!');
    const [rows, cols] = rangeShape(arrays[0]);
    const lists = arrays.map((a) => {
      const [r, c] = rangeShape(a);
      if (r !== rows || c !== cols) throw new Error('#VALUE!');
      return toValueList(a);
    });
    let total = 0;
    for (let i = 0; i < rows * cols; i++) {
      let product = 1;
      for (const list of lists) {
        const v = list[i];
        if (isErrorCode(v)) throw new Error(v);
        product *= typeof v === 'number' ? v : 0;
      }
      total += product;
    }
    return total;
  });

  // ─── Financial ──────────────────────────────────────
  // Excel's sign convention: money paid out is negative, received positive.
  // type 1 means payments at the start of each period, 0 (default) at the end.

  const finArgs = (rate: unknown, nper: unknown, type: unknown) => {
    const r = toNumber(rate);
    const n = toNumber(nper);
    const t = type === undefined ? 0 : toNumber(type) ? 1 : 0;
    return { r, n, t };
  };

  def('PMT', 'n', (_ctx, rate, nper, pv, fv?, type?) => {
    const { r, n, t } = finArgs(rate, nper, type);
    const p = toNumber(pv);
    const f = fv === undefined ? 0 : toNumber(fv);
    if (n === 0) throw new Error('#NUM!');
    if (r === 0) return -(p + f) / n;
    const g = Math.pow(1 + r, n);
    return -(r * (p * g + f)) / ((1 + r * t) * (g - 1));
  });

  def('FV', 'n', (_ctx, rate, nper, pmt, pv?, type?) => {
    const { r, n, t } = finArgs(rate, nper, type);
    const m = toNumber(pmt);
    const p = pv === undefined ? 0 : toNumber(pv);
    if (r === 0) return -(p + m * n);
    const g = Math.pow(1 + r, n);
    return -(p * g + (m * (1 + r * t) * (g - 1)) / r);
  });

  def('PV', 'n', (_ctx, rate, nper, pmt, fv?, type?) => {
    const { r, n, t } = finArgs(rate, nper, type);
    const m = toNumber(pmt);
    const f = fv === undefined ? 0 : toNumber(fv);
    if (r === 0) return -(f + m * n);
    const g = Math.pow(1 + r, n);
    return -(f + (m * (1 + r * t) * (g - 1)) / r) / g;
  });

  // ─── Information ────────────────────────────────────
  // Errors arrive as their code, empty cells as undefined.

  const info = (name: string, test: (v: unknown) => boolean) => def(name, 'v', (_ctx, v) => test(v), { arity: [1, 1] });
  info('ISBLANK', (v) => v === undefined);
  info('ISNUMBER', (v) => typeof v === 'number');
  info('ISLOGICAL', (v) => typeof v === 'boolean');
  info('ISTEXT', (v) => typeof v === 'string' && !isErrorCode(v));
  info('ISERROR', (v) => isErrorCode(v));
  info('ISERR', (v) => isErrorCode(v) && v !== '#N/A');
  info('ISNA', (v) => v === '#N/A');

  // ─── Text ───────────────────────────────────────────

  def('TEXTJOIN', 'tnb', (_ctx, delimiter, ignoreEmpty, ...texts) => {
    const parts: string[] = [];
    const delim = toText(delimiter);
    let size = 0;
    const add = (text: string) => {
      size += text.length + (parts.length > 0 ? delim.length : 0);
      if (size > 32767) throw new Error('#VALUE!'); // Excel's cell text limit, checked before building the text
      parts.push(text);
    };
    for (const arg of texts) {
      for (const v of flattenDeep(arg)) {
        if (isErrorCode(v)) throw new Error(v);
        if (v === undefined || v === '') {
          if (!ignoreEmpty) add('');
        } else {
          add(toText(v));
        }
      }
    }
    return parts.join(delim);
  });

  def('LEFT', 'tn', (_ctx, text, n?) => {
    const count = n !== undefined ? Number(n) : 1;
    if (!(count >= 0)) throw new Error('#VALUE!');
    return toText(text).substring(0, count);
  });

  def('RIGHT', 'tn', (_ctx, text, n?) => {
    const s = toText(text);
    const count = n !== undefined ? Math.trunc(Number(n)) : 1;
    if (!(count >= 0)) throw new Error('#VALUE!');
    return count === 0 ? '' : s.substring(s.length - count);
  });

  def('MID', 'tn', (_ctx, text, start, n) => {
    const s = toText(text);
    const startNum = looseNumber(start);
    const count = Number(n);
    if (!(startNum >= 1) || !(count >= 0)) throw new Error('#VALUE!');
    return s.substring(startNum - 1, startNum - 1 + count);
  });

  def('SUBSTITUTE', 'tttn', (_ctx, text, oldStr, newStr, instance?) => {
    const s = toText(text);
    const old = toText(oldStr);
    const replacement = toText(newStr);

    // Excel: empty search string → return text unchanged
    if (old === '') return s;
    tickSearch(s, old);

    if (instance !== undefined) {
      const nth = Math.trunc(looseNumber(instance));
      if (!(nth >= 1)) throw new Error('#VALUE!');
      let count = 0;
      let searchFrom = 0;
      while (searchFrom < s.length) {
        tick(old.length / CHARS_PER_STEP);
        const idx = s.indexOf(old, searchFrom);
        if (idx === -1) break;
        count++;
        if (count === nth) {
          return s.substring(0, idx) + replacement + s.substring(idx + old.length);
        }
        searchFrom = idx + 1;
      }
      return s; // nth occurrence not found, return unchanged
    }

    return s.split(old).join(replacement);
  });

  def('FIND', 'ttn', (_ctx, search, text, start?) => {
    const s = toText(text);
    const searchStr = toText(search);
    const startNum = start !== undefined ? looseNumber(start) : 1;
    if (!(startNum >= 1) || startNum - 1 > s.length) throw new Error('#VALUE!');
    tickSearch(s, searchStr);
    const idx = s.indexOf(searchStr, startNum - 1);
    if (idx === -1) throw new Error('#VALUE!');
    return idx + 1; // 1-indexed
  });

  def('TEXT', 'nt', (_ctx, value, format) => textWithFormat(value, format));

  def('VALUE', 'n', (_ctx, text) => {
    if (typeof text === 'number') return text;
    const number = typeof text === 'boolean' ? null : valueOfText(String(text));
    if (number === null) throw new Error('#VALUE!');
    return number;
  });

  /**
   * TEXTSPLIT(text, col_delimiter, [row_delimiter], [ignore_empty], [match_mode], [pad_with]).
   * Given a range of texts, every text gets its own array (one array per cell).
   */
  def('TEXTSPLIT', 'taannv', (_ctx, text, colDelim, rowDelim?, ignoreEmpty?, matchMode?, padWith?) => {
    const delims = (arg: unknown): string[] =>
      arg === undefined ? [] : flattenDeep(arg).filter((d) => d !== undefined).map(toText);
    const colDelims = delims(colDelim);
    const rowDelims = delims(rowDelim);
    if (colDelims.length === 0 && rowDelims.length === 0) throw new Error('#VALUE!');
    const ignoreCase = matchMode !== undefined && toNumber(matchMode) === 1;
    const skipEmpty = ignoreEmpty !== undefined && toBoolean(ignoreEmpty);
    const keep = (parts: string[]) => (skipEmpty ? parts.filter((p) => p !== '') : parts);

    const lines = keep(splitText(toText(text), rowDelims, ignoreCase)).map((line) =>
      keep(splitText(line, colDelims, ignoreCase))
    );
    const rows = lines.filter((l) => l.length > 0 || !skipEmpty);
    if (rows.length === 0) throw new Error('#CALC!');
    const cols = Math.max(1, ...rows.map((l) => l.length));
    checkArraySize(rows.length, cols);
    const pad = padWith === undefined ? '#N/A' : padWith;
    const values: unknown[] = [];
    for (const line of rows) {
      for (let c = 0; c < cols; c++) values.push(c < line.length ? line[c] : pad);
    }
    return new RangeValue(values, rows.length, cols);
  });

  // ─── Date ───────────────────────────────────────────

  def('DATE', 'n', (_ctx, year, month, day) => {
    // Excel serial number: days since 1899-12-30
    let y = looseNumber(year);
    const m = looseNumber(month);
    const d = looseNumber(day);
    // Excel two-digit year windowing: 0-29 → 2000+, 30-99 → 1900+
    if (y >= 0 && y <= 29) y += 2000;
    else if (y >= 30 && y <= 99) y += 1900;
    // Use setFullYear to bypass JS Date's own 0-99 → 1900+ mapping
    const date = new Date(0);
    date.setFullYear(y, m - 1, d);
    date.setHours(0, 0, 0, 0);
    const epoch = new Date(0);
    epoch.setFullYear(1899, 11, 30);
    epoch.setHours(0, 0, 0, 0);
    const diff = date.getTime() - epoch.getTime();
    return Math.round(diff / (1000 * 60 * 60 * 24));
  });

  def('NOW', 'n', () => now(), { volatile: true });

  def('TODAY', 'n', () => Math.floor(now()), { volatile: true });

  def('YEAR', 'n', (_ctx, serial) => serialArg(serial).getUTCFullYear());
  def('MONTH', 'n', (_ctx, serial) => serialArg(serial).getUTCMonth() + 1);
  def('DAY', 'n', (_ctx, serial) => serialArg(serial).getUTCDate());

  // EDATE: same day n months later, clamped to the end of a shorter month.
  def('EDATE', 'n', (_ctx, start, months) => {
    const d = serialArg(start);
    const m = d.getUTCMonth() + Math.trunc(toNumber(months));
    const lastDay = new Date(Date.UTC(d.getUTCFullYear(), m + 1, 0)).getUTCDate();
    const serial = dateToSerial(d.getUTCFullYear(), m, Math.min(d.getUTCDate(), lastDay));
    if (serial < 0) throw new Error('#NUM!');
    return serial;
  });

  // EOMONTH: last day of the month n months later.
  def('EOMONTH', 'n', (_ctx, start, months) => {
    const d = serialArg(start);
    const serial = dateToSerial(d.getUTCFullYear(), d.getUTCMonth() + Math.trunc(toNumber(months)) + 1, 0);
    if (serial < 0) throw new Error('#NUM!');
    return serial;
  });

  def('WEEKDAY', 'n', (_ctx, serial, returnType?) => {
    const day = serialArg(serial).getUTCDay(); // 0 = Sunday
    const type = returnType === undefined ? 1 : Math.trunc(looseNumber(returnType));
    switch (type) {
      case 1: return day + 1;             // Sunday = 1 … Saturday = 7
      case 2: return ((day + 6) % 7) + 1; // Monday = 1 … Sunday = 7
      case 3: return (day + 6) % 7;       // Monday = 0 … Sunday = 6
      default: throw new Error('#NUM!');
    }
  });

  // ─── Dynamic arrays ─────────────────────────────────

  def('SEQUENCE', 'n', (_ctx, rows, cols?, start?, step?) => {
    const r = intArg(rows);
    const c = intArg(cols, 1);
    if (r < 1 || c < 1) throw new Error('#CALC!');
    checkArraySize(r, c);
    const first = start === undefined ? 1 : toNumber(start);
    const by = step === undefined ? 1 : toNumber(step);
    const values = new Array<unknown>(r * c);
    for (let i = 0; i < values.length; i++) values[i] = first + i * by;
    return new RangeValue(values, r, c);
  });

  def('TRANSPOSE', 'a', (_ctx, array) => transpose(asArray(array)));

  def('FILTER', 'aax', (_ctx, array, include, ifEmpty?) => {
    const arr = asArray(array);
    const inc = asArray(include);
    const byRow = inc.cols === 1 && inc.rows === arr.rows;
    const byCol = !byRow && inc.rows === 1 && inc.cols === arr.cols;
    if (!byRow && !byCol) throw new Error('#VALUE!');
    const kept: number[] = [];
    inc.values.forEach((v, i) => {
      if (isErrorCode(v)) throw new Error(v);
      if (toBoolean(v)) kept.push(i);
    });
    if (kept.length === 0) {
      if (ifEmpty instanceof ArgumentError) throw new Error(ifEmpty.code);
      if (ifEmpty !== undefined) return ifEmpty;
      throw new Error('#CALC!');
    }
    return byRow ? pickRows(arr, kept) : pickCols(arr, kept);
  });

  def('SORT', 'annn', (_ctx, array, sortIndex?, sortOrder?, byCol?) => {
    const columns = byCol !== undefined && toBoolean(byCol);
    const arr = columns ? transpose(asArray(array)) : asArray(array);
    const index = intArg(sortIndex, 1) - 1;
    if (index < 0 || index >= arr.cols) throw new Error('#VALUE!');
    const direction = intArg(sortOrder, 1);
    if (direction !== 1 && direction !== -1) throw new Error('#VALUE!');
    const order = Array.from({ length: arr.rows }, (_, i) => i);
    order.sort((a, b) => compareForSort(arr.get(a, index), arr.get(b, index), direction) || a - b);
    const sorted = pickRows(arr, order);
    return columns ? transpose(sorted) : sorted;
  });

  def('SORTBY', 'a|an', (_ctx, array, ...keys) => {
    const arr = asArray(array);
    if (keys.length === 0) throw new Error('#VALUE!');
    const specs: Array<{ values: unknown[]; direction: number }> = [];
    let byRow = true;
    for (let i = 0; i < keys.length; i += 2) {
      const by = asArray(keys[i]);
      const direction = intArg(keys[i + 1], 1);
      if (direction !== 1 && direction !== -1) throw new Error('#VALUE!');
      // A column of keys orders the rows; a row of keys orders the columns
      if (i === 0) byRow = by.cols === 1 && by.rows === arr.rows;
      if (byRow ? by.cols !== 1 || by.rows !== arr.rows : by.rows !== 1 || by.cols !== arr.cols) {
        throw new Error('#VALUE!');
      }
      specs.push({ values: by.values, direction });
    }
    const size = byRow ? arr.rows : arr.cols;
    const order = Array.from({ length: size }, (_, i) => i);
    order.sort((a, b) => {
      for (const s of specs) {
        const cmp = compareForSort(s.values[a], s.values[b], s.direction);
        if (cmp !== 0) return cmp;
      }
      return a - b;
    });
    return byRow ? pickRows(arr, order) : pickCols(arr, order);
  });

  def('UNIQUE', 'ann', (_ctx, array, byCol?, exactlyOnce?) => {
    const columns = byCol !== undefined && toBoolean(byCol);
    const arr = columns ? transpose(asArray(array)) : asArray(array);
    const once = exactlyOnce !== undefined && toBoolean(exactlyOnce);
    const seen = new Map<string, { row: number; count: number }>();
    for (let r = 0; r < arr.rows; r++) {
      const key = arr.getRow(r).map(identityKey).join('\u0000');
      const entry = seen.get(key);
      if (entry) entry.count++;
      else seen.set(key, { row: r, count: 1 });
    }
    const rows = [...seen.values()].filter((e) => !once || e.count === 1).map((e) => e.row);
    if (rows.length === 0) throw new Error('#CALC!');
    const result = pickRows(arr, rows);
    return columns ? transpose(result) : result;
  });

  def('VSTACK', 'a', (_ctx, ...arrays) => stack(arrays, true));
  def('HSTACK', 'a', (_ctx, ...arrays) => stack(arrays, false));

  const takeDrop = (drop: boolean) => (_ctx: FormulaContext, array: unknown, rows?: unknown, cols?: unknown) => {
    const arr = asArray(array);
    const r = rows === undefined ? undefined : intArg(rows);
    const c = cols === undefined ? undefined : intArg(cols);
    return pickCols(pickRows(arr, takeIndices(arr.rows, r, drop)), takeIndices(arr.cols, c, drop));
  };
  def('TAKE', 'ann', takeDrop(false));
  def('DROP', 'ann', takeDrop(true));

  def('CHOOSECOLS', 'a', (_ctx, array, ...cols) => {
    const arr = asArray(array);
    return pickCols(arr, positions(cols, arr.cols));
  });

  def('CHOOSEROWS', 'a', (_ctx, array, ...rows) => {
    const arr = asArray(array);
    return pickRows(arr, positions(rows, arr.rows));
  });

  // TOCOL / TOROW(array, [ignore], [scan_by_column]); ignore: 1 blanks, 2 errors, 3 both
  const toVector = (array: unknown, ignore: unknown, byColumn: unknown): unknown[] => {
    let arr = asArray(array);
    if (byColumn !== undefined && toBoolean(byColumn)) arr = transpose(arr);
    const mode = intArg(ignore, 0);
    const values = arr.values.filter(
      (v) => !((mode & 1) !== 0 && v === undefined) && !((mode & 2) !== 0 && isErrorCode(v))
    );
    if (values.length === 0) throw new Error('#CALC!');
    return values;
  };
  def('TOCOL', 'ann', (_ctx, array, ignore?, byColumn?) => RangeValue.column(toVector(array, ignore, byColumn)));
  def('TOROW', 'ann', (_ctx, array, ignore?, byColumn?) => RangeValue.row(toVector(array, ignore, byColumn)));

  // ─── Several values in one cell ─────────────────────

  /**
   * FLATTEN(array, [pad_value], [levels]): lay nested arrays out in place.
   * Arrays of different sizes are padded with `pad_value` (default #N/A).
   * `levels` is how many levels of nesting to remove (default: all).
   */
  def('FLATTEN', 'avn', (_ctx, array, padValue?, levels?) => {
    let arr = asArray(array);
    const pad = padValue === undefined ? '#N/A' : padValue;
    let remaining = levels === undefined ? Infinity : intArg(levels);
    if (remaining < 1) throw new Error('#VALUE!');
    while (remaining-- > 0 && arr.values.some((v) => v instanceof RangeValue)) {
      arr = flattenOnce(arr, pad);
    }
    return arr;
  });

  const itemSet = (array: unknown): Set<string> => {
    const set = new Set<string>();
    for (const v of flattenDeep(array)) {
      if (v !== undefined) set.add(identityKey(v));
    }
    return set;
  };
  const wanted = (values: unknown): string[] => {
    const keys = flattenDeep(values).filter((v) => v !== undefined).map(identityKey);
    if (keys.length === 0) throw new Error('#VALUE!');
    return keys;
  };

  /** HAS(array, value): whether the value is one of the array's items, at any depth. */
  def('HAS', 'an', (_ctx, array, value) => flattenDeep(array).some((v) => v !== undefined && scalarsEqual(v, value)));

  /** HASANY(array, values): whether at least one of the values is in the array. */
  def('HASANY', 'aa', (_ctx, array, values) => {
    const items = itemSet(array);
    return wanted(values).some((k) => items.has(k));
  });

  /** HASALL(array, values): whether every one of the values is in the array. */
  def('HASALL', 'aa', (_ctx, array, values) => {
    const items = itemSet(array);
    return wanted(values).every((k) => items.has(k));
  });
}

/** `base ^ exp` with Excel's errors: 0^(-n) is #DIV/0!, negative^fraction and overflow are #NUM!. */
export function power(b: number, e: number): number {
  const result = Math.pow(b, e);
  if (!Number.isFinite(result) && Number.isFinite(b) && Number.isFinite(e)) {
    // Only a zero base divides by zero; anything else too large (or not real) is #NUM!
    throw new Error(b === 0 && e < 0 ? '#DIV/0!' : '#NUM!');
  }
  return result;
}
