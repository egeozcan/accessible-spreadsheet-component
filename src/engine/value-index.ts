/**
 * What finds values in a list that many formulas look something up in:
 * `=COUNTIF(A$1:A$1500,A1)` or `=VLOOKUP(A1,D$1:E$50000,2,FALSE)` filled
 * down would go through the whole list in every row. It is made once going
 * through it has cost as much as making it, and dropped with the range.
 * Ranges that grow from one start (`COUNTIF(A$1:A1,A1)` filled down) share
 * one, which covers the longest of them so far.
 */
import type { Totals } from './arrays.js';
import { RangeValue, flattenDeep, foldText, isErrorCode, looseNumber } from './values.js';
import { keep, tick } from './watch.js';

/** Positions of equal values: one, or several in order. */
type Found = number | number[];

/** About how many bytes the index takes for a value, beside the text itself, and for one more that is equal */
const DISTINCT = 60;
const EQUAL = 12;

/** The larger of each value and those before it, with where they are: the first that is larger than one asked for is found by halves. */
interface Rising {
  positions: number[];
  highest: Array<number | string>;
}

export class ValueIndex {
  length = 0;
  /** The longest list covered */
  private _values: readonly unknown[] = [];
  private readonly _numbers = new Map<number, Found>();
  /** Texts (and whatever else is no number, logical or blank) by what they say, ignoring case */
  private readonly _texts = new Map<string, Found>();
  /** Those of them that read as a number */
  private readonly _spelled = new Map<number, Found>();
  private readonly _blank: number[] = [];
  private readonly _true: number[] = [];
  private readonly _false: number[] = [];
  private _rising: { numbers: Rising; texts: Rising; length: number } | null = null;
  private _falling: { numbers: Rising['highest']; texts: Rising['highest']; length: number } | null = null;
  private _sorted: { numbers: number[]; texts: string[]; length: number } | null = null;
  /** An error or an array in a cell is among the texts */
  hasOthers = false;

  /** Cover the first `length` of `values`, of which those covered so far are the first. */
  cover(values: readonly unknown[], length: number): void {
    const from = this.length;
    if (length <= from) return;
    tick(4 * (length - from));
    let bytes = 0;
    const add = <K>(map: Map<K, Found>, key: K, i: number): boolean => {
      const found = map.get(key);
      if (found === undefined) map.set(key, i);
      else if (typeof found === 'number') map.set(key, [found, i]);
      else found.push(i);
      bytes += found === undefined ? DISTINCT : EQUAL;
      return found === undefined;
    };
    for (let i = from; i < length; i++) {
      const value = values[i];
      if (value === undefined) this._blank.push(i);
      else if (typeof value === 'number') add(this._numbers, value, i);
      else if (typeof value === 'boolean') (value ? this._true : this._false).push(i);
      else {
        const text = String(value);
        const folded = foldText(text);
        if (add(this._texts, folded, i)) bytes += folded.length;
        const number = text.trim() === '' ? NaN : looseNumber(value);
        if (!isNaN(number)) add(this._spelled, number, i);
        if (typeof value !== 'string' || isErrorCode(value)) this.hasOthers = true;
      }
      if (bytes > 1e6) {
        keep(bytes);
        bytes = 0;
      }
    }
    keep(bytes + 8 * (length - from));
    this.length = length;
    this._values = values;
  }

  /** The first (or the last) of the first `length` values that is the same as `wanted`, or -1: numbers by value, text ignoring case, a blank only for a blank. */
  position(wanted: unknown, length: number, last = false): number {
    tick();
    if (typeof wanted === 'number') return isNaN(wanted) ? -1 : one(this._numbers.get(wanted), length, last);
    if (typeof wanted === 'boolean') return one(wanted ? this._true : this._false, length, last);
    if (wanted === undefined) return one(this._blank, length, last);
    return one(this._texts.get(foldText(String(wanted))), length, last);
  }

  /** The positions of a number, also where text spells it, and of a text. */
  numbers(value: number): readonly number[] {
    return merged(list(this._numbers.get(value)), list(this._spelled.get(value)));
  }

  texts(folded: string): readonly number[] {
    return list(this._texts.get(folded));
  }

  /** The numbers that read as this text. */
  spelling(folded: string): readonly number[] {
    const number = Number(folded.replace('infinity', 'Infinity'));
    return String(number).toLowerCase() === folded ? list(this._numbers.get(number)) : [];
  }

  /** Those of `positions` whose text is no number. */
  words(positions: readonly number[]): readonly number[] {
    if (this._spelled.size === 0) return positions;
    tick(positions.length);
    return positions.filter((at) => isNaN(looseNumber(this._values[at])) || String(this._values[at]).trim() === '');
  }

  get blank(): readonly number[] {
    return this._blank;
  }

  /**
   * The last of the first `length` values that is not larger than `wanted`
   * and has none that is before it, or -1: where going through ascending
   * values ends. Only for numbers and texts.
   */
  lastBelow(wanted: number | string, length: number): number {
    tick();
    const { positions, highest } = this._risingOf()[typeof wanted === 'number' ? 'numbers' : 'texts'];
    const after = Math.min(firstWhere(highest.length, (i) => highest[i] > wanted), firstWhere(positions.length, (i) => positions[i] >= length));
    return after === 0 ? -1 : positions[after - 1];
  }

  /** The last of all values covered that is as large as `wanted` or larger, or -1. Only for numbers and texts. */
  lastAbove(wanted: number | string): number {
    tick();
    const rising = this._risingOf();
    if (this._falling?.length !== this.length) {
      tick(2 * this.length);
      keep(8 * this.length);
      // The largest of each value and those after it
      const highestFrom = ({ positions }: Rising) => {
        const highest: Rising['highest'] = new Array(positions.length);
        for (let i = positions.length - 1; i >= 0; i--) {
          const value = this._values[positions[i]];
          const key = typeof value === 'number' ? value : foldText(String(value));
          highest[i] = i + 1 < positions.length && highest[i + 1] > key ? highest[i + 1] : key;
        }
        return highest;
      };
      this._falling = { numbers: highestFrom(rising.numbers), texts: highestFrom(rising.texts), length: this.length };
    }
    const kind = typeof wanted === 'number' ? 'numbers' : 'texts';
    const highest = this._falling[kind];
    const after = firstWhere(highest.length, (i) => highest[i] < wanted);
    return after === 0 ? -1 : rising[kind].positions[after - 1];
  }

  private _risingOf(): { numbers: Rising; texts: Rising } {
    const rising = (this._rising ??= { numbers: { positions: [], highest: [] }, texts: { positions: [], highest: [] }, length: 0 });
    if (rising.length < this.length) {
      tick(2 * (this.length - rising.length));
      keep(24 * (this.length - rising.length));
      for (let i = rising.length; i < this.length; i++) {
        const value = this._values[i];
        if (value === undefined || typeof value === 'boolean' || (typeof value === 'number' && isNaN(value))) continue;
        const { positions, highest } = typeof value === 'number' ? rising.numbers : rising.texts;
        const key = typeof value === 'number' ? value : foldText(String(value));
        const before = highest[highest.length - 1];
        positions.push(i);
        highest.push(before !== undefined && before > key ? before : key);
      }
      rising.length = this.length;
    }
    return rising;
  }

  /**
   * The nearest value that is smaller (or larger) than `wanted`, of all that
   * are covered: the position of its first (or last), or -1.
   */
  nearest(wanted: number | string, larger: boolean, last: boolean): number {
    if (this._sorted?.length !== this.length) {
      const n = this._numbers.size + this._texts.size;
      tick(20 * n);
      keep(16 * n);
      const numbers = [...this._numbers.keys()].filter((v) => !isNaN(v)).sort((a, b) => a - b);
      this._sorted = { numbers, texts: [...this._texts.keys()].sort((a, b) => (a < b ? -1 : 1)), length: this.length };
    }
    tick();
    const { numbers, texts } = this._sorted!;
    const pick = <K>(keys: readonly K[], map: Map<K, Found>, at: number) => (at < 0 || at >= keys.length ? -1 : one(map.get(keys[at]), this.length, last));
    if (typeof wanted === 'number') return pick(numbers, this._numbers, larger ? firstWhere(numbers.length, (i) => numbers[i] > wanted) : firstWhere(numbers.length, (i) => numbers[i] >= wanted) - 1);
    return pick(texts, this._texts, larger ? firstWhere(texts.length, (i) => texts[i] > wanted) : firstWhere(texts.length, (i) => texts[i] >= wanted) - 1);
  }
}

/** The first of 0 … n - 1 for which `test` is true, which it stays from there on; n if there is none. */
function firstWhere(n: number, test: (i: number) => boolean): number {
  let [low, high] = [0, n];
  while (low < high) {
    const middle = (low + high) >> 1;
    if (test(middle)) high = middle;
    else low = middle + 1;
  }
  return low;
}

/** The first or the last position below `length`, or -1. */
function one(found: Found | undefined, length: number, last: boolean): number {
  if (found === undefined) return -1;
  if (typeof found === 'number') return found < length ? found : -1;
  if (found.length === 0 || found[0] >= length) return -1;
  return last ? found[firstWhere(found.length, (i) => found[i] >= length) - 1] : found[0];
}

function list(found: Found | undefined): readonly number[] {
  return found === undefined ? [] : typeof found === 'number' ? [found] : found;
}

/** Two lists of positions as one, in order. */
export function merged(a: readonly number[], b: readonly number[]): readonly number[] {
  if (a.length === 0 || b.length === 0) return a.length ? a : b;
  tick(2 * (a.length + b.length));
  return [...a, ...b].sort((x, y) => x - y);
}

/** The positions below `length`, of a list in order. */
export function upTo(positions: readonly number[], length: number): readonly number[] {
  if (positions.length === 0 || positions[positions.length - 1] < length) return positions;
  const end = firstWhere(positions.length, (i) => positions[i] >= length);
  tick(end / 10);
  return positions.slice(0, end);
}

/** What is known of a list that is asked about again and again, and of the longer ones it is the start of. */
/** What the first values of a list add up to, from the first to the last as going through them does: the same number to the last bit. */
class ListTotals implements Totals {
  length = 0;
  sum = 0;
  count = 0;
  min = Infinity;
  max = -Infinity;
  /** The first error */
  error: string | null = null;
  /** Whether there was nothing in them but numbers, errors, texts and booleans */
  plain = true;

  /** Go on with the values up to `length`. */
  add(values: readonly unknown[], length: number): void {
    tick(length - this.length);
    for (let i = this.length; i < length; i++) {
      const value = values[i];
      if (typeof value === 'number' && !isNaN(value)) {
        this.sum += value;
        this.count++;
        this.min = Math.min(this.min, value);
        this.max = Math.max(this.max, value);
      } else if (typeof value === 'number' || value instanceof RangeValue) this.plain = false;
      else if (this.error === null && isErrorCode(value)) this.error = value;
    }
    this.length = length;
  }
}

class Notes {
  /** For lists that grow */
  totals: ListTotals | null = null;
  /** Steps it took to go through it without an index */
  spent = 0;
  index: ValueIndex | null = null;
  /** What criteria that are no simple comparison found in the first `length` values */
  readonly criteria = new Map<string, { length: number; found: readonly number[] }>();
  /** How many of the first values are known to be no arrays */
  flat = 0;
  /** The first column and the first row, when the values are those of a table */
  column: Line | null = null;
  row: Line | null = null;
}

let notes = new WeakMap<readonly unknown[], Notes>();

/** Forget every index, to make room: they are made again where they are missed. */
export function dropIndexes(): void {
  notes = new WeakMap();
}

function notesOf(values: readonly unknown[]): Notes {
  let known = notes.get(values);
  if (!known) notes.set(values, (known = new Notes()));
  return known;
}

/** Says that `values` starts with all of `first`, another range that is kept: they share an index. */
export function growsFrom(first: readonly unknown[], values: readonly unknown[]): void {
  const shared = notesOf(first);
  shared.totals ??= new ListTotals();
  notes.set(values, shared);
}

/** The totals of a list that has grown from another, unless those of a longer one are all there is. */
export function totalsOf(values: readonly unknown[]): ListTotals | null {
  const totals = notes.get(values)?.totals;
  if (!totals || totals.length > values.length) return null;
  totals.add(values, values.length);
  return totals.plain ? totals : null;
}

/** A shorter list is gone through as fast as an index of it is made */
const MIN_INDEXED = 32;

/** What short lists have for theirs: nothing is kept about them */
const NONE = new Notes();

/** A list to look something up in, the first `length` of `values`. It must not be changed any more. */
export class Line {
  constructor(
    readonly values: readonly unknown[],
    readonly length: number,
    readonly notes: Notes
  ) {}

  /** The index of the list; null while it isn't worth its making. */
  get index(): ValueIndex | null {
    const { notes, length } = this;
    if (length < MIN_INDEXED || (!notes.index && notes.spent < length)) return null;
    notes.index ??= new ValueIndex();
    notes.index.cover(this.values, length);
    return notes.index;
  }

  /** Whether the index covers this list and nothing after it. */
  get whole(): boolean {
    return this.notes.index?.length === this.length;
  }

  /** Going through so many values has ended, without an index. */
  spent(steps: number): void {
    this.notes.spent += steps;
  }
}

export function lineOf(values: readonly unknown[]): Line {
  return new Line(values, values.length, values.length < MIN_INDEXED ? NONE : notesOf(values));
}

/** Every scalar in an array, going into nested ones, for XMATCH. */
export function flatLine(array: unknown): Line {
  if (!(array instanceof RangeValue)) return lineOf([array]);
  const { values } = array;
  const line = lineOf(values);
  const known = line.notes === NONE ? { flat: 0 } : line.notes;
  if (known.flat < values.length) {
    tick((values.length - known.flat) / 4);
    for (let i = known.flat; i < values.length; i++) if (values[i] instanceof RangeValue) return lineOf(flattenDeep(array));
    known.flat = values.length;
  }
  return line;
}

/** The first column of a table, for VLOOKUP. */
export function firstColumn(table: RangeValue): Line {
  if (table.cols === 1) return lineOf(table.values);
  if (table.rows < MIN_INDEXED) return lineOf(table.getCol(0));
  const all = notesOf(table.values);
  const known = all.column;
  const values = (known?.values ?? []) as unknown[];
  if (values.length < table.rows) {
    tick((table.rows - values.length) / 8);
    keep(8 * (table.rows - values.length));
    for (let row = values.length; row < table.rows; row++) values.push(table.values[row * table.cols]);
  }
  return (all.column = new Line(values, table.rows, known?.notes ?? new Notes()));
}

/** The first row of a table, for HLOOKUP. */
export function firstRow(table: RangeValue): Line {
  if (table.rows === 1) return lineOf(table.values);
  if (table.cols < MIN_INDEXED) return lineOf(table.getRow(0));
  return (notesOf(table.values).row ??= new Line(table.getRow(0), table.cols, new Notes()));
}
