/**
 * Days of files that count them from 1904: here they are 1462 more. The
 * file has only numbers, and it is their format that makes them days: the
 * same number is so many hours in the next cell.
 */
import type { SelectionRange } from '../../types.js';
import { RangeIndex } from '../../objects/range-index.js';
import { type Budget, COST } from '../budget.js';

/** Days from 1899-12-30, where we count from, to 1904-01-01 */
export const DAYS_1904 = 1462;

/** A number that is a day of the last or the next hundred years, where nothing else says what it is. */
export const isLikelyDay = (value: number): boolean => value >= 10_000 && value < 80_000;

/** `>43831`, as functions like `COUNTIF` and the criteria of `DSUM` take it */
const COMPARED = /^\s*(?:[<>]=?|<>|=)\s*(\d+(?:\.\d+)?)\s*$/;

/** Whether a text compares with a number that may be a day. */
export function isDayCriterion(text: string): boolean {
  const m = COMPARED.exec(text);
  return m !== null && isLikelyDay(Number(m[1]));
}

/** Whether a formula has a number in it that may be a day, also in a text it compares with: nothing tells it from any other. */
export function hasDayNumber(formula: string): boolean {
  const alone = /(?:COUNT|SUM|AVERAGE|MAX|MIN)IFS?\(/i.test(formula);
  // Bound: the length of a formula
  for (const [text] of formula.matchAll(/"[^"]*"|'[^']*'/g)) {
    if (text[0] !== '"') continue;
    const inside = text.slice(1, -1);
    if (isDayCriterion(inside) || (alone && isDayCriterion(`=${inside}`))) return true;
  }
  const numbers = formula.replace(/"[^"]*"|'[^']*'/g, () => '" ').match(/[\p{L}\p{N}_.$:!\\]+/gu) ?? [];
  return numbers.some((n) => /^\d+(?:\.\d+)?$/.test(n) && isLikelyDay(Number(n)));
}

/** The cells of a sheet that show days, or will when something is typed in them. */
export class DayCells {
  private readonly _runs: SelectionRange[] = [];
  /** The last run of each column, for the next cell down */
  private readonly _last = new Map<number, SelectionRange>();
  private _index: RangeIndex | null = null;

  constructor(private readonly _budget: Budget) {}

  add(row: number, col: number): void {
    const last = this._last.get(col);
    if (last?.end.row === row - 1) {
      last.end = { row, col };
      return;
    }
    const run = { start: { row, col }, end: { row, col } };
    this._budget.spend(COST.range);
    this._last.set(col, run);
    this._runs.push(run);
  }

  /** Once all cells are read. */
  anyIn(ranges: readonly SelectionRange[]): boolean {
    if (this._runs.length === 0) return false;
    const index = (this._index ??= new RangeIndex(this._runs));
    return ranges.some((range) => index.anyIn(range) >= 0);
  }
}
