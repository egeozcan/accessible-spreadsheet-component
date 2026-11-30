/**
 * Ordering of cell values for sorting, following Excel: ascending puts
 * numbers first (smallest to largest), then text (A to Z, ignoring case),
 * then FALSE, TRUE, then errors (kept in their original order). Descending
 * reverses that. Blank cells always go last, in either direction.
 */
import type { CellData, SortDirection } from '../types.js';
import { foldCase } from '../engine/values.js';

/** A cell value reduced to what sorting compares. */
export type SortValue =
  | { kind: 'number'; value: number }
  | { kind: 'text'; value: string }
  | { kind: 'boolean'; value: boolean }
  | { kind: 'error' }
  | { kind: 'blank' };

const RANK: Record<SortValue['kind'], number> = {
  number: 0,
  text: 1,
  boolean: 2,
  error: 3,
  blank: 4,
};

/** An order for text; an `Intl.Collator` is one. */
export interface TextOrder {
  compare(a: string, b: string): number;
}

// Case-insensitive but accent-sensitive, like Excel's default sort
const collator = new Intl.Collator(undefined, { sensitivity: 'accent' });

/**
 * A text order that is the same in every browser and on a server: the text
 * folded as the engine folds it for `=` (`foldCase`), then compared by UTF-16
 * code units, as the engine's `<` compares. A collator's order comes from
 * the browser's language and its ICU data, so two readers could disagree.
 * Accented letters sort after `z` (`Çorum` > `Zonguldak`).
 */
export const FOLDED_TEXT_ORDER: TextOrder = {
  compare(a, b) {
    const x = foldCase(a);
    const y = foldCase(b);
    return x < y ? -1 : x > y ? 1 : 0;
  },
};

/**
 * The value a cell sorts by. `numeric` supplies the number behind a number
 * cell, since its `displayValue` may be formatted (`$1,234.50`).
 */
export function sortValueOf(cell: CellData | undefined, numeric: (cell: CellData) => number): SortValue {
  // A cell with no value of its own can still show one spilled into it by a formula
  if (!cell || (cell.rawValue === '' && cell.spilledFrom === undefined)) return { kind: 'blank' };
  switch (cell.type) {
    case 'number': {
      const value = numeric(cell);
      return Number.isNaN(value) ? { kind: 'text', value: cell.displayValue } : { kind: 'number', value };
    }
    case 'boolean':
      return { kind: 'boolean', value: cell.displayValue.toUpperCase() === 'TRUE' };
    case 'error':
      return { kind: 'error' };
    default:
      // A formula that evaluates to an empty string still counts as blank
      return cell.displayValue === '' ? { kind: 'blank' } : { kind: 'text', value: cell.displayValue };
  }
}

/**
 * Compare two sort values. Negative when `a` goes first. Blanks go last in
 * both directions; values that compare equal return 0, so a stable sort keeps
 * their original order. Text is compared with `textOrder`, by default a
 * collator for the browser's language.
 */
export function compareSortValues(
  a: SortValue,
  b: SortValue,
  direction: SortDirection = 'ascending',
  textOrder: TextOrder = collator
): number {
  if (a.kind === 'blank' || b.kind === 'blank') {
    return (a.kind === 'blank' ? 1 : 0) - (b.kind === 'blank' ? 1 : 0);
  }
  let result = RANK[a.kind] - RANK[b.kind];
  if (result === 0) {
    if (a.kind === 'number' && b.kind === 'number') result = a.value - b.value;
    else if (a.kind === 'text' && b.kind === 'text') result = textOrder.compare(a.value, b.value);
    else if (a.kind === 'boolean' && b.kind === 'boolean') result = Number(a.value) - Number(b.value);
  }
  return direction === 'descending' ? -result : result;
}
