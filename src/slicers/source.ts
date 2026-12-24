/**
 * What a slicer filters, as slicers see it: a table or a pivot table (its
 * extension answers with a `SlicerSource`), its columns and their values.
 * Which values a click or a key leaves selected is decided here.
 */
import { formatStruct, parseFormula } from '../engine/parser.js';
import { foldCase } from '../engine/values.js';
import type { SortDirection } from '../types.js';

/** A value to choose. */
export interface SlicerItem {
  /** What the source knows it by */
  key: string;
  /** What the reader sees; `''` for blank cells */
  text: string;
  /** Whether what else is filtered leaves rows with it */
  hasRows: boolean;
}

export interface SlicerSource {
  /** Of the table or pivot table */
  readonly name: string;
  readonly fields: readonly string[];
  /** The user can't filter it; `select()` says why */
  readonly locked: boolean;
  /** A pivot table with a formula written by hand, which has no filters to change */
  readonly handmade?: boolean;
  /** How a slicer stores one of the fields */
  formula(field: string): string;
  /** The field a stored formula means; null when it is gone */
  field(formula: string): string | null;
  /** Ascending, blank cells last */
  values(field: string): SlicerItem[];
  /** The keys of the values kept, or null for all */
  selected(field: string): ReadonlySet<string> | null;
  /** What it shows now, in a few words ("40 rows shown") */
  result(): string;
  select(field: string, keep: ReadonlySet<string> | null, by: 'user' | 'programmatic'): boolean;
}

/** `=Sales[Region]` */
export function columnFormula(table: string, column: string): string {
  return `=${table}${formatStruct({ items: [], from: column, to: column })}`;
}

/** The table and column of `=Sales[Region]`, by their names. */
export function columnOfFormula(formula: string): { table: string; column: string } | null {
  try {
    const node = parseFormula(formula.replace(/^=/, ''));
    if (node.t !== 'struct' || node.table === null || node.ref.from === undefined || node.ref.from !== node.ref.to) return null;
    return { table: node.table, column: node.ref.from };
  } catch {
    return null;
  }
}

export function sameField(a: string, b: string): boolean {
  return a === b || foldCase(a) === foldCase(b);
}

/**
 * The values kept after one is chosen: just that one (all of them when it
 * was alone already), or with `toggle` those there were with it added or
 * taken out. None and all of them are the same: no filter (null).
 */
export function chooseValue(keys: readonly string[], selected: ReadonlySet<string> | null, key: string, toggle: boolean): Set<string> | null {
  let next: Set<string>;
  if (toggle) {
    next = new Set(selected ?? keys);
    if (!next.delete(key)) next.add(key);
  } else {
    if (selected?.size === 1 && selected.has(key)) return null;
    next = new Set([key]);
  }
  return next.size === 0 || keys.every((k) => next.has(k)) ? null : next;
}

/** In the order a slicer shows them: values without rows after the others, blank cells last of each. */
export function slicerOrder(items: readonly SlicerItem[], sort: SortDirection): SlicerItem[] {
  const blank = items.filter((item) => item.text === '');
  const filled = items.filter((item) => item.text !== '');
  const ordered = [...(sort === 'descending' ? filled.reverse() : filled), ...blank];
  return [...ordered.filter((item) => item.hasRows), ...ordered.filter((item) => !item.hasRows)];
}
