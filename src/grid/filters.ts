/**
 * The filters of a sheet as the grid keeps them: at most one on a plain
 * range and one per table, in that order (by the tables' ids), each with the
 * rows it hides. Lists and filters are immutable. Which filter an action
 * means, and what a table, a row or an undo step does to them, is worked out
 * here; the grid evaluates the criteria and draws the buttons.
 */
import { type SheetFilter, filtersAfterStructureChange, filtersAfterTableChange } from '../engine/sheet-filters.js';
import { findObject, inRange, sameRange } from '../objects/collection.js';
import { headerAndData } from '../tables/table.js';
import type { FilterChangeDetail, FilterColumn, FilterInfo, SelectionRange, SheetTable } from '../types.js';
import type { StructureChange } from '../utils/references.js';
import type { FilterState } from './state-types.js';

export type FilterList = readonly FilterState[];

export const NO_FILTERS: FilterList = Object.freeze([]);

export function filterOf(filters: FilterList, table: string | null): FilterState | undefined {
  return filters.find((f) => f.table === table);
}

/** The filter a cell belongs to: a table's before the one on a plain range, where they overlap. */
export function filterAt(filters: FilterList, row: number, col: number): FilterState | undefined {
  if (filters.length === 0) return undefined;
  const at = filters.filter((f) => inRange(f.range, row, col));
  return at.find((f) => f.table !== null) ?? at[0];
}

/** The filter whose header row a cell is in, which has a filter button there. */
export function filterHeaderAt(filters: FilterList, row: number, col: number): FilterState | undefined {
  if (filters.length === 0) return undefined;
  const at = filters.filter(({ range }) => row === range.start.row && col >= range.start.col && col <= range.end.col);
  return at.find((f) => f.table !== null) ?? at[0];
}

/** The rows any of the filters hides. The same set for the same list. */
export function hiddenByFilters(filters: FilterList): ReadonlySet<number> | undefined {
  const hiding = filters.filter((f) => f.hidden.size > 0);
  if (hiding.length === 0) return undefined;
  if (hiding.length === 1) return hiding[0].hidden;
  let union = UNIONS.get(filters);
  if (!union) UNIONS.set(filters, (union = new Set(hiding.flatMap((f) => [...f.hidden]).sort((a, b) => a - b))));
  return union;
}
const UNIONS = new WeakMap<FilterList, ReadonlySet<number>>();

/** The list with `next` as the filter of a table (or, with null, on a plain range); null takes it away. */
export function withFilter(filters: FilterList, table: string | null, next: FilterState | null): FilterList {
  const rest = filters.filter((f) => f.table !== table);
  if (next) rest.push(next);
  return rest.length === 0 ? NO_FILTERS : rest.sort((a, b) => ((a.table ?? '') < (b.table ?? '') ? -1 : 1));
}

export function sameFilter(a: FilterState | null | undefined, b: FilterState | null | undefined): boolean {
  if (a === b || (!a && !b)) return true;
  if (!a || !b) return false;
  const sameSet = (x: ReadonlySet<unknown>, y: ReadonlySet<unknown>) => x === y || (x.size === y.size && [...x].every((v) => y.has(v)));
  return (
    a.table === b.table &&
    sameRange(a.range, b.range) &&
    a.criteria.size === b.criteria.size &&
    [...a.criteria].every(([col, values]) => b.criteria.has(col) && sameSet(values, b.criteria.get(col)!)) &&
    sameSet(a.hidden, b.hidden)
  );
}

export function sameFilters(a: FilterList, b: FilterList): boolean {
  return a === b || (a.length === b.length && a.every((f, i) => sameFilter(f, b[i])));
}

/** What differs between two lists: the filter before and after, by the table it is on. */
export function filterChanges(before: FilterList, after: FilterList): Array<{ table: string | null; before: FilterState | null; after: FilterState | null }> {
  const tables = new Set([...before, ...after].map((f) => f.table));
  return [...tables].flatMap((table) => {
    const was = filterOf(before, table) ?? null;
    const is = filterOf(after, table) ?? null;
    return sameFilter(was, is) ? [] : [{ table, before: was, after: is }];
  });
}

/** The columns with criteria, in order. */
export function filterColumns({ criteria }: Pick<FilterState, 'criteria'>): FilterColumn[] {
  return [...criteria.keys()].sort((a, b) => a - b).map((col) => ({ col, values: [...criteria.get(col)!] }));
}

/** A filter as `getFilter()` gives it: a copy. */
export function filterInfo(filter: FilterState): FilterInfo {
  const { start, end } = filter.range;
  return {
    range: { start: { ...start }, end: { ...end } },
    columns: filterColumns(filter),
    hiddenRows: [...filter.hidden].sort((a, b) => a - b),
    ...(filter.table === null ? {} : { table: filter.table }),
  };
}

export function filterDetail(filter: FilterState | null, table: string | null, source: FilterChangeDetail['source'], sheet?: string): FilterChangeDetail {
  const about = { source, ...(sheet === undefined ? {} : { sheet }) };
  if (filter) return { ...filterInfo(filter), ...about };
  return { range: null, columns: [], hiddenRows: [], ...about, ...(table === null ? {} : { table }) };
}

export function asSheetFilter(filter: FilterState): SheetFilter {
  return { table: filter.table, range: filter.range, columns: filterColumns(filter), hidden: filter.hidden };
}

export function asCriteria(columns: readonly FilterColumn[]): Map<number, Set<string>> {
  return new Map(columns.map((c) => [c.col, new Set(c.values)]));
}

/** Filters that were moved; the list as it was when they all are the same. */
function moved(filters: FilterList, after: readonly SheetFilter[]): FilterList {
  const next = after.map(
    ({ table, range, columns, hidden }): FilterState => ({ table, range, criteria: asCriteria(columns), hidden: hidden ?? new Set() })
  );
  return sameFilters(filters, next) ? filters : next.length === 0 ? NO_FILTERS : next;
}

/** The filters after rows or columns were inserted or deleted: ranges, criteria and hidden rows move with their cells. */
export function moveFilters(
  filters: FilterList,
  change: StructureChange,
  before: readonly SheetTable[],
  after: readonly SheetTable[]
): FilterList {
  return filters.length === 0 ? filters : moved(filters, filtersAfterStructureChange(filters.map(asSheetFilter), change, before, after));
}

/**
 * The filters after tables were made, resized or removed. One whose table
 * lost a filtered column is evaluated again; else the rows that are still in
 * it stay hidden.
 */
export function followTables(
  filters: FilterList,
  tables: readonly SheetTable[],
  evaluate: (range: SelectionRange, criteria: FilterState['criteria']) => ReadonlySet<number>
): FilterList {
  if (filters.length === 0) return filters;
  const was = new Map(filters.map((f) => [f.table, f]));
  const next = filtersAfterTableChange(filters.map(asSheetFilter), tables).map((f): SheetFilter => {
    const { start, end } = f.range;
    // One that lost its table, or found one, has the range it had
    const before = was.get(f.table) ?? filters.find((b) => sameRange(b.range, f.range));
    if (!before || sameRange(before.range, f.range)) return f;
    const hidden =
      before.criteria.size === f.columns.length
        ? new Set([...before.hidden].filter((row) => row > start.row && row <= end.row))
        : evaluate(f.range, asCriteria(f.columns));
    return { ...f, hidden };
  });
  return moved(filters, next);
}

/** The filters of tables that went with them: not those that stay on their range. */
export function lostFilters(before: FilterList, now: FilterList, tables: readonly SheetTable[]): FilterList {
  return before.filter((f) => f.table !== null && !findObject(tables, f.table) && !now.some((n) => sameRange(n.range, f.range)));
}

/** Those after rows or columns were inserted or deleted, while their tables are not there. */
export function moveLostFilters(lost: FilterList, change: StructureChange): FilterList {
  return lost.flatMap((filter) => moveFilters([{ ...filter, table: null }], change, [], []).map((f) => ({ ...f, table: filter.table })));
}

/**
 * The filters after a recorded change of one or more of them is made or
 * taken back: the others stay as they are. A filter whose table is gone is
 * left out, and one whose table has another range since is evaluated again.
 */
export function stepFilters(
  now: FilterList,
  from: FilterList,
  to: FilterList,
  tables: readonly SheetTable[],
  evaluate: (range: SelectionRange, criteria: FilterState['criteria']) => ReadonlySet<number>
): FilterList {
  let out = now;
  for (const { table, before, after } of filterChanges(from, to)) {
    if (before && !after && !filterOf(out, table)) {
      // A table was made on its range since, or removed: it is that filter still
      const same = out.find((f) => sameRange(f.range, before.range));
      if (same) out = withFilter(out, same.table, null);
      continue;
    }
    if (after && table !== null) {
      const on = findObject(tables, table);
      if (!on) continue;
      const range = headerAndData(on);
      if (!sameRange(range, after.range)) {
        const criteria = new Map([...after.criteria].filter(([col]) => col >= range.start.col && col <= range.end.col));
        out = withFilter(out, table, { table, range, criteria, hidden: evaluate(range, criteria) });
        continue;
      }
    }
    out = withFilter(out, table, after);
  }
  return out;
}
