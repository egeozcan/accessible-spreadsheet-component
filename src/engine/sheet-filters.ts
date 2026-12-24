/**
 * The filters of a stored sheet: at most one on a plain range and one per
 * table. A sheet with a single filter stores it in `filter`, also when it is
 * a table's (its range tells), as releases before version 3 do; with more of
 * them, those of tables are in `tableFilters`.
 */
import type { FilterColumn, SelectionRange, SheetTable } from '../types.js';
import { findObject, sameRange } from '../objects/collection.js';
import { filterOnTable } from '../tables/operations.js';
import { headerAndData } from '../tables/table.js';
import type { StructureChange } from '../utils/references.js';
import { filterAfterStructureChange } from '../utils/structure.js';
import type { WorkbookSheet } from './workbook.js';

export interface SheetFilter {
  /** Id of the table it filters, or null for the one on a plain range */
  table: string | null;
  range: SelectionRange;
  columns: FilterColumn[];
  /** The rows it hides, where they are kept (in the grid): they move with their rows */
  hidden?: ReadonlySet<number>;
}

type FilteredSheet = Pick<WorkbookSheet, 'filter' | 'tableFilters' | 'tables'>;

/** Every filter of a sheet: the one on a plain range first, then by the tables' ids. */
export function sheetFilters({ filter, tableFilters = [], tables = [] }: FilteredSheet): SheetFilter[] {
  const out: SheetFilter[] = [];
  if (filter) {
    const table = tables.find((t) => sameRange(headerAndData(t), filter.range))?.id ?? null;
    out.push({ table, range: filter.range, columns: filter.columns });
  }
  for (const { table: id, columns } of tableFilters) {
    const table = findObject(tables, id);
    if (table && !out.some((f) => f.table === id)) out.push({ table: id, range: headerAndData(table), columns });
  }
  return ordered(out);
}

function ordered(filters: SheetFilter[]): SheetFilter[] {
  return filters.sort((a, b) => ((a.table ?? '') < (b.table ?? '') ? -1 : 1));
}

/** Put filters into a stored sheet. */
export function storeSheetFilters(sheet: FilteredSheet, filters: readonly SheetFilter[]): void {
  const free = filters.length === 1 ? filters[0] : filters.find((f) => f.table === null);
  const rest = ordered(filters.filter((f) => f !== free));
  if (free) sheet.filter = { range: free.range, columns: free.columns };
  else delete sheet.filter;
  if (rest.length > 0) sheet.tableFilters = rest.map(({ table, columns }) => ({ table: table!, columns }));
  else delete sheet.tableFilters;
}

/**
 * A filter whose table is no more is one on a plain range, when there is no
 * other; else it goes with the table. One on exactly the header and data of
 * a table without a filter becomes the table's, as when it is stored.
 */
function settled(filters: SheetFilter[], tables: readonly SheetTable[]): SheetFilter[] {
  const out: SheetFilter[] = [];
  const own = filters.map((filter) => {
    if (filter.table !== null) return filter;
    const table = tables.find((t) => sameRange(headerAndData(t), filter.range));
    return table && !filters.some((f) => f.table === table.id) ? { ...filter, table: table.id } : filter;
  });
  let free = own.some((f) => f.table === null);
  for (const filter of own) {
    if (filter.table === null || findObject(tables, filter.table)) out.push(filter);
    else if (!free) {
      free = true;
      out.push({ ...filter, table: null });
    }
  }
  return ordered(out);
}

/** The filters after tables were made, resized or removed: those of tables stay on their header and data. */
export function filtersAfterTableChange(filters: readonly SheetFilter[], tables: readonly SheetTable[]): SheetFilter[] {
  return settled(
    filters.map((filter) => {
      const table = filter.table === null ? undefined : findObject(tables, filter.table);
      if (!table) return filter;
      const range = headerAndData(table);
      if (sameRange(range, filter.range)) return filter;
      return { ...filter, range, columns: filter.columns.filter((c) => c.col >= range.start.col && c.col <= range.end.col) };
    }),
    tables
  );
}

/** The filters after rows or columns were inserted or deleted; `before` and `after` are the sheet's tables then. */
export function filtersAfterStructureChange(
  filters: readonly SheetFilter[],
  change: StructureChange,
  before: readonly SheetTable[],
  after: readonly SheetTable[]
): SheetFilter[] {
  const moved = filters.flatMap((filter): SheetFilter[] => {
    const next = filterAfterStructureChange(
      { range: filter.range, criteria: new Map(filter.columns.map((c) => [c.col, c.values])), hidden: filter.hidden ?? new Set<number>() },
      change
    );
    if (!next) return [];
    return [
      {
        table: filter.table,
        range: filterOnTable(filter.range, before, after) ?? next.range,
        columns: [...next.criteria].sort((a, b) => a[0] - b[0]).map(([col, values]) => ({ col, values })),
        ...(filter.hidden ? { hidden: next.hidden } : {}),
      },
    ];
  });
  return settled(moved, after);
}
