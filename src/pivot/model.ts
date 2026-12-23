/**
 * A pivot table as people think of it: fields, values, filters, totals. The
 * pivot table itself is a formula (`formula.ts` writes and reads it);
 * nothing of the model is stored.
 */
import { foldCase } from '../engine/values.js';

export const PIVOT_SUMMARIES = [
  'sum', 'average', 'count', 'countNumbers', 'max', 'min', 'product', 'median',
  'stdev', 'stdevp', 'var', 'varp', 'distinct', 'shareOfSum', 'shareOfCount',
] as const;
/** How the values of a group become one number. */
export type PivotSummary = (typeof PIVOT_SUMMARIES)[number];

export const PIVOT_PERIODS = ['year', 'quarter', 'month', 'day'] as const;
/** What a field's values are grouped into: parts of a date, or number ranges of a size (their start). */
export type PivotGrouping = (typeof PIVOT_PERIODS)[number] | { size: number };

export const PIVOT_TOTALS = ['none', 'grand', 'all', 'grandFirst', 'allFirst'] as const;
/** Grand total or not, with subtotals of outer fields (`all`) or not, after or before the groups. */
export type PivotTotals = (typeof PIVOT_TOTALS)[number];

export const PIVOT_SHARES = ['column', 'row', 'all', 'parentColumn', 'parentRow'] as const;
/** What a share is a share of: its column's total, its row's, everything, the total of the outer group. */
export type PivotShareOf = (typeof PIVOT_SHARES)[number];

export type PivotItem = string | number | boolean;

export interface PivotField {
  /** Column of the source, by its name */
  field: string;
  by?: PivotGrouping;
  /** Shown in place of the column's name. Needed for the formula when `by` is set; default then: the column's name */
  caption?: string;
  descending?: boolean;
}

export interface PivotValue {
  field: string;
  summary: PivotSummary;
  /** Default: the column's name */
  caption?: string;
}

export interface PivotFilter {
  field: string;
  /** Values to keep, or with `exclude` to leave out */
  items: PivotItem[];
  /** Blank cells too */
  blanks?: boolean;
  exclude?: boolean;
}

/** Order by a value field instead of the labels. */
export interface PivotValueSort {
  /** Position in `values` */
  value: number;
  descending?: boolean;
}

export interface PivotModel {
  /** A table's name, or a range with a header row: `Data!A1:D20` */
  source: string;
  rows: PivotField[];
  columns?: PivotField[];
  values: PivotValue[];
  filters?: PivotFilter[];
  /** Totals below (or above) the rows */
  rowTotals?: PivotTotals;
  /** Totals beside the columns */
  columnTotals?: PivotTotals;
  rowSort?: PivotValueSort;
  columnSort?: PivotValueSort;
  /** For the summaries that are shares, when there are column fields */
  shareOf?: PivotShareOf;
}

/** Where a pivot table's data is, as its formula needs it. */
export interface PivotSource {
  /** As in `PivotModel.source` */
  name: string;
  /** Unique names of its columns */
  columns: readonly string[];
  /** The reference to a column's cells, with its header or without */
  reference(column: number, header: boolean): string;
  /** The reference to the header row or to all rows below it */
  whole(part: 'header' | 'data'): string;
}

export type PivotProblem =
  | { problem: 'noRows' | 'noValues' | 'badSize' | 'badSort' | 'nothingKept' }
  | { problem: 'unknownField'; field: string };

export const isShare = (summary: PivotSummary): boolean => summary === 'shareOfSum' || summary === 'shareOfCount';

export function columnOf(source: PivotSource, field: string): number {
  const exact = source.columns.indexOf(field);
  if (exact >= 0) return exact;
  const key = foldCase(field);
  return source.columns.findIndex((name) => foldCase(name) === key);
}

/** Why a model can't be made into a formula, or null. */
export function pivotProblem(model: PivotModel, source: PivotSource): PivotProblem | null {
  if (model.rows.length === 0) return { problem: 'noRows' };
  if (model.values.length === 0) return { problem: 'noValues' };
  const columns = model.columns ?? [];
  for (const { field } of [...model.rows, ...columns, ...model.values, ...(model.filters ?? [])]) {
    if (columnOf(source, field) < 0) return { problem: 'unknownField', field };
  }
  for (const { by } of [...model.rows, ...columns]) {
    if (typeof by === 'object' && !(Number.isFinite(by.size) && by.size > 0)) return { problem: 'badSize' };
  }
  for (const sort of [model.rowSort, model.columnSort]) {
    if (sort && !(Number.isInteger(sort.value) && sort.value >= 0 && sort.value < model.values.length)) return { problem: 'badSort' };
  }
  if (model.filters?.some((f) => !f.exclude && f.items.length === 0 && !f.blanks)) return { problem: 'nothingKept' };
  return null;
}

type Complete = Required<Pick<PivotModel, 'source' | 'rows' | 'columns' | 'values' | 'filters' | 'rowTotals' | 'columnTotals'>> &
  Pick<PivotModel, 'rowSort' | 'columnSort' | 'shareOf'>;

/**
 * A model with everything spelled out and nothing that has no effect, so
 * that two that mean the same are equal.
 */
export function normalizePivot(model: PivotModel, source: PivotSource): Complete {
  const name = (field: string) => source.columns[columnOf(source, field)];
  const fields = (list: PivotField[] | undefined, byValue: boolean) =>
    (list ?? []).map(({ field, by, caption, descending }): PivotField => {
      const out: PivotField = { field: name(field) };
      if (by !== undefined) out.by = typeof by === 'object' ? { size: by.size } : by;
      if (caption || by !== undefined) out.caption = caption || name(field);
      if (descending && !byValue) out.descending = true;
      return out;
    });
  const totals = (value: PivotTotals | undefined, depth: number): PivotTotals => {
    const wanted = value ?? 'all';
    return depth > 1 ? wanted : wanted === 'all' ? 'grand' : wanted === 'allFirst' ? 'grandFirst' : wanted;
  };
  const sort = (by: PivotValueSort | undefined) => by && { value: by.value, ...(by.descending ? { descending: true } : {}) };
  const columns = fields(model.columns, model.columnSort !== undefined);
  const out: Complete = {
    source: source.name,
    rows: fields(model.rows, model.rowSort !== undefined),
    columns,
    values: model.values.map(({ field, summary, caption }) => ({ field: name(field), summary, caption: caption || name(field) })),
    filters: (model.filters ?? [])
      .filter((f) => f.items.length > 0 || f.blanks)
      .map((f) => ({ field: name(f.field), items: [...f.items], ...(f.blanks ? { blanks: true } : {}), ...(f.exclude ? { exclude: true } : {}) })),
    rowTotals: totals(model.rowTotals, model.rows.length),
    columnTotals: columns.length === 0 ? 'none' : totals(model.columnTotals, columns.length),
  };
  if (model.rowSort) out.rowSort = sort(model.rowSort);
  if (model.columnSort && columns.length > 0) out.columnSort = sort(model.columnSort);
  if (columns.length > 0 && model.values.some((v) => isShare(v.summary))) out.shareOf = model.shareOf ?? 'column';
  return out;
}
