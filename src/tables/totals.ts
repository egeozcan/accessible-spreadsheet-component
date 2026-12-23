/** The functions a totals row offers, as the `SUBTOTAL` formulas they are stored as. */
import type { SheetTable } from '../types.js';
import { formatStruct } from '../engine/parser.js';

export type TableTotal = 'none' | 'sum' | 'average' | 'count' | 'countNumbers' | 'max' | 'min' | 'stdDev' | 'var';

/** The 1xx codes leave out rows hidden by the filter or by hand, as Excel's totals do. */
const CODES: Record<Exclude<TableTotal, 'none'>, number> = {
  sum: 109,
  average: 101,
  count: 103,
  countNumbers: 102,
  max: 104,
  min: 105,
  stdDev: 107,
  var: 110,
};

export const TABLE_TOTALS = ['none', ...Object.keys(CODES)] as readonly TableTotal[];

/** What to store in the totals cell of a column. */
export function totalFormula(table: Pick<SheetTable, 'name'>, column: string, total: TableTotal): string {
  if (total === 'none') return '';
  return `=SUBTOTAL(${CODES[total]},${table.name}${formatStruct({ items: [], from: column, to: column })})`;
}

/** Which total a totals cell holds; `'custom'` for a formula or text of the user's own. */
export function totalOf(table: Pick<SheetTable, 'name'>, column: string, rawValue: string): TableTotal | 'custom' {
  if (rawValue === '') return 'none';
  return TABLE_TOTALS.find((total) => total !== 'none' && totalFormula(table, column, total) === rawValue) ?? 'custom';
}
