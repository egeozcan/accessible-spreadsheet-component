/** Structured references: which cells `[[#Headers],[Amount]]` of a table are. Parsing them is in `engine/parser.ts`. */
import type { SelectionRange, SheetTable } from '../types.js';
import type { StructRef } from '../engine/parser.js';
import { foldCase } from '../engine/values.js';
import { dataRows } from './table.js';

/** A table as far as references to it are concerned. */
export interface TableShape extends Pick<SheetTable, 'range' | 'totalsRow'> {
  columns: readonly string[];
}

/** The position of a column by name, ignoring case, or -1. */
export function columnIndex(columns: readonly string[], name: string): number {
  const key = foldCase(name);
  return columns.findIndex((c) => foldCase(c) === key);
}

/**
 * The cells a structured reference names, or the error it gives: `#REF!` for
 * a column or a totals row the table doesn't have, `#VALUE!` for "this row"
 * (`@`) outside the data rows.
 *
 * @param row - The row of the formula, when it is on the table's sheet; else null
 */
export function resolveStruct(ref: StructRef, table: TableShape, row: number | null): SelectionRange | '#REF!' | '#VALUE!' {
  const { start, end } = table.range;
  let from = start.col;
  let to = end.col;
  if (ref.from !== undefined) {
    const a = columnIndex(table.columns, ref.from);
    const b = ref.to === undefined ? a : columnIndex(table.columns, ref.to);
    if (a < 0 || b < 0) return '#REF!';
    from = start.col + Math.min(a, b);
    to = start.col + Math.max(a, b);
  }
  const { first, last } = dataRows(table);
  const parts = ref.items.length > 0 ? ref.items : (['data'] as const);
  let top = Infinity;
  let bottom = -Infinity;
  let rows = 0;
  const add = (a: number, b: number) => {
    top = Math.min(top, a);
    bottom = Math.max(bottom, b);
    rows += b - a + 1;
  };
  for (const part of parts) {
    switch (part) {
      case 'all':
        add(start.row, end.row);
        break;
      case 'data':
        add(first, last);
        break;
      case 'headers':
        add(start.row, start.row);
        break;
      case 'totals':
        if (!table.totalsRow) return '#REF!';
        add(end.row, end.row);
        break;
      case 'row':
        if (row === null || row < first || row > last) return '#VALUE!';
        add(row, row);
        break;
    }
  }
  // Header and totals without the data between them is no rectangle
  if (bottom - top + 1 > rows) return '#REF!';
  return { start: { row: top, col: from }, end: { row: bottom, col: to } };
}
