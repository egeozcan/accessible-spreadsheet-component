/**
 * What the table operations do to a workbook, in one place for the grid,
 * `applyOperations()` and the transforms of `collab/operations.ts`: each
 * asks `applyTableOperation()` for the tables, the filter, the header cell
 * and the formula rewrite, and carries them out on its own data.
 */
import type { SelectionRange, SheetTable } from '../types.js';
import type { Operation, RemovedTable, TableOperation } from '../collab/operation-types.js';
import { foldCase } from '../engine/values.js';
import { findObject, inRange, moveRange, rangesOverlap, sameRange, withObject, withoutObject } from '../objects/collection.js';
import type { SheetView } from '../objects/command.js';
import { type StructureChange, shiftIndex } from '../utils/references.js';
import { type HeaderCell, columnNames, headerValue } from './columns.js';
import { type FormulaCell, renameColumnInFormula, renameTableInFormula, structsToReferences } from './rewrite.js';
import { columnIndex } from './structured-refs.js';
import { DEFAULT_TABLE_STYLE, TABLES, headerAndData } from './table.js';

/** The sheet a table operation is on, as it is before the operation. */
export interface TableSheet {
  name: string;
  rows: number;
  cols: number;
  tables: readonly SheetTable[];
  /** The filter's range, if the sheet has a filter */
  filter: SelectionRange | null;
  cell(row: number, col: number): HeaderCell | undefined;
}

/** A rewrite of every formula of the workbook. */
export interface FormulaRewrite {
  /** Whether a formula could be changed: a quick test before the real one */
  mentions(formula: string): boolean;
  /** @param at - The cell the formula is in or is written for; null for a defined name or a chart */
  rewrite(formula: string, at: FormulaCell | null): string;
}

export interface TableChange {
  /** The sheet's tables afterwards */
  tables: readonly SheetTable[];
  /** The filter's new range, when it follows the table */
  filter?: SelectionRange;
  /** A header cell to write */
  header?: { row: number; col: number; rawValue: string };
  formulas?: FormulaRewrite;
}

/** A sheet as the table operations see it. */
export function tableSheet(sheet: SheetView): TableSheet {
  return {
    name: sheet.name,
    rows: sheet.rows,
    cols: sheet.cols,
    tables: sheet.objects().tables,
    filter: sheet.filter(),
    cell: (row, col) => sheet.cell(`${row}:${col}`),
  };
}

/** The column names of a table on a sheet. */
export function tableColumns(table: Pick<SheetTable, 'range'>, cell: TableSheet['cell']): string[] {
  const { start, end } = table.range;
  const headers: Array<HeaderCell | undefined> = [];
  for (let c = start.col; c <= end.col; c++) headers.push(cell(start.row, c));
  return columnNames(headers);
}

/**
 * The headers of columns that were inserted into tables, to be written with
 * the insertion: a name worked out from where the column is would pass to
 * another column with the next insertion. `cell` reads the sheet as it is
 * after the change.
 */
export function insertedHeaders(
  tables: readonly SheetTable[],
  change: StructureChange,
  cell: TableSheet['cell']
): Array<{ row: number; col: number; rawValue: string }> {
  if (change.axis !== 'col' || change.kind !== 'insert') return [];
  const [first, last] = [change.index, change.index + change.count - 1];
  return tables.flatMap(({ range }) => {
    const { start, end } = range;
    if (first <= start.col || last >= end.col) return [];
    const inserted = (col: number) => col >= first && col <= last;
    const names = tableColumns({ range }, (row, col) => (inserted(col) ? undefined : cell(row, col)));
    return names.flatMap((name, i) => (inserted(start.col + i) ? [{ row: start.row, col: start.col + i, rawValue: headerValue(name) }] : []));
  });
}

/** What `removeTable` has to say about a table. */
export function removedTable(table: SheetTable, sheet: Pick<TableSheet, 'name' | 'cell'>): RemovedTable {
  const { name, range, totalsRow } = table;
  return {
    name,
    sheetName: sheet.name,
    range: { start: { ...range.start }, end: { ...range.end } },
    totalsRow,
    columns: tableColumns(table, sheet.cell),
  };
}

/** The formula rewrite of an operation on the sheet called `sheetName`; none for `setTable`. */
export function formulaRewrite(op: TableOperation, sheetName: string): FormulaRewrite | undefined {
  /** Brackets without a name mean the table the formula is in */
  const isInside = (at: FormulaCell | null, range: SelectionRange): boolean =>
    at !== null && at.row !== undefined && at.col !== undefined && foldCase(at.sheet) === foldCase(sheetName) && inRange(range, at.row, at.col);
  const using = (name: string): ((formula: string) => boolean) => {
    const key = foldCase(name);
    return (formula) => formula.includes('[') || foldCase(formula).includes(key);
  };
  switch (op.type) {
    case 'setTable':
      return undefined;
    case 'renameTable':
      return op.from === op.to
        ? undefined
        : { mentions: using(op.from), rewrite: (formula) => renameTableInFormula(formula, op.from, op.to) };
    case 'renameTableColumn':
      return {
        mentions: using(op.tableName),
        rewrite: (formula, at) => renameColumnInFormula(formula, op.tableName, op.from, op.to, isInside(at, op.range)),
      };
    case 'removeTable':
      return { mentions: using(op.was.name), rewrite: (formula, at) => structsToReferences(formula, op.was, at) };
  }
}

/**
 * Finds the formulas that operations which give tables or columns a name
 * concern: those that use the old one (they are rewritten, and undoing that
 * would not give back how they were typed, `=SUM(sales[amount])`) or have
 * the new one already. Null when the operations name nothing. `known` tells
 * the tables there are.
 */
export function usesNamesOf(ops: readonly Operation[], known: (id: string) => boolean): ((formula: string) => boolean) | null {
  const names: string[] = [];
  // A column is only ever named in brackets, perhaps with escapes, or without its table: `=[@Amount]`
  let brackets = false;
  for (const op of ops) {
    if (op.type === 'setTable' && !known(op.table.id)) {
      brackets = true;
      names.push(foldCase(op.table.name));
    } else if (op.type === 'renameTable') names.push(foldCase(op.from), foldCase(op.to));
    else if (op.type === 'renameTableColumn') brackets = true;
  }
  if (names.length === 0 && !brackets) return null;
  return (formula) => {
    if (!formula.startsWith('=')) return false;
    if (brackets && formula.includes('[')) return true;
    const text = foldCase(formula);
    return names.some((name) => text.includes(name));
  };
}

/**
 * What an operation changes, or why it does not apply (then it is skipped,
 * by everyone alike).
 *
 * @param taken - Whether a name is a defined name or another table's, anywhere in the workbook
 */
export function applyTableOperation(op: TableOperation, sheet: TableSheet, taken: (name: string) => boolean): TableChange | string {
  if (op.type === 'setTable') {
    const { table } = op;
    const { end } = table.range;
    const before = findObject(sheet.tables, table.id);
    if (end.row >= sheet.rows || end.col >= sheet.cols) return `the range of table "${table.name}" is outside the sheet`;
    if (sheet.tables.some((t) => t.id !== table.id && rangesOverlap(t.range, table.range))) return `table "${table.name}" would overlap another table`;
    if (!(before && foldCase(before.name) === foldCase(table.name)) && taken(table.name)) return `there is already a name "${table.name}"`;
    const change: TableChange = { tables: withObject(sheet.tables, table) };
    // A filter on exactly the table's header and data stays on them
    if (before && sheet.filter && sameRange(sheet.filter, headerAndData(before))) {
      const range = headerAndData(table);
      if (!sameRange(range, sheet.filter)) change.filter = range;
    }
    return change;
  }
  const table = findObject(sheet.tables, op.table);
  if (!table) return `there is no table "${op.table}"`;
  const formulas = formulaRewrite(op, sheet.name);
  switch (op.type) {
    case 'removeTable':
      return { tables: withoutObject(sheet.tables, op.table), formulas };
    case 'renameTable':
      if (foldCase(op.to) !== foldCase(table.name) && taken(op.to)) return `there is already a name "${op.to}"`;
      return { tables: withObject(sheet.tables, { ...table, name: op.to }), formulas };
    case 'renameTableColumn': {
      const { start, end } = table.range;
      const col = start.col + op.column;
      const names = tableColumns(table, sheet.cell);
      if (col > end.col) return `table "${table.name}" has no column ${op.column + 1}`;
      const other = columnIndex(names, op.to);
      if (other >= 0 && other !== op.column) return `table "${table.name}" already has a column "${op.to}"`;
      return { tables: sheet.tables, header: { row: start.row, col, rawValue: headerValue(op.to) }, formulas };
    }
  }
}

/** The operation that undoes one, apart from the formulas a removal rewrote. `sheet` is as it was before `op`. */
export function invertTableOperation(op: TableOperation, sheet: TableSheet): TableOperation | null {
  switch (op.type) {
    case 'setTable': {
      const before = findObject(sheet.tables, op.table.id);
      if (before) return { type: 'setTable', sheet: op.sheet, table: before };
      return { type: 'removeTable', sheet: op.sheet, table: op.table.id, was: removedTable(op.table, sheet) };
    }
    case 'removeTable': {
      const table = findObject(sheet.tables, op.table);
      return table ? { type: 'setTable', sheet: op.sheet, table } : null;
    }
    case 'renameTable':
    case 'renameTableColumn':
      return { ...op, from: op.to, to: op.from };
  }
}

/**
 * A recorded operation (in the undo history) after rows or columns of its
 * sheet were inserted or deleted, or null when what it is about is gone.
 */
export function moveTableOperation(op: TableOperation, change: StructureChange, sheetName: string): TableOperation | null {
  switch (op.type) {
    case 'setTable': {
      const table = TABLES.adjust(op.table, change, sheetName);
      return table && (table === op.table ? op : { ...op, table });
    }
    case 'removeTable': {
      const moved = TABLES.adjust({ id: op.table, name: op.was.name, range: op.was.range, totalsRow: op.was.totalsRow, style: DEFAULT_TABLE_STYLE }, change, sheetName);
      if (!moved) return null;
      let { columns } = op.was;
      if (change.axis === 'col') {
        const { start } = op.was.range;
        const after = new Array<string | undefined>(moved.range.end.col - moved.range.start.col + 1).fill(undefined);
        columns.forEach((name, i) => {
          const col = shiftIndex(start.col + i, change);
          if (col !== null) after[col - moved.range.start.col] = name;
        });
        columns = after.map((name, i) => name ?? `Column${i + 1}`);
      }
      return { ...op, was: { ...op.was, range: moved.range, totalsRow: moved.totalsRow, columns } };
    }
    case 'renameTable':
      return op;
    case 'renameTableColumn': {
      const range = moveRange(op.range, change);
      if (!range) return null;
      if (change.axis === 'row') return range === op.range ? op : { ...op, range };
      const col = shiftIndex(op.range.start.col + op.column, change);
      return col === null ? null : { ...op, range, column: col - range.start.col };
    }
  }
}

/** The name in a recorded `setTable` or `removeTable`, after the table was renamed. */
export function renameInTableOperation(op: TableOperation, by: TableOperation): TableOperation {
  if (by.type === 'renameTable') {
    if (op.type === 'setTable' && op.table.id === by.table && op.table.name === by.from) return { ...op, table: { ...op.table, name: by.to } };
    if (op.type === 'removeTable' && op.table === by.table && op.was.name === by.from) return { ...op, was: { ...op.was, name: by.to } };
    if (op.type === 'renameTableColumn' && op.table === by.table && op.tableName === by.from) return { ...op, tableName: by.to };
  }
  if (by.type === 'renameTableColumn' && op.type === 'removeTable' && op.table === by.table) {
    const { columns } = op.was;
    if (columns[by.column] === by.from) return { ...op, was: { ...op.was, columns: columns.map((c, i) => (i === by.column ? by.to : c)) } };
  }
  return op;
}

/**
 * A filter on exactly a table's header and data, after rows or columns
 * changed: the table's new header and data, also where a row went in between
 * its last data row and its totals. Null when the filter is on no table.
 */
export function filterOnTable(filter: SelectionRange, before: readonly SheetTable[], after: readonly SheetTable[]): SelectionRange | null {
  const id = before.find((t) => sameRange(headerAndData(t), filter))?.id;
  const table = after.find((t) => t.id === id);
  return table ? headerAndData(table) : null;
}
