/**
 * What a user does with tables, as commands: each works out its operations
 * on the workbook as it is when it is made. They name tables by id and
 * columns by name, so they still mean the same after a co-editor moved the
 * table; the few that hold cells of their own follow them (`follow()`).
 */
import type { CellCoord, CellFormat, ConditionalFormatRule, SelectionRange, SheetTable, TableStyle } from '../types.js';
import type { CellWrite, Operation, RenameTableColumnOperation } from '../collab/operation-types.js';
import { foldCase } from '../engine/values.js';
import { findObject, inRange, moveRange, rangesOverlap, sameRange } from '../objects/collection.js';
import type { Command, SheetView, WorkbookView } from '../objects/command.js';
import { type StructureChange, shiftFormulaReferences, shiftIndex } from '../utils/references.js';
import { columnNames, headerText, headerValue } from './columns.js';
import { removedTable, tableColumns, tableSheet } from './operations.js';
import { columnIndex } from './structured-refs.js';
import { TABLES, dataRows } from './table.js';
import { type TableTotal, totalFormula } from './totals.js';

const at = (row: number, col: number) => `${row}:${col}`;

/** Why a range can't be (or become) a table. */
export type TableRangeProblem = 'outside' | 'tooSmall' | 'overlap' | 'merged' | 'spill' | 'tooMany';

/** What stands in the way of a table at `range`, or null. `except` is the table being resized. */
export function tableRangeProblem(
  view: WorkbookView,
  sheetId: string,
  range: SelectionRange,
  totalsRow = false,
  except?: string
): TableRangeProblem | null {
  const sheet = view.sheet(sheetId);
  if (!sheet || range.end.row >= sheet.rows || range.end.col >= sheet.cols) return 'outside';
  if (range.end.row - range.start.row < (totalsRow ? 2 : 1)) return 'tooSmall';
  const { tables, merges } = sheet.objects();
  if (tables.some((t) => t.id !== except && rangesOverlap(t.range, range))) return 'overlap';
  if (merges.some((m) => rangesOverlap(m.range, range))) return 'merged';
  if (except === undefined && tables.length >= TABLES.limit) return 'tooMany';
  const old = except === undefined ? undefined : findObject(tables, except)?.range;
  for (let row = range.start.row; row <= range.end.row; row++) {
    for (let col = range.start.col; col <= range.end.col; col++) {
      if (old && inRange(old, row, col)) continue;
      if (view.isSpill(sheetId, { row, col })) return 'spill';
    }
  }
  return null;
}

/** Whether cells hold nothing: no value and no spilled one. */
export function isBlankRange(view: WorkbookView, sheet: SheetView, range: SelectionRange): boolean {
  for (let row = range.start.row; row <= range.end.row; row++) {
    for (let col = range.start.col; col <= range.end.col; col++) {
      if ((sheet.cell(at(row, col))?.rawValue ?? '') !== '' || view.isSpill(sheet.id, { row, col })) return false;
    }
  }
  return true;
}

export function columnsOf(sheet: SheetView, table: Pick<SheetTable, 'range'>): string[] {
  return tableColumns(table, (row, col) => sheet.cell(at(row, col)));
}

/** A command on one table, found by its id. */
function onTable(
  sheetId: string,
  tableId: string,
  plan: (sheet: SheetView, table: SheetTable, view: WorkbookView) => Operation[] | null,
  more: Partial<Command> = {}
): Command {
  return {
    ...more,
    sheet: sheetId,
    plan(view) {
      const sheet = view.sheet(sheetId);
      const table = sheet && findObject(sheet.objects().tables, tableId);
      return table ? plan(sheet, table, view) : null;
    },
  };
}

function writeCells(sheet: string, cells: CellWrite[]): Operation[] {
  return cells.length > 0 ? [{ type: 'setCells', sheet, cells }] : [];
}

/** Header cells as the text that names their columns: blank ones get a name, dates and formulas become text. */
function headerWrites(view: WorkbookView, sheet: SheetView, range: SelectionRange): CellWrite[] {
  const { row } = range.start;
  const headers: Array<{ rawValue: string; format?: CellFormat } | undefined> = [];
  for (let col = range.start.col; col <= range.end.col; col++) {
    const cell = sheet.cell(at(row, col));
    const formula = cell?.rawValue.startsWith('=') && headerText(cell) === '';
    headers.push(formula ? { rawValue: headerValue(view.shown(sheet.id, { row, col })?.text ?? '') } : cell);
  }
  return columnNames(headers).flatMap((name, i) => {
    const key = at(row, range.start.col + i);
    const value = headerValue(name);
    return value === (sheet.cell(key)?.rawValue ?? '') ? [] : [{ key, value }];
  });
}

/** Make a table of a range whose first row holds the column names. */
export function createTable(sheetId: string, table: SheetTable): Command {
  return {
    sheet: sheetId,
    plan(view) {
      const sheet = view.sheet(sheetId);
      if (!sheet || tableRangeProblem(view, sheetId, table.range, table.totalsRow) || view.isNameTaken(table.name)) return null;
      return [{ type: 'setTable', sheet: sheetId, table }, ...writeCells(sheetId, headerWrites(view, sheet, table.range))];
    },
    follow(sheet, change) {
      if (sheet !== sheetId) return this;
      const moved = TABLES.adjust(table, change, '');
      return moved && createTable(sheetId, moved);
    },
  };
}

/** The formula of a cell as it would be in another row of its column. */
function formulaInRow(formula: string, from: number, to: number): string {
  return shiftFormulaReferences(formula, to - from, 0);
}

/** How many rows of a long table are looked at to tell whether a column is calculated */
const SAMPLE = 200;

/**
 * The formula of a calculated column, as its last data row has it: the one
 * more than half of the data cells hold (relative to their row), or null.
 * Worked out from the cells each time; nothing about it is stored.
 */
export function calculatedColumn(sheet: SheetView, table: SheetTable, col: number, skip?: number): string | null {
  const { first, last } = dataRows(table);
  const step = Math.max(1, Math.ceil((last - first + 1) / SAMPLE));
  const counts = new Map<string, number>();
  let looked = 0;
  for (let row = last; row >= first; row -= step) {
    if (row === skip) continue;
    looked++;
    const raw = sheet.cell(at(row, col))?.rawValue ?? '';
    if (!raw.startsWith('=')) continue;
    const formula = formulaInRow(raw, row, last);
    counts.set(formula, (counts.get(formula) ?? 0) + 1);
  }
  for (const [formula, n] of counts) if (n > looked / 2) return formula;
  return null;
}

/** What new data rows get from the last one before them: formats where they have none, and calculated columns' formulas. */
function rowWrites(sheet: SheetView, table: SheetTable, rows: number[], like: number): CellWrite[] {
  const cells: CellWrite[] = [];
  const { last } = dataRows(table);
  for (let col = table.range.start.col; col <= table.range.end.col; col++) {
    const formula = calculatedColumn(sheet, table, col);
    const format = sheet.cell(at(like, col))?.format;
    for (const row of rows) {
      const cell = sheet.cell(at(row, col));
      const write: CellWrite = { key: at(row, col) };
      if (formula !== null && (cell?.rawValue ?? '') === '') write.value = formulaInRow(formula, last, row);
      if (format && !cell?.format) write.format = { ...format };
      if (write.value !== undefined || write.format) cells.push(write);
    }
  }
  return cells;
}

/** Conditional formats and sparklines that ended with the table's last data row, down to its new one. */
function grownRules(sheet: SheetView, table: SheetTable, last: number): Operation[] {
  const { first, last: was } = dataRows(table);
  const ended = (r: SelectionRange) =>
    r.end.row === was && r.start.row >= first && r.start.col >= table.range.start.col && r.end.col <= table.range.end.col;
  const grow = (r: SelectionRange): SelectionRange => ({ start: r.start, end: { row: last, col: r.end.col } });
  const ops: Operation[] = [];
  const rules = sheet.rules();
  if (rules.some((rule) => ended(rule.range))) {
    const grown: ConditionalFormatRule[] = rules.map((rule) => (ended(rule.range) ? { ...rule, range: grow(rule.range) } : rule));
    ops.push({ type: 'setConditionalFormats', sheet: sheet.id, rules: grown });
  }
  for (const sparkline of sheet.objects().sparklines) {
    if (!ended(sparkline.range)) continue;
    ops.push({ type: 'setObject', sheet: sheet.id, list: 'sparklines', object: { ...sparkline, range: grow(sparkline.range) } });
  }
  return ops;
}

/**
 * Make a table reach a cell below or beside it that was filled in. When it
 * reaches it by the time this is made (a co-editor filled the same row),
 * nothing is left to do.
 */
export function growTableTo(sheetId: string, tableId: string, to: CellCoord): Command {
  return {
    ...onTable(sheetId, tableId, (sheet, table, view) => {
      const { start, end } = table.range;
      if (to.row > end.row && table.totalsRow) return null;
      return resizeOperations(view, sheet, table, { start, end: { row: Math.max(end.row, to.row), col: Math.max(end.col, to.col) } });
    }),
    automatic: true,
    follow(sheet, change) {
      if (sheet !== sheetId) return this;
      const row = change.axis === 'row' ? shiftIndex(to.row, change) : to.row;
      const col = change.axis === 'col' ? shiftIndex(to.col, change) : to.col;
      return row === null || col === null ? null : growTableTo(sheetId, tableId, { row, col });
    },
  };
}

/** Give a table without a totals row more rows, if the one below it is free, or more columns on its right. */
export function growTable(sheetId: string, tableId: string, by: { rows?: number; cols?: number }): Command {
  return onTable(sheetId, tableId, (sheet, table, view) => {
    const { rows = 0, cols = 0 } = by;
    if (rows > 0 && (table.totalsRow || !totalsRowIsFree(view, sheet, table))) return null;
    const { start, end } = table.range;
    return resizeOperations(view, sheet, table, { start, end: { row: end.row + rows, col: end.col + cols } });
  });
}

/** Give a table another range, with the same header row. */
export function resizeTable(sheetId: string, tableId: string, range: SelectionRange): Command {
  return {
    ...onTable(sheetId, tableId, (sheet, table, view) =>
      resizeProblem(view, sheetId, table, range) ? null : resizeOperations(view, sheet, table, range)
    ),
    follow(sheet, change) {
      if (sheet !== sheetId) return this;
      const moved = moveRange(range, change);
      return moved && resizeTable(sheetId, tableId, moved);
    },
  };
}

export function resizeProblem(
  view: WorkbookView,
  sheetId: string,
  table: SheetTable,
  range: SelectionRange
): TableRangeProblem | 'headerRow' | 'totalsRow' | null {
  if (range.start.row !== table.range.start.row || !rangesOverlap(range, table.range)) return 'headerRow';
  if (table.totalsRow && range.end.row !== table.range.end.row) return 'totalsRow';
  return tableRangeProblem(view, sheetId, range, table.totalsRow, table.id);
}

function resizeOperations(view: WorkbookView, sheet: SheetView, table: SheetTable, range: SelectionRange): Operation[] | null {
  if (sameRange(range, table.range) || tableRangeProblem(view, sheet.id, range, table.totalsRow, table.id)) return null;
  const next: SheetTable = { ...table, range };
  const ops: Operation[] = [{ type: 'setTable', sheet: sheet.id, table: next }];
  const cells = headerWrites(view, sheet, range);
  const was = dataRows(table).last;
  const { last } = dataRows(next);
  if (last > was) {
    const rows = Array.from({ length: last - was }, (_, i) => was + 1 + i);
    cells.push(...rowWrites(sheet, table, rows, was));
    ops.push(...grownRules(sheet, table, last));
  }
  return [...ops, ...writeCells(sheet.id, cells)];
}

/** New data rows (a sheet row was inserted in the table): formats and calculated columns. Extras, so refused cells stay as they are. */
export function fillNewRows(sheetId: string, tableId: string, change: StructureChange): Command {
  return onTable(
    sheetId,
    tableId,
    (sheet, table) => {
      const { first, last } = dataRows(table);
      const rows: number[] = [];
      for (let row = Math.max(first, change.index); row <= Math.min(last, change.index + change.count - 1); row++) rows.push(row);
      if (rows.length === 0) return null;
      const like = rows[0] > first ? rows[0] - 1 : rows[rows.length - 1] + 1;
      const cells = rowWrites(sheet, table, rows, like);
      return cells.length > 0 ? writeCells(sheetId, cells) : null;
    },
    { optionalCells: true }
  );
}

/** Whether a formula entered in a cell makes (or changes) a calculated column: the rest of the column is empty, or held one formula. */
export function startsCalculatedColumn(sheet: SheetView, table: SheetTable, cell: CellCoord, before: string): boolean {
  const { first, last } = dataRows(table);
  if (last === first || cell.row < first || cell.row > last) return false;
  const old = before.startsWith('=') ? before : null;
  for (let row = first; row <= last; row++) {
    if (row === cell.row) continue;
    const raw = sheet.cell(at(row, cell.col))?.rawValue ?? '';
    if (raw !== (old === null ? '' : formulaInRow(old, cell.row, row))) return false;
  }
  return true;
}

/** Fill a table's column with the formula in one of its cells. */
export function fillColumn(sheetId: string, cell: CellCoord): Command {
  return {
    sheet: sheetId,
    optionalCells: true,
    plan(view) {
      const sheet = view.sheet(sheetId);
      const table = sheet?.objects().tables.find((t) => inRange(t.range, cell.row, cell.col));
      const formula = sheet?.cell(at(cell.row, cell.col))?.rawValue ?? '';
      if (!sheet || !table || !formula.startsWith('=')) return null;
      const { first, last } = dataRows(table);
      const cells: CellWrite[] = [];
      for (let row = first; row <= last; row++) {
        const value = formulaInRow(formula, cell.row, row);
        if (row !== cell.row && value !== (sheet.cell(at(row, cell.col))?.rawValue ?? '')) cells.push({ key: at(row, cell.col), value });
      }
      return cells.length > 0 ? writeCells(sheetId, cells) : null;
    },
    follow(sheet, change) {
      if (sheet !== sheetId) return this;
      const moved = shiftIndex(change.axis === 'row' ? cell.row : cell.col, change);
      return moved === null ? null : fillColumn(sheetId, change.axis === 'row' ? { ...cell, row: moved } : { ...cell, col: moved });
    },
  };
}

/** The row a totals row would take, when it is free. */
export function totalsRowIsFree(view: WorkbookView, sheet: SheetView, table: SheetTable): boolean {
  const { start, end } = table.range;
  const row = end.row + 1;
  const range = { start: { row, col: start.col }, end: { row, col: end.col } };
  const { tables, merges } = sheet.objects();
  // Merged cells can't be in a table, blank or not
  return row < sheet.rows && ![...tables, ...merges].some((other) => rangesOverlap(other.range, range)) && isBlankRange(view, sheet, range);
}

/** Turn the totals row on (with a label and a total of the last column, as Excel does) or off. */
export function setTotalsRow(sheetId: string, tableId: string, on: boolean, label: string): Command {
  return onTable(sheetId, tableId, (sheet, table, view) => {
    if (table.totalsRow === on) return null;
    const { start, end } = table.range;
    if (!on) {
      const cells: CellWrite[] = [];
      for (let col = start.col; col <= end.col; col++) {
        const cell = sheet.cell(at(end.row, col));
        if (cell) cells.push({ key: at(end.row, col), value: '', ...(cell.format ? { format: null } : {}) });
      }
      const range = { start, end: { row: end.row - 1, col: end.col } };
      return [{ type: 'setTable', sheet: sheetId, table: { ...table, range, totalsRow: false } }, ...writeCells(sheetId, cells)];
    }
    if (!totalsRowIsFree(view, sheet, table)) return null;
    const row = end.row + 1;
    const cells: CellWrite[] = [];
    if (end.col > start.col) cells.push({ key: at(row, start.col), value: headerValue(label) });
    const numbers = view.shown(sheetId, { row: dataRows(table).last, col: end.col })?.type === 'number';
    cells.push(totalWrite(sheet, table, end.col, row, numbers ? 'sum' : 'count'));
    const range = { start, end: { row, col: end.col } };
    return [{ type: 'setTable', sheet: sheetId, table: { ...table, range, totalsRow: true } }, ...writeCells(sheetId, cells)];
  });
}

function totalWrite(sheet: SheetView, table: SheetTable, col: number, row: number, total: TableTotal): CellWrite {
  const name = columnsOf(sheet, table)[col - table.range.start.col];
  const write: CellWrite = { key: at(row, col), value: totalFormula(table, name, total) };
  // A sum of prices is a price; a count is a plain number
  const format = sheet.cell(at(dataRows(table).last, col))?.format?.numberFormat;
  if (format && !total.startsWith('count') && total !== 'none' && !sheet.cell(at(row, col))?.format) write.format = { numberFormat: { ...format } };
  return write;
}

/** What the totals row says for a column. */
export function setTotal(sheetId: string, tableId: string, column: string, total: TableTotal): Command {
  const plan = (sheet: SheetView, table: SheetTable) => {
    const i = columnIndex(columnsOf(sheet, table), column);
    if (i < 0 || !table.totalsRow) return null;
    return writeCells(sheetId, [totalWrite(sheet, table, table.range.start.col + i, table.range.end.row, total)]);
  };
  return onTable(sheetId, tableId, plan, { renamed: (op) => setTotal(sheetId, tableId, nameAfter(op, tableId, column), total) });
}

/** A column's name after a column was renamed. */
function nameAfter(op: RenameTableColumnOperation, tableId: string, column: string): string {
  return op.table === tableId && foldCase(op.from) === foldCase(column) ? op.to : column;
}

/**
 * Give columns other names, in their header cells and in every formula. A
 * name another column has gets a number, a blank one the default name.
 */
export function renameColumns(sheetId: string, tableId: string, names: ReadonlyArray<{ from: string; to: string }>): Command {
  const plan = (sheet: SheetView, table: SheetTable) => {
    const current = columnsOf(sheet, table);
    const wanted = [...current];
    for (const { from, to } of names) {
      const i = columnIndex(current, from);
      if (i >= 0) wanted[i] = to;
    }
    const same = (a: string, b: string) => foldCase(a) === foldCase(b);
    const changed = wanted.map((name, i) => name !== current[i]);
    // Columns that keep their name have the first right to it
    const target = [...current];
    const claimed = new Set(current.filter((_, i) => !changed[i]).map(foldCase));
    const numbers = new Map<string, number>();
    wanted.forEach((text, i) => {
      if (!changed[i]) return;
      const base = headerText({ rawValue: headerValue(text) }) || `Column${i + 1}`;
      let name = base;
      let n = numbers.get(foldCase(base)) ?? 2;
      while (claimed.has(foldCase(name))) name = `${base}${n++}`;
      numbers.set(foldCase(base), n);
      claimed.add(foldCase(name));
      target[i] = name;
    });
    const ops: RenameTableColumnOperation[] = [];
    const now = [...current];
    const rename = (column: number, to: string) => {
      ops.push({ type: 'renameTableColumn', sheet: sheetId, table: tableId, tableName: table.name, range: table.range, column, from: now[column], to });
      now[column] = to;
    };
    const waiting = new Set(target.flatMap((name, i) => (name !== current[i] ? [i] : [])));
    while (waiting.size > 0) {
      const free = [...waiting].find((i) => !now.some((name, j) => j !== i && same(name, target[i])));
      if (free === undefined) {
        // Names going round in a circle: one steps aside
        const [i] = waiting;
        let aside = `${now[i]}_`;
        while (now.some((name) => same(name, aside)) || target.some((name) => same(name, aside))) aside += '_';
        rename(i, aside);
        continue;
      }
      rename(free, target[free]);
      waiting.delete(free);
    }
    return ops.length > 0 ? ops : null;
  };
  return onTable(sheetId, tableId, plan, {
    renamed: (op) => renameColumns(sheetId, tableId, names.map(({ from, to }) => ({ from: nameAfter(op, tableId, from), to }))),
  });
}

export function renameTable(sheetId: string, tableId: string, to: string): Command {
  return onTable(sheetId, tableId, (_sheet, table, view) => {
    if (table.name === to || (foldCase(table.name) !== foldCase(to) && view.isNameTaken(to))) return null;
    return [{ type: 'renameTable', sheet: sheetId, table: tableId, from: table.name, to }];
  });
}

export function styleTable(sheetId: string, tableId: string, style: Partial<TableStyle>): Command {
  return onTable(sheetId, tableId, (_sheet, table) => [
    { type: 'setTable', sheet: sheetId, table: { ...table, style: { ...table.style, ...style } } },
  ]);
}

/** Turn a table into plain cells; formulas that use it get plain references. */
export function convertToRange(sheetId: string, tableId: string): Command {
  return onTable(sheetId, tableId, (sheet, table) => [
    { type: 'removeTable', sheet: sheetId, table: tableId, was: removedTable(table, tableSheet(sheet)) },
  ]);
}
