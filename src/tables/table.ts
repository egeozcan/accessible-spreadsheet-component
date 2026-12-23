/** Tables as stored: checking, moving with their rows and columns, names, and which rows are what. */
import type { SelectionRange, SheetTable, TableStyle, TableStyleName } from '../types.js';
import { isValidName } from '../engine/parser.js';
import { foldCase } from '../engine/values.js';
import { field, isRecord, moveRange } from '../objects/collection.js';
import { type NormalizeContext, type ObjectKind, isObjectId } from '../objects/kind.js';
import { type StructureChange, shiftIndex } from '../utils/references.js';

export const TABLE_STYLE_NAMES: readonly TableStyleName[] = ['plain', 'blue', 'green', 'orange', 'purple', 'grey'];

export const DEFAULT_TABLE_STYLE: Readonly<TableStyle> = Object.freeze({
  name: 'blue',
  bandedRows: true,
  bandedColumns: false,
  firstColumn: false,
  lastColumn: false,
});

/** Whether text can name a table: the rules of a defined name, at most 255 characters. */
export function isTableName(name: unknown): name is string {
  return typeof name === 'string' && name.length <= 255 && isValidName(name);
}

/** The first of `Table1`, `Table2`, … that is not taken. */
export function nextTableName(prefix: string, taken: (name: string) => boolean): string {
  let n = 1;
  while (taken(`${prefix}${n}`)) n++;
  return `${prefix}${n}`;
}

/** The first and last data row of a table. */
export function dataRows(table: Pick<SheetTable, 'range' | 'totalsRow'>): { first: number; last: number } {
  return { first: table.range.start.row + 1, last: table.range.end.row - (table.totalsRow ? 1 : 0) };
}

/** Header and data rows, without the totals: what a filter on a table covers. */
export function headerAndData(table: Pick<SheetTable, 'range' | 'totalsRow'>): SelectionRange {
  const { start, end } = table.range;
  return { start: { ...start }, end: { row: dataRows(table).last, col: end.col } };
}

/** Which part of a table a row is, or null when it is outside it. */
export function rowPart(table: Pick<SheetTable, 'range' | 'totalsRow'>, row: number): 'header' | 'data' | 'totals' | null {
  const { start, end } = table.range;
  if (row < start.row || row > end.row) return null;
  if (row === start.row) return 'header';
  return table.totalsRow && row === end.row ? 'totals' : 'data';
}

export function sameTableName(a: string, b: string): boolean {
  return foldCase(a) === foldCase(b);
}

function normalize(input: unknown, ctx: NormalizeContext): SheetTable | null {
  const { path, problem } = ctx;
  if (!isRecord(input)) return problem(path, 'must be an object'), null;
  const id = field(input, 'id');
  if (!isObjectId(id)) return problem(`${path}.id`, 'must be 1 to 64 letters, digits, _ or -'), null;
  const name = field(input, 'name');
  if (!isTableName(name)) return problem(`${path}.name`, 'is not a valid name'), null;
  const range = ctx.check.range(field(input, 'range'), `${path}.range`, ctx.rows, ctx.cols);
  if (!range) return null;
  const flag = (from: Record<string, unknown>, key: string, at: string, fallback: boolean): boolean => {
    const value = field(from, key);
    if (value === undefined) return fallback;
    if (typeof value === 'boolean') return value;
    problem(`${at}.${key}`, 'must be true or false');
    return fallback;
  };
  const totalsRow = flag(input, 'totalsRow', path, false);
  if (range.end.row - range.start.row < (totalsRow ? 2 : 1)) {
    return problem(`${path}.range`, 'must have a header row and at least one data row'), null;
  }
  const given = field(input, 'style');
  if (given !== undefined && !isRecord(given)) return problem(`${path}.style`, 'must be an object'), null;
  const style = given ?? {};
  const styleName = field(style, 'name') ?? DEFAULT_TABLE_STYLE.name;
  if (!TABLE_STYLE_NAMES.includes(styleName as TableStyleName)) {
    return problem(`${path}.style.name`, `must be one of ${TABLE_STYLE_NAMES.join(', ')}`), null;
  }
  const at = `${path}.style`;
  return {
    id,
    name,
    range,
    totalsRow,
    style: {
      name: styleName as TableStyleName,
      bandedRows: flag(style, 'bandedRows', at, DEFAULT_TABLE_STYLE.bandedRows),
      bandedColumns: flag(style, 'bandedColumns', at, DEFAULT_TABLE_STYLE.bandedColumns),
      firstColumn: flag(style, 'firstColumn', at, DEFAULT_TABLE_STYLE.firstColumn),
      lastColumn: flag(style, 'lastColumn', at, DEFAULT_TABLE_STYLE.lastColumn),
    },
  };
}

/** Without its header row or all of its data rows there is no table; without its totals row there are no totals. */
function adjust(table: SheetTable, change: StructureChange): SheetTable | null {
  const range = moveRange(table.range, change);
  if (range === table.range) return table;
  if (!range) return null;
  let totalsRow = table.totalsRow;
  if (change.axis === 'row' && change.kind === 'delete') {
    if (shiftIndex(table.range.start.row, change) === null) return null;
    const { first, last } = dataRows(table);
    if (change.index <= first && change.index + change.count > last) return null;
    if (totalsRow && shiftIndex(table.range.end.row, change) === null) totalsRow = false;
  }
  return { ...table, range, totalsRow };
}

/** Its rows and columns that are outside are left out; without its header or any data row there is no table. */
function fit(table: SheetTable, rows: number, cols: number): SheetTable | null {
  const { start, end } = table.range;
  if (end.row < rows && end.col < cols) return table;
  const last = { row: Math.min(end.row, rows - 1), col: Math.min(end.col, cols - 1) };
  const totalsRow = table.totalsRow && last.row === end.row;
  if (start.col > last.col || last.row - start.row < (totalsRow ? 2 : 1)) return null;
  return { ...table, range: { start, end: last }, totalsRow };
}

export const TABLES: ObjectKind<SheetTable> = {
  key: 'tables',
  limit: 256,
  lastWriterWins: false,
  normalize,
  adjust,
  fit,
  mapFormulas: (table) => table,
};
