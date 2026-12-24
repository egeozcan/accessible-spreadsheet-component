/**
 * Operations: what one co-editor did, in a form another can replay and a
 * server can order, store and check without the engine. Sheets are named by
 * their stable id (`WorkbookSheet.id`), cells by `"row:col"`, values by their
 * canonical `rawValue` and formats as whole `CellFormat` objects.
 *
 * Two kinds:
 *
 * - **Last-writer-wins** (`setCells`, `setColumnWidths`, `setRowHeights`,
 *   `setHidden`, `setFrozen`, `setObject`, ...): they name coordinates, and the
 *   later of two writes to the same field wins. One written against an older
 *   structure is moved over the structural operations accepted since
 *   (`transformOperation()`) and sent again.
 * - **Sequenced** (`structure`, `sort`, sheet and name changes): they rewrite
 *   coordinates or formulas everywhere, so they only apply to the workbook
 *   they were made on (the server accepts one only at the head of its log).
 *
 * DOM-free: part of `y11n-spreadsheet/engine`.
 */
import { type ConditionalFormatRule, type SheetTable, parseKey } from '../types.js';
import { formatValidationProblems, hasOwn, jsonClone } from '../utils/json.js';
import {
  DEFAULT_WORKBOOK_LIMITS,
  type Workbook,
  type WorkbookLimits,
  type WorkbookProblem,
  type WorkbookSheet,
  isCellKey,
  isLineSize,
  isIndex,
  isObject,
  isSheetId,
  own,
  workbookValidators,
} from '../engine/workbook.js';
import { FormulaEngine } from '../engine/formula-engine.js';
import { functionKey, isValidName } from '../engine/parser.js';
import { foldCase } from '../engine/values.js';
import { validateSheetName } from '../utils/sheet-names.js';
import {
  type StructureChange,
  adjustFormulaForStructureChange,
  renameNameInFormula,
  renameSheetInFormula,
  shiftFormulaReferences,
  shiftIndex,
} from '../utils/references.js';
import { adjustRulesForStructureChange, mapRuleFormulas } from '../utils/conditional-format.js';
import { formatWithoutBorders } from '../utils/cells.js';
import { frozenAfterStructureChange, linesAfterStructureChange } from '../utils/structure.js';
import { findObject } from '../objects/collection.js';
import type { SheetView } from '../objects/command.js';
import { type NormalizeContext, isObjectId, rowsAfterSort } from '../objects/kind.js';
import { OBJECT_KEYS, type SheetObject, isSharedKind, objectKind, objectsOf } from '../sheet-objects.js';
import { type FormulaRewrite, formulaRewrite } from '../tables/operations.js';
import type { FormulaCell } from '../tables/rewrite.js';
import { isTableName } from '../tables/table.js';
import {
  type AddSheetOperation,
  type CellWrite,
  type LwwOperation,
  type Operation,
  type SetColumnWidthsOperation,
  type SetDefaultSizesOperation,
  type SetRowHeightsOperation,
  type RemovedTable,
  type SetObjectOperation,
  type SortOperation,
  type StructureOperation,
  type Transaction,
  type TransactionSource,
  isSequenced,
  separateBorders,
} from './operation-types.js';

export * from './operation-types.js';

// ─── Parsing ────────────────────────────────────────────

/** What `parseOperations()` accepts at most: the workbook's limits, and these. */
export interface OperationLimits extends WorkbookLimits {
  /** Operations in one transaction */
  operations: number;
  /** Entries in one transaction: `setCells` writes, `addSheet` cells and row heights */
  cellEntries: number;
}

export const DEFAULT_OPERATION_LIMITS: Readonly<OperationLimits> = Object.freeze({
  ...DEFAULT_WORKBOOK_LIMITS,
  operations: 10_000,
  cellEntries: 50_000,
});

/** Thrown by `parseOperations()`, with every problem found (up to 100), each with its path. */
export class OperationError extends Error {
  constructor(readonly problems: WorkbookProblem[]) {
    super(formatValidationProblems('Invalid transaction', '(transaction)', problems));
    this.name = 'OperationError';
  }
}

const MAX_PROBLEMS = 100;
const TRANSACTION_ID = /^[A-Za-z0-9_-]{1,64}:\d{1,15}$/;
const SOURCES = new Set<string>(['user', 'undo', 'redo', 'programmatic', 'remote']);

/**
 * Check a transaction from outside (a client's submission, a stored log) and
 * return a clean copy: known fields only, every value checked and bounded by
 * `limits`, cell formats and conditional formats checked exactly as
 * `parseWorkbook()` checks them. The counterpart of `parseWorkbook()`, so a
 * server can check what it stores and broadcasts without the engine.
 *
 * Indexes are checked against the limits, not a workbook: whether an
 * operation fits the workbook it lands on is `applyOperations()`'s business.
 * `source` defaults to `'remote'` and `applied` to true.
 *
 * @throws {OperationError} With every problem found, each with its path (`ops[2].cells[0].format.textColor`)
 */
export function parseOperations(json: unknown, limits: Partial<OperationLimits> = {}): Transaction {
  const lim: OperationLimits = { ...DEFAULT_OPERATION_LIMITS, ...limits };
  const problems: WorkbookProblem[] = [];
  const problem = (path: string, message: string): void => {
    if (problems.length < MAX_PROBLEMS) problems.push({ path, message });
  };
  const done = (): void => {
    if (problems.length > 0) throw new OperationError(problems);
  };
  const v = workbookValidators(lim, problem);

  if (!isObject(json)) throw new OperationError([{ path: '', message: 'a transaction must be an object' }]);
  const id = own(json, 'id');
  if (typeof id !== 'string' || !TRANSACTION_ID.test(id)) problem('id', 'must be "clientId:n" (a client id of 1 to 64 letters, digits, _ or -)');
  const sequenced = own(json, 'sequenced');
  if (typeof sequenced !== 'boolean') problem('sequenced', 'must be true or false');
  const source = own(json, 'source') ?? 'remote';
  if (typeof source !== 'string' || !SOURCES.has(source)) problem('source', 'must be user, undo, redo, programmatic or remote');
  const applied = own(json, 'applied') ?? true;
  if (typeof applied !== 'boolean') problem('applied', 'must be true or false');
  const ops = own(json, 'ops');
  if (!Array.isArray(ops) || ops.length === 0) problem('ops', 'must be a list of at least one operation');
  else if (ops.length > lim.operations) problem('ops', `must be at most ${lim.operations} operations`);
  done();

  let cellEntries = 0;
  /** Count cell entries; false (reported once) when there are too many. */
  const countCells = (n: number, path: string): boolean => {
    cellEntries += n;
    if (cellEntries <= lim.cellEntries) return true;
    problem(path, `a transaction must have at most ${lim.cellEntries} cell entries`);
    return false;
  };

  const sheetId = (value: Record<string, unknown>, path: string): string | undefined => {
    const sheet = own(value, 'sheet');
    if (!isSheetId(sheet)) return problem(`${path}.sheet`, 'must be a sheet id (1 to 64 letters, digits, _ or -)'), undefined;
    return sheet;
  };
  const integer = (value: unknown, path: string, min: number, max: number): number | undefined => {
    if (!Number.isInteger(value) || (value as number) < min || (value as number) > max) {
      return problem(path, `must be a whole number from ${min} to ${max}`), undefined;
    }
    return value as number;
  };
  const definedName = (value: unknown, path: string): string | undefined => {
    if (typeof value !== 'string' || value.length > 255 || !isValidName(value)) return problem(path, 'is not a valid name'), undefined;
    return value;
  };
  const sheetName = (value: unknown, path: string): string | undefined => {
    if (typeof value !== 'string') return problem(path, 'must be text'), undefined;
    const wrong = validateSheetName(value, []);
    if (wrong) return problem(path, wrong), undefined;
    return value;
  };
  const listOf = (value: unknown, path: string, max: number): unknown[] | undefined => {
    if (!Array.isArray(value) || value.length === 0) return problem(path, 'must be a list of at least one entry'), undefined;
    if (value.length > max) return problem(path, `must be at most ${max} entries`), undefined;
    return value;
  };

  const objectContext = (path: string): NormalizeContext => ({ path, rows: lim.rows, cols: lim.cols, formulaLength: lim.formulaLength, problem, check: v });
  const objectId = (value: unknown, path: string): string | undefined =>
    isObjectId(value) ? value : (problem(path, 'must be an id (1 to 64 letters, digits, _ or -)'), undefined);
  const tableName = (value: unknown, path: string): string | undefined =>
    isTableName(value) ? value : (problem(path, 'is not a valid name'), undefined);
  const removed = (value: unknown, path: string): RemovedTable | undefined => {
    if (!isObject(value)) return problem(path, 'must be an object'), undefined;
    const name = tableName(own(value, 'name'), `${path}.name`);
    const sheet = sheetName(own(value, 'sheetName'), `${path}.sheetName`);
    const range = v.range(own(value, 'range'), `${path}.range`, lim.rows, lim.cols);
    const totalsRow = own(value, 'totalsRow');
    if (typeof totalsRow !== 'boolean') problem(`${path}.totalsRow`, 'must be true or false');
    const columns = own(value, 'columns');
    if (name === undefined || sheet === undefined || !range || typeof totalsRow !== 'boolean') return undefined;
    if (range.end.row - range.start.row < (totalsRow ? 2 : 1)) return problem(`${path}.range`, 'must have a header row and at least one data row'), undefined;
    if (!Array.isArray(columns) || columns.length !== range.end.col - range.start.col + 1) return problem(`${path}.columns`, 'must have a name per column'), undefined;
    const names = columns.map((c, i) => v.text(c, `${path}.columns[${i}]`, lim.rawValueLength));
    if (names.some((n) => n === undefined)) return undefined;
    return { name, sheetName: sheet, range, totalsRow, columns: names as string[] };
  };

  const operation = (value: unknown, path: string): Operation | undefined => {
    if (!isObject(value)) return problem(path, 'must be an object'), undefined;
    const type = own(value, 'type');
    switch (type) {
      case 'setCells': {
        const sheet = sheetId(value, path);
        const cells = listOf(own(value, 'cells'), `${path}.cells`, lim.cellEntries);
        if (!cells || !countCells(cells.length, `${path}.cells`)) return undefined;
        const seen = new Set<string>();
        const out: CellWrite[] = [];
        cells.forEach((cell, i) => {
          const cpath = `${path}.cells[${i}]`;
          if (!isObject(cell)) return problem(cpath, 'must be an object');
          const key = own(cell, 'key');
          if (typeof key !== 'string' || !isCellKey(key, lim.rows, lim.cols)) return problem(`${cpath}.key`, 'must be a "row:col" key');
          if (seen.has(key)) return problem(`${cpath}.key`, `"${key}" is written twice`);
          seen.add(key);
          const write: CellWrite = { key };
          const raw = own(cell, 'value');
          if (raw !== undefined) {
            const max = typeof raw === 'string' && raw.startsWith('=') ? lim.formulaLength : lim.rawValueLength;
            const text = v.text(raw, `${cpath}.value`, max);
            if (text === undefined) return;
            write.value = text;
          }
          const format = own(cell, 'format');
          if (format === null) write.format = null;
          else if (format !== undefined) {
            const f = v.cellFormat(format, `${cpath}.format`);
            if (!f) return;
            write.format = Object.keys(f).length > 0 ? f : null;
          }
          const borders = own(cell, 'borders');
          if (borders === null) write.borders = null;
          else if (borders !== undefined) {
            if (!isObject(borders)) return problem(`${cpath}.borders`, 'must be an object or null');
            write.borders = v.borders(borders, `${cpath}.borders`) ?? null;
          }
          if (write.value === undefined && write.format === undefined && write.borders === undefined) {
            return problem(cpath, 'must have a value, a format or borders');
          }
          out.push(withFormatParts(write));
        });
        return sheet === undefined ? undefined : { type, sheet, cells: out };
      }
      case 'setColumnWidths': {
        const sheet = sheetId(value, path);
        const columns = listOf(own(value, 'columns'), `${path}.columns`, lim.cols);
        if (!columns) return undefined;
        const seen = new Set<number>();
        const out: SetColumnWidthsOperation['columns'] = [];
        columns.forEach((column, i) => {
          const cpath = `${path}.columns[${i}]`;
          if (!isObject(column)) return problem(cpath, 'must be an object');
          const col = own(column, 'col');
          if (!isIndex(col, lim.cols) || seen.has(col)) return problem(`${cpath}.col`, 'must be a column index, once');
          seen.add(col);
          const width = own(column, 'width');
          if (width !== null && !isLineSize(width)) return problem(`${cpath}.width`, 'must be a positive width in px, or null');
          out.push({ col, width });
        });
        return sheet === undefined ? undefined : { type, sheet, columns: out };
      }
      case 'setRowHeights': {
        const sheet = sheetId(value, path);
        const rows = listOf(own(value, 'rows'), `${path}.rows`, lim.cellEntries);
        if (!rows || !countCells(rows.length, `${path}.rows`)) return undefined;
        const seen = new Set<number>();
        const out: SetRowHeightsOperation['rows'] = [];
        rows.forEach((entry, i) => {
          const rpath = `${path}.rows[${i}]`;
          if (!isObject(entry)) return problem(rpath, 'must be an object');
          const row = own(entry, 'row');
          if (!isIndex(row, lim.rows) || seen.has(row)) return problem(`${rpath}.row`, 'must be a row index, once');
          seen.add(row);
          const height = own(entry, 'height');
          if (height !== null && !isLineSize(height)) return problem(`${rpath}.height`, 'must be a positive height in px, or null');
          out.push({ row, height });
        });
        return sheet === undefined ? undefined : { type, sheet, rows: out };
      }
      case 'setHidden': {
        const sheet = sheetId(value, path);
        const axis = own(value, 'axis');
        if (axis !== 'row' && axis !== 'col') return problem(`${path}.axis`, 'must be row or col'), undefined;
        const ranges = v.lines(own(value, 'ranges'), `${path}.ranges`, axis === 'row' ? lim.rows : lim.cols);
        return sheet === undefined || !ranges ? undefined : { type, sheet, axis, ranges };
      }
      case 'setDefaultSizes': {
        const sheet = sheetId(value, path);
        if (sheet === undefined) return undefined;
        const out: SetDefaultSizesOperation = { type, sheet };
        for (const key of ['rowHeight', 'colWidth'] as const) {
          const size = own(value, key);
          if (size === undefined) continue;
          if (size === null || isLineSize(size)) out[key] = size;
          else problem(`${path}.${key}`, 'must be a positive size in px, or null');
        }
        if (out.rowHeight === undefined && out.colWidth === undefined) return problem(path, 'must have a rowHeight or a colWidth'), undefined;
        return out;
      }
      case 'setFrozen': {
        const sheet = sheetId(value, path);
        const rows = integer(own(value, 'rows'), `${path}.rows`, 0, lim.rows);
        const cols = integer(own(value, 'cols'), `${path}.cols`, 0, lim.cols);
        if (sheet === undefined || rows === undefined || cols === undefined) return undefined;
        return { type, sheet, rows, cols };
      }
      case 'setConditionalFormats': {
        const sheet = sheetId(value, path);
        const rules = own(value, 'rules');
        if (!Array.isArray(rules)) return problem(`${path}.rules`, 'must be a list'), undefined;
        if (rules.length > lim.conditionalFormatsPerSheet) {
          return problem(`${path}.rules`, `must be at most ${lim.conditionalFormatsPerSheet} rules`), undefined;
        }
        const ids = new Set<string>();
        const out: ConditionalFormatRule[] = [];
        rules.forEach((rule, i) => {
          const rpath = `${path}.rules[${i}]`;
          const normalized = v.conditionalRule(rule, rpath, lim.rows, lim.cols);
          if (!normalized) return;
          if (ids.has(normalized.id)) return problem(`${rpath}.id`, 'must be a unique text of at most 128 characters');
          ids.add(normalized.id);
          out.push(normalized);
        });
        return sheet === undefined ? undefined : { type, sheet, rules: out };
      }
      case 'setSheetMeta': {
        const sheet = sheetId(value, path);
        const raw = own(value, 'meta');
        if (raw === undefined) return problem(`${path}.meta`, 'must be an object or null'), undefined;
        const meta = raw === null ? null : v.meta(raw, `${path}.meta`);
        if (sheet === undefined || meta === undefined) return undefined;
        return { type, sheet, meta };
      }
      case 'structure': {
        const sheet = sheetId(value, path);
        const axis = own(value, 'axis');
        const kind = own(value, 'kind');
        if (axis !== 'row' && axis !== 'col') problem(`${path}.axis`, 'must be row or col');
        if (kind !== 'insert' && kind !== 'delete') problem(`${path}.kind`, 'must be insert or delete');
        const max = axis === 'col' ? lim.cols : lim.rows;
        const index = integer(own(value, 'index'), `${path}.index`, 0, max);
        const count = integer(own(value, 'count'), `${path}.count`, 1, max);
        if (sheet === undefined || index === undefined || count === undefined) return undefined;
        if ((axis !== 'row' && axis !== 'col') || (kind !== 'insert' && kind !== 'delete')) return undefined;
        return { type, sheet, axis, kind, index, count };
      }
      case 'sort': {
        const sheet = sheetId(value, path);
        const range = v.range(own(value, 'range'), `${path}.range`, lim.rows, lim.cols);
        const hasHeader = own(value, 'hasHeader');
        if (typeof hasHeader !== 'boolean') problem(`${path}.hasHeader`, 'must be true or false');
        const keys = listOf(own(value, 'keys'), `${path}.keys`, lim.cols);
        const targets = listOf(own(value, 'targets'), `${path}.targets`, lim.rows);
        const order = listOf(own(value, 'order'), `${path}.order`, lim.rows);
        if (sheet === undefined || !range || typeof hasHeader !== 'boolean' || !keys || !targets || !order) return undefined;
        const outKeys: SortOperation['keys'] = [];
        let ok = true;
        keys.forEach((key, i) => {
          const col = isObject(key) ? own(key, 'col') : undefined;
          const direction = isObject(key) ? own(key, 'direction') : undefined;
          if (!Number.isInteger(col) || (col as number) < range.start.col || (col as number) > range.end.col) {
            ok = false;
            return problem(`${path}.keys[${i}].col`, 'must be a column of the range');
          }
          if (direction !== 'ascending' && direction !== 'descending') {
            ok = false;
            return problem(`${path}.keys[${i}].direction`, 'must be ascending or descending');
          }
          outKeys.push({ col: col as number, direction });
        });
        const first = range.start.row + (hasHeader ? 1 : 0);
        const rows = (targets as unknown[]).every(
          (r, i) => Number.isInteger(r) && (r as number) >= first && (r as number) <= range.end.row && (i === 0 || (r as number) > (targets[i - 1] as number))
        );
        if (!rows) return problem(`${path}.targets`, 'must be rows of the range below its header, in ascending order'), undefined;
        const taken = new Set(targets as number[]);
        const permutation =
          order.length === targets.length &&
          order.every((r) => Number.isInteger(r) && taken.delete(r as number)) &&
          taken.size === 0;
        if (!permutation) return problem(`${path}.order`, 'must be the rows of targets, each once'), undefined;
        if (!ok) return undefined;
        return {
          type,
          sheet,
          range,
          keys: outKeys,
          hasHeader,
          targets: [...(targets as number[])],
          order: [...(order as number[])],
        };
      }
      case 'addSheet': {
        const sheet = sheetId(value, path);
        const name = sheetName(own(value, 'name'), `${path}.name`);
        const index = integer(own(value, 'index'), `${path}.index`, 0, lim.sheets);
        const rows = integer(own(value, 'rows'), `${path}.rows`, 1, lim.rows);
        const cols = integer(own(value, 'cols'), `${path}.cols`, 1, lim.cols);
        const local = own(value, 'local');
        if (local !== undefined && local !== true && local !== false) problem(`${path}.local`, 'must be true or left out');
        const meta = v.meta(own(value, 'meta'), `${path}.meta`);
        if (sheet === undefined || name === undefined || index === undefined || rows === undefined || cols === undefined) return undefined;
        const out: AddSheetOperation = { type, sheet, name, index, rows, cols };
        if (local === true) out.local = true;
        if (meta) out.meta = meta;
        const cells = own(value, 'cells');
        if (cells !== undefined) {
          if (!isObject(cells)) return problem(`${path}.cells`, 'must be an object keyed by "row:col"'), undefined;
          const keys = Object.keys(cells);
          if (keys.length > lim.cellsPerSheet) return problem(`${path}.cells`, `must be at most ${lim.cellsPerSheet} cells`), undefined;
          if (!countCells(keys.length, `${path}.cells`)) return undefined;
          out.cells = {};
          for (const key of keys) {
            const cpath = `${path}.cells[${JSON.stringify(key)}]`;
            if (!isCellKey(key, rows, cols)) {
              problem(cpath, 'must be a "row:col" key inside the sheet');
              continue;
            }
            const cell = v.cell(cells[key], cpath);
            if (cell) out.cells[key] = cell;
          }
        }
        return out;
      }
      case 'removeSheet': {
        const sheet = sheetId(value, path);
        return sheet === undefined ? undefined : { type, sheet };
      }
      case 'renameSheet': {
        const sheet = sheetId(value, path);
        const name = sheetName(own(value, 'name'), `${path}.name`);
        return sheet === undefined || name === undefined ? undefined : { type, sheet, name };
      }
      case 'moveSheet': {
        const sheet = sheetId(value, path);
        const index = integer(own(value, 'index'), `${path}.index`, 0, lim.sheets);
        return sheet === undefined || index === undefined ? undefined : { type, sheet, index };
      }
      case 'setName': {
        const name = definedName(own(value, 'name'), `${path}.name`);
        const refersTo = v.text(own(value, 'refersTo'), `${path}.refersTo`, lim.formulaLength);
        const sheet = own(value, 'sheet');
        if (sheet !== null && !isSheetId(sheet)) problem(`${path}.sheet`, 'must be a sheet id, or null');
        if (name === undefined || refersTo === undefined || (sheet !== null && !isSheetId(sheet))) return undefined;
        return { type, name, refersTo, sheet };
      }
      case 'removeName': {
        const name = definedName(own(value, 'name'), `${path}.name`);
        return name === undefined ? undefined : { type, name };
      }
      case 'renameName': {
        const name = definedName(own(value, 'name'), `${path}.name`);
        const newName = definedName(own(value, 'newName'), `${path}.newName`);
        return name === undefined || newName === undefined ? undefined : { type, name, newName };
      }
      case 'setTable': {
        const sheet = sheetId(value, path);
        const table = objectKind('tables').normalize(own(value, 'table'), objectContext(`${path}.table`));
        return sheet === undefined || !table ? undefined : { type, sheet, table: table as SheetTable };
      }
      case 'removeTable': {
        const sheet = sheetId(value, path);
        const table = objectId(own(value, 'table'), `${path}.table`);
        const was = removed(own(value, 'was'), `${path}.was`);
        return sheet === undefined || table === undefined || !was ? undefined : { type, sheet, table, was };
      }
      case 'renameTable': {
        const sheet = sheetId(value, path);
        const table = objectId(own(value, 'table'), `${path}.table`);
        const from = tableName(own(value, 'from'), `${path}.from`);
        const to = tableName(own(value, 'to'), `${path}.to`);
        if (sheet === undefined || table === undefined || from === undefined || to === undefined) return undefined;
        return { type, sheet, table, from, to };
      }
      case 'renameTableColumn': {
        const sheet = sheetId(value, path);
        const table = objectId(own(value, 'table'), `${path}.table`);
        const name = tableName(own(value, 'tableName'), `${path}.tableName`);
        const column = integer(own(value, 'column'), `${path}.column`, 0, lim.cols - 1);
        const from = v.text(own(value, 'from'), `${path}.from`, lim.rawValueLength);
        const to = v.text(own(value, 'to'), `${path}.to`, lim.rawValueLength);
        const range = v.range(own(value, 'range'), `${path}.range`, lim.rows, lim.cols);
        if (to === '') return problem(`${path}.to`, 'must not be empty'), undefined;
        if (sheet === undefined || table === undefined || name === undefined || !range || column === undefined || from === undefined || to === undefined) return undefined;
        return { type, sheet, table, tableName: name, range, column, from, to };
      }
      case 'setObject': {
        const sheet = sheetId(value, path);
        const list = own(value, 'list');
        if (!isSharedKind(list)) return problem(`${path}.list`, `must be ${OBJECT_KEYS.filter(isSharedKind).join(', ')}`), undefined;
        const object = objectKind(list).normalize(own(value, 'object'), objectContext(`${path}.object`));
        return sheet === undefined || !object ? undefined : { type, sheet, list, object: object as SetObjectOperation['object'] };
      }
      case 'removeObject': {
        const sheet = sheetId(value, path);
        const list = own(value, 'list');
        if (!isSharedKind(list)) return problem(`${path}.list`, `must be ${OBJECT_KEYS.filter(isSharedKind).join(', ')}`), undefined;
        const id = objectId(own(value, 'id'), `${path}.id`);
        return sheet === undefined || id === undefined ? undefined : { type, sheet, list, id };
      }
      default:
        return problem(`${path}.type`, 'is not a known operation'), undefined;
    }
  };

  const out: Operation[] = [];
  (ops as unknown[]).forEach((value, i) => {
    const op = operation(value, `ops[${i}]`);
    if (op) out.push(op);
  });
  if (sequenced === false && out.some(isSequenced)) problem('sequenced', 'must be true: the transaction has sequenced operations');
  done();
  return { id: id as string, ops: out, sequenced: sequenced as boolean, source: source as TransactionSource, applied: applied as boolean };
}

// ─── Transforming ───────────────────────────────────────

/** A checked write with borders as a part of their own, and no format of nothing but them. */
function withFormatParts(write: CellWrite): CellWrite {
  const out = separateBorders(write);
  return out !== write && Object.keys(out.format!).length === 0 ? { ...out, format: null } : out;
}

/** What `transformOperation()` needs to know about the workbook beyond the two operations. */
export interface TransformContext {
  /** A sheet's name by id, as it was before the operation transformed over */
  sheetName(id: string): string | undefined;
  /** Custom function names the clients register: a renamed name is not rewritten where it is called as one of these */
  functions?: Iterable<string>;
}

/** A `TransformContext` from the workbook as it was before the operation transformed over. */
export function transformContext(workbook: Workbook, options: { functions?: Iterable<string> } = {}): TransformContext {
  const names = new Map(workbook.sheets.map((s) => [s.id, s.name]));
  return { sheetName: (id) => names.get(id), functions: options.functions };
}

let builtins: Set<string> | undefined;

/** The keys (`functionKey()`) of the built-in functions. */
function builtinFunctionKeys(): Set<string> {
  return (builtins ??= new Set(new FormulaEngine().functionNames()));
}

/** Whether a function key (`functionKey()`) is a function: built-in or one of `custom`. */
export function functionTest(custom: Iterable<string> = []): (key: string) => boolean {
  const builtins = builtinFunctionKeys();
  const extra = new Set([...custom].map(functionKey));
  return (key) => builtins.has(key) || extra.has(key);
}

/**
 * Rewrite every formula an LWW operation holds (cell values, rule and object
 * formulas). `at` is the cell a formula is written for, when it has one.
 */
export function mapOperationFormulas(
  op: LwwOperation,
  rewrite: (formula: string, at?: { row: number; col: number }) => string
): LwwOperation {
  if (op.type === 'setCells') {
    let changed = false;
    const cells = op.cells.map((write) => {
      if (write.value === undefined || !write.value.startsWith('=')) return write;
      const value = rewrite(write.value, parseKey(write.key));
      if (value === write.value) return write;
      changed = true;
      return { ...write, value };
    });
    return changed ? { ...op, cells } : op;
  }
  if (op.type === 'setConditionalFormats') {
    const rules = op.rules.map((rule) => mapRuleFormulas([rule], (f) => rewrite(f, rule.range.start))[0]);
    return rules.every((rule, i) => rule === op.rules[i]) ? op : { ...op, rules };
  }
  if (op.type === 'setObject') {
    const object = objectKind(op.list).mapFormulas(op.object, rewrite);
    return object === op.object ? op : { ...op, object: object as SetObjectOperation['object'] };
  }
  return op;
}

/**
 * Move a last-writer-wins operation made before `over` so that it applies
 * after it, the way the grid moves what it already holds:
 *
 * - over `structure`: cells, columns, rules and objects on that sheet move with their
 *   rows and columns, and formulas in written values (on any sheet) are
 *   rewritten like the stored ones; writes to deleted cells or columns are
 *   dropped, and the frozen counts follow the content;
 * - over `sort`: writes to sorted cells follow their row, formulas shifted by
 *   the rows they moved, as the sort shifts them; borders stay in their place,
 *   and an object that goes with a cell's content (a comment) moves with it;
 * - over `removeSheet`: an operation on that sheet is dropped;
 * - over `renameSheet` / `renameName` and the table renames and removal:
 *   formulas in written values, rules and objects are rewritten;
 * - over anything else: unchanged (sheets are named by id).
 *
 * @param context - Sheet names as they were before `over` (`transformContext(workbook)`)
 * @returns The operation to apply after `over`, or null when nothing of it is left
 * @throws {TypeError} For a sequenced `op`: those are replayed as intent, not transformed
 */
export function transformOperation(op: LwwOperation, over: Operation, context: TransformContext): LwwOperation | null {
  if (isSequenced(op as Operation)) throw new TypeError(`transformOperation: ${op.type} is sequenced, and is replayed rather than transformed`);
  switch (over.type) {
    case 'removeSheet':
      return op.sheet === over.sheet ? null : op;
    case 'renameSheet': {
      const oldName = context.sheetName(over.sheet);
      if (oldName === undefined || oldName === over.name) return op;
      return mapOperationFormulas(op, (f) => renameSheetInFormula(f, oldName, over.name));
    }
    case 'renameName': {
      if (foldCase(over.name) === foldCase(over.newName)) return op;
      const isFunction = functionTest(context.functions);
      return mapOperationFormulas(op, (f) => renameNameInFormula(f, over.name, over.newName, isFunction));
    }
    case 'renameTable':
    case 'renameTableColumn':
    case 'removeTable': {
      const sheetName = context.sheetName(op.sheet);
      const rewrite = formulaRewrite(over, context.sheetName(over.sheet) ?? '');
      return rewrite && sheetName !== undefined ? rewriteOperation(op, rewrite, sheetName) : op;
    }
    case 'structure':
      return transformOverStructure(op, over, context);
    case 'sort':
      return op.sheet === over.sheet ? transformOverSort(op, over) : op;
    default:
      return op;
  }
}

/** An operation with a workbook-wide rewrite applied to its formulas; `sheet` is the name of its sheet. */
export function rewriteOperation(op: LwwOperation, by: FormulaRewrite, sheet: string): LwwOperation {
  return mapOperationFormulas(op, (formula, at) => {
    if (!by.mentions(formula)) return formula;
    const cell: FormulaCell = { sheet, ...at };
    return by.rewrite(formula, cell);
  });
}

function transformOverStructure(op: LwwOperation, over: StructureOperation, context: TransformContext): LwwOperation | null {
  const change: StructureChange = { axis: over.axis, kind: over.kind, index: over.index, count: over.count };
  const changedSheet = context.sheetName(over.sheet);
  const formulaSheet = context.sheetName(op.sheet);
  const same = op.sheet === over.sheet;
  const rewrite = (formula: string) =>
    changedSheet === undefined ? formula : adjustFormulaForStructureChange(formula, change, { formulaSheet, changedSheet });

  switch (op.type) {
    case 'setCells': {
      const cells: CellWrite[] = [];
      for (const write of op.cells) {
        let key = write.key;
        if (same) {
          const { row, col } = parseKey(key);
          const moved = shiftIndex(change.axis === 'row' ? row : col, change);
          if (moved === null) continue;
          key = change.axis === 'row' ? `${moved}:${col}` : `${row}:${moved}`;
        }
        const out: CellWrite = { ...write, key };
        if (write.value !== undefined && write.value.startsWith('=')) out.value = rewrite(write.value);
        cells.push(out);
      }
      return cells.length > 0 ? { ...op, cells } : null;
    }
    case 'setColumnWidths': {
      if (!same || change.axis !== 'col') return op;
      const columns = op.columns.flatMap((c) => {
        const col = shiftIndex(c.col, change);
        return col === null ? [] : [{ col, width: c.width }];
      });
      return columns.length > 0 ? { ...op, columns } : null;
    }
    case 'setRowHeights': {
      if (!same || change.axis !== 'row') return op;
      const rows = op.rows.flatMap((r) => {
        const row = shiftIndex(r.row, change);
        return row === null ? [] : [{ row, height: r.height }];
      });
      return rows.length > 0 ? { ...op, rows } : null;
    }
    case 'setHidden': {
      if (!same || change.axis !== op.axis) return op;
      const ranges = linesAfterStructureChange(op.ranges, change);
      return ranges === op.ranges ? op : { ...op, ranges: [...ranges] };
    }
    case 'setFrozen':
      if (!same) return op;
      return change.axis === 'row'
        ? { ...op, rows: frozenAfterStructureChange(op.rows, change) }
        : { ...op, cols: frozenAfterStructureChange(op.cols, change) };
    case 'setConditionalFormats': {
      if (same) return { ...op, rules: [...adjustRulesForStructureChange(op.rules, change, formulaSheet)] };
      return mapOperationFormulas(op, rewrite);
    }
    case 'setObject': {
      if (!same) return mapOperationFormulas(op, rewrite);
      const object = objectKind(op.list).adjust(op.object, change, formulaSheet ?? '');
      if (!object) return { type: 'removeObject', sheet: op.sheet, list: op.list, id: op.object.id };
      return object === op.object ? op : { ...op, object: object as SetObjectOperation['object'] };
    }
    case 'setSheetMeta':
    case 'setDefaultSizes':
    case 'removeObject':
      return op;
  }
}

function transformOverSort(op: LwwOperation, over: SortOperation): LwwOperation | null {
  if (op.type === 'setObject') {
    const object = objectKind(op.list).permute?.(op.object, rowsAfterSort(over)) ?? op.object;
    return object === op.object ? op : { ...op, object: object as SetObjectOperation['object'] };
  }
  if (op.type !== 'setCells') return op;
  const rowAfter = rowsAfterSort(over);
  // What one write says ends up in two cells when it has borders, which stay
  const cells = new Map<string, CellWrite>();
  const put = (write: CellWrite) => cells.set(write.key, { ...cells.get(write.key), ...write });
  for (const write of op.cells) {
    const { row, col } = parseKey(write.key);
    const target = rowAfter(row, col);
    if (target === row) {
      put(write);
      continue;
    }
    const { borders, ...moved } = separateBorders(write);
    if (borders !== undefined) put({ key: write.key, borders });
    if (moved.value === undefined && moved.format === undefined) continue;
    if (moved.value !== undefined && moved.value.startsWith('=')) moved.value = shiftFormulaReferences(moved.value, target - row, 0);
    put({ ...moved, key: `${target}:${col}` });
  }
  return { ...op, cells: [...cells.values()] };
}

// ─── Inverting ──────────────────────────────────────────

/** What the inverse of an operation is read from: a sheet's settings and cells, one at a time. */
export type SheetReader = Pick<
  SheetView,
  'id' | 'cell' | 'columnWidth' | 'rowHeight' | 'defaultSizes' | 'hidden' | 'frozen' | 'rules' | 'meta' | 'objects'
>;

/** A `SheetReader` over a stored sheet. */
export function sheetReader(sheet: WorkbookSheet): SheetReader {
  return {
    id: sheet.id,
    cell: (key) => (hasOwn(sheet.cells, key) ? sheet.cells[key] : undefined),
    columnWidth: (col) => sheet.colWidths?.[String(col)] ?? null,
    rowHeight: (row) => sheet.rowHeights?.[String(row)] ?? null,
    defaultSizes: () => ({ rowHeight: sheet.defaultRowHeight ?? null, colWidth: sheet.defaultColWidth ?? null }),
    hidden: (axis) => (axis === 'row' ? sheet.hiddenRows : sheet.hiddenCols) ?? [],
    frozen: () => ({ rows: sheet.frozenRows ?? 0, cols: sheet.frozenCols ?? 0 }),
    rules: () => sheet.conditionalFormats ?? [],
    meta: () => sheet.meta,
    objects: () => objectsOf(sheet),
  };
}

/**
 * The operation that undoes a last-writer-wins operation: it writes back
 * what `op` overwrote, field by field (a write of only a value is undone by a
 * write of only the old value).
 *
 * @param before - The operation's sheet as it was just before `op` applied
 * @throws {RangeError} If `before` is not the operation's sheet
 */
export function invertOperation(op: LwwOperation, before: WorkbookSheet): LwwOperation {
  if (before.id !== op.sheet) throw new RangeError(`invertOperation: the operation is on sheet "${op.sheet}", not "${before.id}"`);
  return readBack(op, sheetReader(before));
}

/** The operation that writes what the sheet holds now into every field `op` writes. */
export function readBack(op: LwwOperation, sheet: SheetReader): LwwOperation {
  switch (op.type) {
    case 'setCells':
      return {
        type: 'setCells',
        sheet: op.sheet,
        cells: op.cells.map((write) => {
          const old = sheet.cell(write.key);
          const out: CellWrite = { key: write.key };
          if (write.value !== undefined) out.value = old?.rawValue ?? '';
          if (write.format !== undefined) {
            const format = formatWithoutBorders(old?.format);
            out.format = format ? jsonClone(format) : null;
          }
          if (write.borders !== undefined || write.format?.borders) out.borders = old?.format?.borders ? jsonClone(old.format.borders) : null;
          return out;
        }),
      };
    case 'setColumnWidths':
      return { type: 'setColumnWidths', sheet: op.sheet, columns: op.columns.map(({ col }) => ({ col, width: sheet.columnWidth(col) })) };
    case 'setRowHeights':
      return { type: 'setRowHeights', sheet: op.sheet, rows: op.rows.map(({ row }) => ({ row, height: sheet.rowHeight(row) })) };
    case 'setHidden':
      return { type: 'setHidden', sheet: op.sheet, axis: op.axis, ranges: [...sheet.hidden(op.axis)] };
    case 'setDefaultSizes': {
      const now = sheet.defaultSizes();
      const out: SetDefaultSizesOperation = { type: 'setDefaultSizes', sheet: op.sheet };
      if (op.rowHeight !== undefined) out.rowHeight = now.rowHeight;
      if (op.colWidth !== undefined) out.colWidth = now.colWidth;
      return out;
    }
    case 'setFrozen':
      return { type: 'setFrozen', sheet: op.sheet, ...sheet.frozen() };
    case 'setConditionalFormats':
      return { type: 'setConditionalFormats', sheet: op.sheet, rules: jsonClone([...sheet.rules()]) };
    case 'setSheetMeta': {
      const meta = sheet.meta();
      return { type: 'setSheetMeta', sheet: op.sheet, meta: meta ? jsonClone(meta) : null };
    }
    case 'setObject':
    case 'removeObject': {
      const id = op.type === 'setObject' ? op.object.id : op.id;
      const old = findObject<SheetObject>(sheet.objects()[op.list], id);
      if (!old) return { type: 'removeObject', sheet: op.sheet, list: op.list, id };
      return { type: 'setObject', sheet: op.sheet, list: op.list, object: jsonClone(old) as SetObjectOperation['object'] };
    }
  }
}
