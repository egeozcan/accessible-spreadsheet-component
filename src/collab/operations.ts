/**
 * Operations: what one co-editor did, in a form another can replay and a
 * server can order, store and check without the engine. Sheets are named by
 * their stable id (`WorkbookSheet.id`), cells by `"row:col"`, values by their
 * canonical `rawValue` and formats as whole `CellFormat` objects.
 *
 * Two kinds:
 *
 * - **Last-writer-wins** (`setCells`, `setColumnWidths`, `setFrozen`,
 *   `setConditionalFormats`, `setSheetMeta`): they name coordinates, and the
 *   later of two writes to the same field wins. One written against an older
 *   structure is moved over the structural operations accepted since
 *   (`transformOperation()`) and sent again.
 * - **Sequenced** (`structure`, `sort`, sheet and name changes): they rewrite
 *   coordinates or formulas everywhere, so they only apply to the workbook
 *   they were made on (the server accepts one only at the head of its log).
 *
 * DOM-free: part of `y11n-spreadsheet/engine`.
 */
import type { CellFormat, ConditionalFormatRule, SelectionRange, SortDirection } from '../types.js';
import {
  DEFAULT_WORKBOOK_LIMITS,
  type Workbook,
  type WorkbookCell,
  type WorkbookLimits,
  type WorkbookProblem,
  type WorkbookSheet,
  isCellKey,
  isColumnWidth,
  isIndex,
  isObject,
  isSheetId,
  own,
  workbookValidators,
} from '../engine/workbook.js';
import { FormulaEngine, isValidName } from '../engine/formula-engine.js';
import { functionKey } from '../engine/parser.js';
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
import { frozenAfterStructureChange } from '../utils/structure.js';

// ─── Operations ─────────────────────────────────────────

/**
 * One cell write. `value` (the canonical raw value; `''` empties the cell)
 * and `format` (the whole format; `null` removes it) are separate: a write
 * that leaves one out leaves that part of the cell as it is.
 */
export interface CellWrite {
  key: string;
  value?: string;
  format?: CellFormat | null;
}

/** Write cell values and/or formats. Last writer wins, per cell and field. */
export interface SetCellsOperation {
  type: 'setCells';
  sheet: string;
  cells: CellWrite[];
}

/** Set column widths in px; `null` puts a column back to the default width. */
export interface SetColumnWidthsOperation {
  type: 'setColumnWidths';
  sheet: string;
  columns: Array<{ col: number; width: number | null }>;
}

/** Set the frozen rows and columns. */
export interface SetFrozenOperation {
  type: 'setFrozen';
  sheet: string;
  rows: number;
  cols: number;
}

/** Replace a sheet's conditional-format rules (in priority order). */
export interface SetConditionalFormatsOperation {
  type: 'setConditionalFormats';
  sheet: string;
  rules: ConditionalFormatRule[];
}

/** Replace a sheet's host data (`WorkbookSheet.meta`); `null` removes it. */
export interface SetSheetMetaOperation {
  type: 'setSheetMeta';
  sheet: string;
  meta: Record<string, unknown> | null;
}

/** Insert or delete rows or columns; formulas, names and rules everywhere follow the cells. */
export interface StructureOperation extends StructureChange {
  type: 'structure';
  sheet: string;
}

/**
 * A sort, as the permutation it made (not the spec, whose outcome depends on
 * the locale's collator and the viewer's filter): the row `order[i]` moved to
 * `targets[i]`, columns `range.start.col` to `range.end.col`. `keys` and
 * `hasHeader` describe it.
 */
export interface SortOperation {
  type: 'sort';
  sheet: string;
  range: SelectionRange;
  keys: Array<{ col: number; direction: SortDirection }>;
  hasHeader: boolean;
  /** The rows that were sorted, in ascending order (rows hidden by a filter stay out) */
  targets: number[];
  /** For each of `targets`, the row its content came from: a permutation of `targets` */
  order: number[];
}

/** Add a sheet at `index` (clamped), with cells or none. */
export interface AddSheetOperation {
  type: 'addSheet';
  sheet: string;
  name: string;
  index: number;
  rows: number;
  cols: number;
  local?: true;
  meta?: Record<string, unknown>;
  cells?: Record<string, WorkbookCell>;
}

export interface RemoveSheetOperation {
  type: 'removeSheet';
  sheet: string;
}

/** Rename a sheet; formulas, names and rules that refer to it are rewritten. */
export interface RenameSheetOperation {
  type: 'renameSheet';
  sheet: string;
  name: string;
}

/** Move a sheet to `index` among the tabs (clamped). */
export interface MoveSheetOperation {
  type: 'moveSheet';
  sheet: string;
  index: number;
}

/** Define a name, or redefine one of the same name (ignoring case). */
export interface SetNameOperation {
  type: 'setName';
  name: string;
  refersTo: string;
  /** Id of the sheet its unqualified references point to, or null */
  sheet: string | null;
}

export interface RemoveNameOperation {
  type: 'removeName';
  name: string;
}

/** Rename a defined name; the formulas that use it are rewritten. */
export interface RenameNameOperation {
  type: 'renameName';
  name: string;
  newName: string;
}

export type LwwOperation =
  | SetCellsOperation
  | SetColumnWidthsOperation
  | SetFrozenOperation
  | SetConditionalFormatsOperation
  | SetSheetMetaOperation;

export type SequencedOperation =
  | StructureOperation
  | SortOperation
  | AddSheetOperation
  | RemoveSheetOperation
  | RenameSheetOperation
  | MoveSheetOperation
  | SetNameOperation
  | RemoveNameOperation
  | RenameNameOperation;

export type Operation = LwwOperation | SequencedOperation;

export type TransactionSource = 'user' | 'undo' | 'redo' | 'programmatic' | 'remote';

/** What one action did, as operations applied together. */
export interface Transaction {
  /** `clientId:n` */
  id: string;
  ops: Operation[];
  /** Whether the server must order it at the head of its log: true when any op is sequenced */
  sequenced: boolean;
  source: TransactionSource;
  /** False for a proposal not applied yet (sequenced actions in collaborative mode) */
  applied: boolean;
}

const SEQUENCED_TYPES = new Set<string>([
  'structure',
  'sort',
  'addSheet',
  'removeSheet',
  'renameSheet',
  'moveSheet',
  'setName',
  'removeName',
  'renameName',
]);

/** Whether an operation must be applied in sequence (it rewrites coordinates or formulas elsewhere). */
export function isSequenced(op: Operation): op is SequencedOperation {
  return SEQUENCED_TYPES.has(op.type);
}

// ─── Parsing ────────────────────────────────────────────

/** What `parseOperations()` accepts at most: the workbook's limits, and these. */
export interface OperationLimits extends WorkbookLimits {
  /** Operations in one transaction */
  operations: number;
  /** Cell entries in one transaction: `setCells` writes plus `addSheet` cells */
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
    super(
      `Invalid transaction: ${problems
        .slice(0, 3)
        .map((p) => `${p.path || '(transaction)'}: ${p.message}`)
        .join('; ')}${problems.length > 3 ? ` (and ${problems.length - 3} more)` : ''}`
    );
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
  const list = (value: unknown, path: string, max: number): unknown[] | undefined => {
    if (!Array.isArray(value) || value.length === 0) return problem(path, 'must be a list of at least one entry'), undefined;
    if (value.length > max) return problem(path, `must be at most ${max} entries`), undefined;
    return value;
  };

  const operation = (value: unknown, path: string): Operation | undefined => {
    if (!isObject(value)) return problem(path, 'must be an object'), undefined;
    const type = own(value, 'type');
    switch (type) {
      case 'setCells': {
        const sheet = sheetId(value, path);
        const cells = list(own(value, 'cells'), `${path}.cells`, lim.cellEntries);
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
          if (write.value === undefined && write.format === undefined) return problem(cpath, 'must have a value or a format');
          out.push(write);
        });
        return sheet === undefined ? undefined : { type, sheet, cells: out };
      }
      case 'setColumnWidths': {
        const sheet = sheetId(value, path);
        const columns = list(own(value, 'columns'), `${path}.columns`, lim.cols);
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
          if (width !== null && !isColumnWidth(width)) return problem(`${cpath}.width`, 'must be a positive width in px, or null');
          out.push({ col, width });
        });
        return sheet === undefined ? undefined : { type, sheet, columns: out };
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
        const keys = list(own(value, 'keys'), `${path}.keys`, lim.cols);
        const targets = list(own(value, 'targets'), `${path}.targets`, lim.rows);
        const order = list(own(value, 'order'), `${path}.order`, lim.rows);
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

/** Rewrite every formula an LWW operation holds (cell values, rule formulas). */
function mapOperationFormulas(op: LwwOperation, rewrite: (formula: string) => string): LwwOperation {
  if (op.type === 'setCells') {
    let changed = false;
    const cells = op.cells.map((write) => {
      if (write.value === undefined || !write.value.startsWith('=')) return write;
      const value = rewrite(write.value);
      if (value === write.value) return write;
      changed = true;
      return { ...write, value };
    });
    return changed ? { ...op, cells } : op;
  }
  if (op.type === 'setConditionalFormats') {
    const rules = mapRuleFormulas(op.rules, rewrite);
    return rules === op.rules ? op : { ...op, rules: [...rules] };
  }
  return op;
}

/**
 * Move a last-writer-wins operation made before `over` so that it applies
 * after it, the way the grid moves what it already holds:
 *
 * - over `structure`: cells, columns and rules on that sheet move with their
 *   rows and columns, and formulas in written values (on any sheet) are
 *   rewritten like the stored ones; writes to deleted cells or columns are
 *   dropped, and the frozen counts follow the content;
 * - over `sort`: writes to sorted cells follow their row, formulas shifted by
 *   the rows they moved, as the sort shifts them;
 * - over `removeSheet`: an operation on that sheet is dropped;
 * - over `renameSheet` / `renameName`: formulas in written values and rules
 *   are rewritten;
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
    case 'structure':
      return transformOverStructure(op, over, context);
    case 'sort':
      return op.sheet === over.sheet ? transformOverSort(op, over) : op;
    default:
      return op;
  }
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
          const sep = key.indexOf(':');
          const row = Number(key.slice(0, sep));
          const col = Number(key.slice(sep + 1));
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
    case 'setFrozen':
      if (!same) return op;
      return change.axis === 'row'
        ? { ...op, rows: frozenAfterStructureChange(op.rows, change) }
        : { ...op, cols: frozenAfterStructureChange(op.cols, change) };
    case 'setConditionalFormats': {
      if (same) return { ...op, rules: [...adjustRulesForStructureChange(op.rules, change, formulaSheet)] };
      return mapOperationFormulas(op, rewrite);
    }
    case 'setSheetMeta':
      return op;
  }
}

function transformOverSort(op: LwwOperation, over: SortOperation): LwwOperation | null {
  if (op.type !== 'setCells') return op;
  // Where each sorted row's content went
  const to = new Map<number, number>();
  over.order.forEach((src, i) => to.set(src, over.targets[i]));
  const { start, end } = over.range;
  const cells = op.cells.map((write) => {
    const sep = write.key.indexOf(':');
    const row = Number(write.key.slice(0, sep));
    const col = Number(write.key.slice(sep + 1));
    const target = col >= start.col && col <= end.col ? to.get(row) : undefined;
    if (target === undefined || target === row) return write;
    const out: CellWrite = { ...write, key: `${target}:${col}` };
    if (write.value !== undefined && write.value.startsWith('=')) out.value = shiftFormulaReferences(write.value, target - row, 0);
    return out;
  });
  return { ...op, cells };
}

// ─── Inverting ──────────────────────────────────────────

function copy<T>(value: T): T {
  return JSON.parse(JSON.stringify(value)) as T;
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
  switch (op.type) {
    case 'setCells':
      return {
        type: 'setCells',
        sheet: op.sheet,
        cells: op.cells.map((write) => {
          const old = Object.prototype.hasOwnProperty.call(before.cells, write.key) ? before.cells[write.key] : undefined;
          const out: CellWrite = { key: write.key };
          if (write.value !== undefined) out.value = old?.rawValue ?? '';
          if (write.format !== undefined) out.format = old?.format ? copy(old.format) : null;
          return out;
        }),
      };
    case 'setColumnWidths':
      return {
        type: 'setColumnWidths',
        sheet: op.sheet,
        columns: op.columns.map(({ col }) => ({ col, width: before.colWidths?.[String(col)] ?? null })),
      };
    case 'setFrozen':
      return { type: 'setFrozen', sheet: op.sheet, rows: before.frozenRows ?? 0, cols: before.frozenCols ?? 0 };
    case 'setConditionalFormats':
      return { type: 'setConditionalFormats', sheet: op.sheet, rules: copy(before.conditionalFormats ?? []) };
    case 'setSheetMeta':
      return { type: 'setSheetMeta', sheet: op.sheet, meta: before.meta ? copy(before.meta) : null };
  }
}

