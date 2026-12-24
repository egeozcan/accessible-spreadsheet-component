/**
 * What code gives the grid, checked before it is taken: nothing is accepted
 * that `parseWorkbook()` or `parseOperations()` would refuse later, when the
 * workbook is loaded or another grid gets the change. The checks are those of
 * the loader. They throw a `RangeError` that says what is wrong.
 */
import { MAX_FORMULA_LENGTH } from '../engine/parser.js';
import { DEFAULT_WORKBOOK_LIMITS as LIMITS, isCellKey, isIndex, isSheetId, workbookValidators } from '../engine/workbook.js';
import type { CellFormatChange } from '../formats/merge.js';
import type { Operation } from '../collab/operation-types.js';
import { findObject } from '../objects/collection.js';
import type { WorkbookView } from '../objects/command.js';
import { type ObjectKey, type SheetObject, objectKind } from '../sheet-objects.js';
import { type AddSheetOptions, type BorderEdge, type CellFormat, type ConditionalFormatRule, type GridData, type SelectionRange, coordToRef, parseKey } from '../types.js';

export const MAX_NAME_LENGTH = 255;

/** What was given can't be stored: `reason` says why, after the name of the method. */
function refuse(reason: string): never {
  throw new RangeError(reason);
}

function check<T>(read: (validators: ReturnType<typeof workbookValidators>) => T): T {
  const problems: string[] = [];
  const out = read(workbookValidators(LIMITS, (path, message) => void problems.push(`${path} ${message}`)));
  return problems.length > 0 ? refuse(problems[0]) : out;
}

/**
 * How many characters a cell can hold when it is less than `rawValue` has, else
 * null: fewer for a formula than for text. Whole sheets of cells, which may come
 * from a grid, can have the longer formulas that inserting rows makes (`whole`).
 */
export function exceededLimit(rawValue: string, whole = false): number | null {
  const limit = !rawValue.startsWith('=') ? LIMITS.rawValueLength : whole ? LIMITS.formulaLength : MAX_FORMULA_LENGTH;
  return rawValue.length > limit ? limit : null;
}

/** @param at - Key of the cell it is for */
export function checkText(rawValue: string, method: string, at: string, whole = false): void {
  if (typeof rawValue !== 'string') refuse(`${method}: the value for ${coordToRef(parseKey(at))} must be text`);
  const limit = exceededLimit(rawValue, whole);
  if (limit !== null) {
    refuse(`${method}: the ${rawValue.startsWith('=') ? 'formula' : 'text'} for ${coordToRef(parseKey(at))} has more than ${limit} characters`);
  }
}

/** Whether a `before-change` listener made a value too long; if so, the console says it. */
export function isTooLong(rawValue: string, at: string): boolean {
  try {
    checkText(rawValue, 'before-change', at);
    return false;
  } catch (e) {
    console.error(`y11n-spreadsheet: a value was left out. ${(e as Error).message}`);
    return true;
  }
}

/** What code writes into cells. */
export function checkWrites(writes: ReadonlyArray<{ id: string; before: string; after: string }>, method: string): void {
  for (const { id, before, after } of writes) if (after !== before) checkText(after, method, id);
}

/** A format, or a change to one, where a property that is undefined and a line that is null are removed. */
export function checkFormat({ borders, ...rest }: CellFormatChange, method: string): void {
  const lines = Object.entries(borders ?? {}).filter(([, edge]) => edge !== null && edge !== undefined);
  check((v) => v.cellFormat({ ...rest, ...(lines.length > 0 ? { borders: Object.fromEntries(lines) } : {}) }, method));
}

export function checkEdge(edge: BorderEdge | null, method: string): void {
  if (edge) check((v) => v.borders({ top: edge }, method));
}

export function checkKey(key: string, rows: number, cols: number, method: string): void {
  if (typeof key !== 'string' || !isCellKey(key, rows, cols)) refuse(`${method}: "${key}" is not a cell of the sheet (${rows} rows, ${cols} columns)`);
}

/**
 * The cells of a sheet. Those of a local sheet are never stored or sent, so
 * only their places count there.
 */
export function checkCells(data: GridData | undefined, method: string, local = false): void {
  const known = new WeakSet<CellFormat>();
  for (const [key, cell] of data ?? []) {
    checkKey(key, LIMITS.rows, LIMITS.cols, method);
    // Values of a spill and what formulas gave are computed again
    if (local) continue;
    checkText(cell.rawValue, method, key, true);
    const { format } = cell;
    if (!format || known.has(format)) continue;
    known.add(format);
    checkFormat(format, `${method}: the format of ${coordToRef(parseKey(key))}`);
  }
}

/**
 * Data given as a property, where nobody can catch an error: whether it can
 * be taken. If not, the console says why.
 */
export function isStorableData(data: GridData, local: boolean): boolean {
  try {
    checkCells(data, 'data', local);
    return true;
  } catch (e) {
    console.error(`y11n-spreadsheet: the data was not taken over. ${(e as Error).message}`);
    return false;
  }
}

export function checkRule(rule: ConditionalFormatRule, rows: number, cols: number, method: string): void {
  check((v) => v.conditionalRule(rule, method, rows, cols));
}

/** Whether a sheet can't have that many conditional formats. */
export const tooManyRules = (count: number): boolean => count > LIMITS.conditionalFormatsPerSheet;

export function checkRuleCount(count: number, method: string): void {
  if (tooManyRules(count)) refuse(`${method}: a sheet has at most ${LIMITS.conditionalFormatsPerSheet} conditional formats`);
}

/** A host's own data. */
export function checkMeta(meta: Record<string, unknown> | null, method: string, orNull = false): void {
  if (orNull && meta === null) return;
  if (typeof meta !== 'object' || meta === null || Array.isArray(meta)) throw new TypeError(`${method}: meta must be an object${orNull ? ' or null' : ''}`);
  check((v) => v.meta(meta, `${method}: meta`));
}

/** A number of rows or columns as one a sheet can have. */
export const sheetSize = (count: number, axis: 'rows' | 'cols'): number => Math.min(LIMITS[axis], Math.max(1, Math.round(count) || 1));

/** A range as given to a method, with its start first. */
export function checkedRange(range: SelectionRange, rows: number, cols: number, method: string): SelectionRange {
  const start = range?.start;
  const end = range?.end;
  const isLine = (n: unknown): n is number => Number.isInteger(n) && (n as number) >= 0;
  if (!start || !end || ![start.row, start.col, end.row, end.col].every(isLine)) {
    refuse(`${method}: range must have non-negative integer start and end coordinates`);
  }
  const ordered: SelectionRange = {
    start: { row: Math.min(start.row, end.row), col: Math.min(start.col, end.col) },
    end: { row: Math.max(start.row, end.row), col: Math.max(start.col, end.col) },
  };
  if (ordered.end.row >= rows || ordered.end.col >= cols) refuse(`${method}: the range is outside the grid (${rows} rows, ${cols} columns)`);
  return ordered;
}

/** Column widths by index, null for the default. */
export function checkedWidths(widths: Record<number, number | null>, cols: number, method: string): Array<{ col: number; width: number | null }> {
  return Object.entries(widths).map(([key, width]) => {
    const col = Number(key);
    if (!isIndex(col, cols)) refuse(`${method}: column ${key} is outside the grid (${cols} columns)`);
    if (width !== null && !(typeof width === 'number' && Number.isFinite(width) && width > 0)) {
      refuse(`${method}: the width of column ${key} must be a positive number or null`);
    }
    return { col, width };
  });
}

/** A new sheet: its id, size, cells (inside of it, as other grids are sent them) and `meta`. */
export function checkSheet(options: AddSheetOptions, size: { rows: number; cols: number }, sheets: readonly string[], method: string): void {
  const { id, rows = size.rows, cols = size.cols, data, local = false, meta } = options;
  if (id !== undefined && (typeof id !== 'string' || id === '')) throw new TypeError(`${method}: id must be a non-empty string`);
  if (id !== undefined && !isSheetId(id)) refuse(`${method}: the id must be 1 to 64 letters, digits, "_" or "-"`);
  if (id !== undefined && sheets.includes(id)) refuse(`${method}: there is already a sheet with the id "${id}"`);
  if (sheets.length >= LIMITS.sheets) refuse(`${method}: a workbook holds at most ${LIMITS.sheets} sheets`);
  if (!(Math.round(rows) <= LIMITS.rows && Math.round(cols) <= LIMITS.cols)) refuse(`${method}: a sheet has at most ${LIMITS.rows} rows and ${LIMITS.cols} columns`);
  if (meta !== undefined) checkMeta(meta, method);
  checkCells(data, method, local);
  if (!local) for (const key of data?.keys() ?? []) checkKey(key, sheetSize(rows, 'rows'), sheetSize(cols, 'cols'), method);
}

/** @param whole - All names of a workbook, which may come from one (`exceededLimit()`) */
export function checkNames(names: ReadonlyArray<{ name: string; refersTo: string }>, method: string, whole = false): void {
  if (names.length > LIMITS.names) refuse(`${method}: a workbook has at most ${LIMITS.names} names`);
  for (const { name, refersTo } of names) {
    if (name.length > MAX_NAME_LENGTH) refuse(`${method}: a name has at most ${MAX_NAME_LENGTH} characters`);
    const limit = exceededLimit(refersTo.startsWith('=') ? refersTo : `=${refersTo}`, whole);
    if (limit !== null) refuse(`${method}: the formula of "${name}" has more than ${limit} characters`);
  }
}

/** The values a filter keeps, as given. */
export function checkFilterValues(values: ReadonlySet<string> | undefined, method: string): void {
  for (const value of values ?? []) if (value.length > LIMITS.rawValueLength) refuse(`${method}: a value has more than ${LIMITS.rawValueLength} characters`);
}

/**
 * What a workbook could not store of the objects some operations write, or
 * null: the last check before a command is made, for whatever its feature
 * has not looked at.
 */
export function objectProblem(ops: readonly Operation[], view: WorkbookView): string | null {
  const problems: string[] = [];
  const problem = (path: string, message: string) => void problems.push(`${path} ${message}`);
  const check = workbookValidators(LIMITS, problem);
  const added = new Map<string, Set<string>>();
  for (const op of ops) {
    if (op.type !== 'setObject' && op.type !== 'setTable' && op.type !== 'renameTable') continue;
    const sheet = view.sheet(op.sheet);
    if (!sheet) continue;
    const list: ObjectKey = op.type === 'setObject' ? op.list : 'tables';
    const object: SheetObject | undefined =
      op.type === 'setObject' ? op.object : op.type === 'setTable' ? op.table : { ...findObject(sheet.objects().tables, op.table)!, name: op.to };
    const kind = objectKind(list);
    const { rows, cols } = sheet;
    if (!kind.normalize(object, { path: list, rows, cols, formulaLength: LIMITS.formulaLength, problem, check }) && problems.length === 0) problem(list, 'is not valid');
    if (problems.length > 0) return problems[0];
    if (op.type === 'renameTable' || findObject<SheetObject>(sheet.objects()[list], object.id)) continue;
    const key = `${sheet.id} ${list}`;
    const ids = added.get(key) ?? new Set();
    added.set(key, ids.add(object.id));
    const most = Math.min(LIMITS.objectsPerSheet, kind.limit * 4);
    if (sheet.objects()[list].length + ids.size > most) return `${list} must be at most ${most}`;
  }
  return null;
}
