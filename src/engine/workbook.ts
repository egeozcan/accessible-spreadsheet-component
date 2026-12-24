/**
 * The whole-workbook JSON format: what a host saves and loads
 * (`getWorkbook()` / `loadWorkbook()` on the grid, `HeadlessWorkbook` on a
 * server). Only what a user authored is stored: no computed values, spills,
 * selection, scroll position or active sheet.
 */
import type {
  BorderStyle,
  CellBorders,
  CellData,
  CellFormat,
  ConditionalFormatRule,
  FilterColumn,
  NumberFormatOptions,
  SelectionRange,
  SheetChart,
  SheetPivot,
  SheetProtection,
  SheetSparkline,
  SheetTable,
  WorkbookCell,
} from '../types.js';
import { BORDER_SIDES, BORDER_STYLES } from '../formats/borders.js';
import { MAX_FORMAT_CODE_LENGTH, formatCodeProblem } from '../formats/code.js';

// Moved to types.ts; kept here so existing imports keep working
export type { WorkbookCell };
import { MAX_COLS, MAX_FORMULA_LENGTH, MAX_ROWS, isValidName } from './parser.js';
import { foldCase } from './values.js';
import { validateSheetName } from '../utils/sheet-names.js';
import { normalizeConditionalRule } from '../utils/conditional-format.js';
import { formatValidationProblems, hasOwn } from '../utils/json.js';
import { hasObjects, objectsOf, readObjects, storeObjects } from '../sheet-objects.js';
import { rangesOverlap } from '../objects/collection.js';

/** A defined name. `sheet` is the id of the sheet its unqualified references point to (null: none). */
export interface WorkbookName {
  name: string;
  refersTo: string;
  sheet: string | null;
}

export interface Workbook {
  format: 'y11n-workbook';
  /** 2 when a sheet has tables, pivot tables, charts or sparklines (2.2 and older cannot read them), else 1 */
  version: 1 | 2;
  /** In tab order */
  sheets: WorkbookSheet[];
  names?: WorkbookName[];
  protection?: { structure?: boolean };
  /**
   * The calculation locale (BCP-47, e.g. `"tr-TR"`): how formulas read and
   * write numbers and dates in text, casing and sort order, the same for
   * every viewer (`FormulaEngineOptions.calcLocale`). Left out means en-US;
   * writers leave it out for en-US.
   */
  calcLocale?: string;
  /** Opaque host data, kept as is (at most 64 KB as JSON) */
  meta?: Record<string, unknown>;
}

export interface WorkbookSheet {
  /** Stable id (`getSheetId()`): letters, digits, `_` and `-`, at most 64 */
  id: string;
  name: string;
  rows: number;
  cols: number;
  /**
   * A local sheet's cells are never stored (`getWorkbook()` leaves them out):
   * the host fills them on load (`sheetCells`), for each viewer.
   */
  local?: true;
  /** Cells by `"row:col"` key */
  cells: Record<string, WorkbookCell>;
  frozenRows?: number;
  frozenCols?: number;
  /** Column widths in px by column index */
  colWidths?: Record<string, number>;
  /** The filter; which rows it hides is worked out again on load */
  filter?: { range: SelectionRange; columns: FilterColumn[] };
  conditionalFormats?: ConditionalFormatRule[];
  protection?: SheetProtection | null;
  tables?: SheetTable[];
  /** How the pivot tables of the sheet are presented (their formulas are in `cells`) */
  pivots?: SheetPivot[];
  charts?: SheetChart[];
  sparklines?: SheetSparkline[];
  /** Opaque host data for this sheet, kept as is */
  meta?: Record<string, unknown>;
}

/** The newest version this release reads. What is written is the oldest that can say it (`requiredVersion()`). */
export const WORKBOOK_VERSION = 2;

/**
 * The version a workbook has to be saved as: 1 unless it has something
 * version 1 readers would drop. So a workbook without tables, pivot tables,
 * charts and sparklines stays readable by 2.2.
 */
export function requiredVersion(sheets: readonly WorkbookSheet[]): 1 | 2 {
  return sheets.some((sheet) => hasObjects(objectsOf(sheet))) ? 2 : 1;
}

/** What `parseWorkbook()` accepts at most. */
export interface WorkbookLimits {
  sheets: number;
  rows: number;
  cols: number;
  /** Stored cells per sheet */
  cellsPerSheet: number;
  /** Stored cells in the whole workbook */
  cells: number;
  /** Characters in a cell's raw value */
  rawValueLength: number;
  /** Characters in a formula (a cell's, a name's, a conditional format's) */
  formulaLength: number;
  names: number;
  conditionalFormatsPerSheet: number;
  /** Tables, pivot tables, charts and sparkline groups on a sheet, of each kind (at most four times what a user may add) */
  objectsPerSheet: number;
  /** Bytes of `meta` as JSON, for the workbook and for each sheet */
  metaBytes: number;
}

export const DEFAULT_WORKBOOK_LIMITS: Readonly<WorkbookLimits> = Object.freeze({
  sheets: 64,
  rows: MAX_ROWS,
  cols: MAX_COLS,
  cellsPerSheet: 250_000,
  cells: 1_000_000,
  rawValueLength: 32_767,
  formulaLength: MAX_FORMULA_LENGTH,
  names: 10_000,
  conditionalFormatsPerSheet: 1_000,
  objectsPerSheet: 4_096,
  metaBytes: 65_536,
});

/** One thing wrong with a workbook: where (`sheets[0].cells["1:2"].format.decimals`) and what. */
export interface WorkbookProblem {
  path: string;
  message: string;
}

/** Thrown by `parseWorkbook()`, with every problem found (up to 100). */
export class WorkbookError extends Error {
  constructor(readonly problems: WorkbookProblem[]) {
    super(formatValidationProblems('Invalid workbook', '(workbook)', problems));
    this.name = 'WorkbookError';
  }
}

const MAX_PROBLEMS = 100;
const SHEET_ID = /^[A-Za-z0-9_-]{1,64}$/;
const CELL_KEY = /^\d+:\d+$/;
const COLUMN_KEY = /^\d+$/;
/** A BCP-47 language tag, roughly: a language and subtags of letters and digits */
const LANGUAGE_TAG = /^[A-Za-z]{2,3}(-[A-Za-z0-9]{2,8})*$/;
const NUMBER_TYPES = new Set(['number', 'currency', 'percent', 'scientific', 'date', 'custom']);
const BOOLEAN_FORMAT_KEYS = ['bold', 'italic', 'underline', 'strikethrough', 'wrap'] as const;
/**
 * Colours as CSS colour values only: hex, rgb()/hsl() with numbers, or a
 * keyword. They are set on other users' grids, so nothing else gets through.
 */
const COLOR = /^(#[0-9a-fA-F]{3,8}|(rgba?|hsla?)\(\s*[-+0-9.%,\s/]*\)|[a-zA-Z]{1,32})$/;

/** The deepest indent of a cell, in steps, as in Excel. */
export const MAX_INDENT = 15;

/** Font family names that can go into a style as they are: nothing that ends a declaration or loads anything. */
export function isFontFamily(value: unknown): value is string {
  return typeof value === 'string' && value.length <= 128 && value.trim() !== '' && /^[\p{L}\p{M}\p{N} \-,"']+$/u.test(value) && /^[^"']*(("[^"']*"|'[^"']*')[^"']*)*$/.test(value);
}

type Json = Record<string, unknown>;

/** An own property: a key named `__proto__` or `constructor` in the input is data, never the prototype. */
export function own(object: Json, key: string): unknown {
  return hasOwn(object, key) ? object[key] : undefined;
}

export function isObject(value: unknown): value is Json {
  return typeof value === 'object' && value !== null && !Array.isArray(value);
}

export function isIndex(value: unknown, below: number): value is number {
  return Number.isInteger(value) && (value as number) >= 0 && (value as number) < below;
}

/** A custom column width in px, as stored. */
export function isColumnWidth(width: unknown): width is number {
  return typeof width === 'number' && Number.isFinite(width) && width > 0 && width <= 100_000;
}

/** `"row:col"` inside a sheet of `rows` x `cols`. */
export function isCellKey(key: string, rows: number, cols: number): boolean {
  const sep = key.indexOf(':');
  return CELL_KEY.test(key) && isIndex(Number(key.slice(0, sep)), rows) && isIndex(Number(key.slice(sep + 1)), cols);
}

/** A stable sheet id: 1 to 64 letters, digits, `_` or `-`. */
export function isSheetId(value: unknown): value is string {
  return typeof value === 'string' && SHEET_ID.test(value);
}

/**
 * The checks `parseWorkbook()` makes of each part of a workbook, shared with
 * `parseOperations()` so a value that one accepts the other accepts too.
 * Each returns a clean copy, or undefined after reporting what is wrong
 * through `problem`. Internal: not exported from the package.
 */
export function workbookValidators(lim: WorkbookLimits, problem: (path: string, message: string) => void) {
  const meta = (value: unknown, path: string): Record<string, unknown> | undefined => {
    if (value === undefined) return undefined;
    if (!isObject(value)) return problem(path, 'must be an object'), undefined;
    let text: string;
    try {
      text = JSON.stringify(value);
    } catch {
      return problem(path, 'must be plain JSON data'), undefined;
    }
    if (text.length > lim.metaBytes) return problem(path, `must be at most ${lim.metaBytes} bytes as JSON`), undefined;
    return JSON.parse(text) as Record<string, unknown>;
  };

  const text = (value: unknown, path: string, max: number): string | undefined => {
    if (typeof value !== 'string') return problem(path, 'must be text'), undefined;
    if (value.length > max) return problem(path, `must be at most ${max} characters`), undefined;
    return value;
  };

  const color = (value: unknown, path: string): string | undefined => {
    if (typeof value !== 'string' || value.length > 64 || !COLOR.test(value.trim())) {
      return problem(path, 'must be a CSS color (#rgb, #rrggbb, rgb(), hsl() or a color name)'), undefined;
    }
    return value;
  };

  const numberFormat = (value: unknown, path: string): NumberFormatOptions | undefined => {
    if (!isObject(value)) return problem(path, 'must be an object'), undefined;
    const type = own(value, 'type');
    if (typeof type !== 'string' || !NUMBER_TYPES.has(type)) {
      return problem(`${path}.type`, 'must be number, currency, percent, scientific, date or custom'), undefined;
    }
    const out: NumberFormatOptions = { type: type as NumberFormatOptions['type'] };
    const decimals = own(value, 'decimals');
    if (decimals !== undefined) {
      if (Number.isInteger(decimals) && (decimals as number) >= 0 && (decimals as number) <= 20) out.decimals = decimals as number;
      else problem(`${path}.decimals`, 'must be a whole number from 0 to 20');
    }
    const symbol = own(value, 'currencySymbol');
    if (symbol !== undefined) {
      const s = text(symbol, `${path}.currencySymbol`, 8);
      if (s !== undefined) out.currencySymbol = s;
    }
    const sep = own(value, 'thousandsSep');
    if (sep !== undefined) {
      if (typeof sep === 'boolean') out.thousandsSep = sep;
      else problem(`${path}.thousandsSep`, 'must be true or false');
    }
    const pattern = own(value, 'datePattern');
    if (pattern !== undefined) {
      const s = text(pattern, `${path}.datePattern`, 64);
      if (s !== undefined) out.datePattern = s;
    }
    if (type === 'custom') {
      const code = text(own(value, 'code'), `${path}.code`, MAX_FORMAT_CODE_LENGTH);
      if (code === undefined) return undefined;
      const wrong = code === '' ? { reason: 'empty', position: 0 } : formatCodeProblem(code);
      if (wrong) return problem(`${path}.code`, `must be a number format code (${wrong.reason}, at character ${wrong.position + 1})`), undefined;
      out.code = code;
    }
    return out;
  };

  /** The lines around a cell; undefined when there are none left to store. */
  const borders = (value: unknown, path: string): CellBorders | undefined => {
    if (!isObject(value)) return problem(path, 'must be an object'), undefined;
    const out: CellBorders = {};
    for (const side of BORDER_SIDES) {
      const edge = own(value, side);
      if (edge === undefined) continue;
      const style = isObject(edge) ? own(edge, 'style') : undefined;
      if (!isObject(edge) || !(BORDER_STYLES as readonly unknown[]).includes(style)) {
        problem(`${path}.${side}`, `must have a style: ${BORDER_STYLES.join(', ')}`);
        continue;
      }
      const line = own(edge, 'color');
      const c = line === undefined ? undefined : color(line, `${path}.${side}.color`);
      out[side] = { style: style as BorderStyle, ...(c === undefined ? {} : { color: c }) };
    }
    return Object.keys(out).length > 0 ? out : undefined;
  };

  const cellFormat = (value: unknown, path: string): CellFormat | undefined => {
    if (!isObject(value)) return problem(path, 'must be an object'), undefined;
    const out: CellFormat = {};
    for (const key of BOOLEAN_FORMAT_KEYS) {
      const v = own(value, key);
      if (v === undefined) continue;
      if (typeof v === 'boolean') out[key] = v;
      else problem(`${path}.${key}`, 'must be true or false');
    }
    for (const key of ['textColor', 'backgroundColor'] as const) {
      const v = own(value, key);
      if (v === undefined) continue;
      const c = color(v, `${path}.${key}`);
      if (c !== undefined) out[key] = c;
    }
    const align = own(value, 'textAlign');
    if (align !== undefined) {
      if (align === 'left' || align === 'center' || align === 'right') out.textAlign = align;
      else problem(`${path}.textAlign`, 'must be left, center or right');
    }
    const valign = own(value, 'verticalAlign');
    if (valign !== undefined) {
      if (valign === 'top' || valign === 'middle' || valign === 'bottom') out.verticalAlign = valign;
      else problem(`${path}.verticalAlign`, 'must be top, middle or bottom');
    }
    const size = own(value, 'fontSize');
    if (size !== undefined) {
      if (typeof size === 'number' && Number.isFinite(size) && size >= 6 && size <= 96) out.fontSize = size;
      else problem(`${path}.fontSize`, 'must be a number from 6 to 96');
    }
    const family = own(value, 'fontFamily');
    if (family !== undefined) {
      if (isFontFamily(family)) out.fontFamily = family;
      else problem(`${path}.fontFamily`, 'must be font names of letters, digits, spaces, "-", "," and quotes, at most 128 characters');
    }
    const indent = own(value, 'indent');
    if (indent !== undefined) {
      if (isIndex(indent, MAX_INDENT + 1)) out.indent = indent;
      else problem(`${path}.indent`, `must be a whole number from 0 to ${MAX_INDENT}`);
    }
    const lines = own(value, 'borders');
    if (lines !== undefined) {
      const b = borders(lines, `${path}.borders`);
      if (b) out.borders = b;
    }
    const nf = own(value, 'numberFormat');
    if (nf !== undefined) {
      const n = numberFormat(nf, `${path}.numberFormat`);
      if (n) out.numberFormat = n;
    }
    return out;
  };

  /** A range on a sheet of the given size. */
  const range = (value: unknown, path: string, rows: number, cols: number): SelectionRange | undefined => {
    const start = isObject(value) ? own(value, 'start') : undefined;
    const end = isObject(value) ? own(value, 'end') : undefined;
    if (!isObject(start) || !isObject(end)) return problem(path, 'must have start and end'), undefined;
    const r0 = own(start, 'row');
    const c0 = own(start, 'col');
    const r1 = own(end, 'row');
    const c1 = own(end, 'col');
    if (!isIndex(r0, rows) || !isIndex(r1, rows) || !isIndex(c0, cols) || !isIndex(c1, cols) || r0 > r1 || c0 > c1) {
      return problem(path, 'must be a range inside the sheet, start before end'), undefined;
    }
    return { start: { row: r0, col: c0 }, end: { row: r1, col: c1 } };
  };

  /** The longest text anywhere in a (normalized, so shallow) value. */
  const longest = (value: unknown, depth = 0): number => {
    if (typeof value === 'string') return value.length;
    if (depth > 8 || typeof value !== 'object' || value === null) return 0;
    return Math.max(0, ...Object.values(value).map((v) => longest(v, depth + 1)));
  };

  /** A stored cell: its raw value, format and flags. */
  const cell = (value: unknown, path: string): WorkbookCell | undefined => {
    if (!isObject(value)) return problem(path, 'must be an object'), undefined;
    const raw = own(value, 'rawValue');
    const max = typeof raw === 'string' && raw.startsWith('=') ? lim.formulaLength : lim.rawValueLength;
    const rawValue = text(raw, `${path}.rawValue`, max);
    if (rawValue === undefined) return undefined;
    const stored: WorkbookCell = { rawValue };
    const format = own(value, 'format');
    if (format !== undefined) {
      const f = cellFormat(format, `${path}.format`);
      if (f && Object.keys(f).length > 0) stored.format = f;
    }
    for (const flag of ['readOnly', 'unlocked'] as const) {
      const v = own(value, flag);
      if (v === true) stored[flag] = true;
      else if (v !== undefined && v !== false) problem(`${path}.${flag}`, 'must be true or left out');
    }
    return stored;
  };

  /** A conditional-format rule on a sheet of `rows` x `cols` (its id is the caller's to check for uniqueness). */
  const conditionalRule = (rule: unknown, path: string, rows: number, cols: number): ConditionalFormatRule | undefined => {
    const id = isObject(rule) ? own(rule, 'id') : undefined;
    if (typeof id !== 'string' || id === '' || id.length > 128) {
      return problem(`${path}.id`, 'must be a unique text of at most 128 characters'), undefined;
    }
    let normalized: ConditionalFormatRule;
    try {
      normalized = normalizeConditionalRule(rule as unknown as ConditionalFormatRule, id);
    } catch (e) {
      return problem(path, (e as Error).message), undefined;
    }
    if (!range(normalized.range, `${path}.range`, rows, cols)) return undefined;
    if (longest(normalized) > lim.formulaLength) {
      return problem(path, `texts must be at most ${lim.formulaLength} characters`), undefined;
    }
    const style = normalized.format;
    for (const key of ['textColor', 'backgroundColor'] as const) {
      if (style?.[key] !== undefined && color(style[key], `${path}.format.${key}`) === undefined) return undefined;
    }
    const cond = normalized.condition;
    if (cond.type === 'dataBar') {
      for (const key of ['color', 'negativeColor'] as const) {
        if (cond[key] !== undefined && color(cond[key], `${path}.condition.${key}`) === undefined) return undefined;
      }
    }
    return normalized;
  };

  return { meta, text, color, numberFormat, borders, cellFormat, range, cell, conditionalRule };
}

/**
 * Bring a saved workbook up to the current version, one version at a time
 * (`v → v + 1`). Version 2 only added fields (tables, pivot tables, charts,
 * sparklines), so this checks the version and returns the input as it is.
 *
 * @throws {WorkbookError} If the version is unknown or newer than this release reads
 */
export function migrateWorkbook(json: unknown): unknown {
  if (!isObject(json)) return json;
  const version = own(json, 'version');
  if (!Number.isInteger(version) || (version as number) < 1) {
    throw new WorkbookError([{ path: 'version', message: 'must be a whole number from 1' }]);
  }
  if ((version as number) > WORKBOOK_VERSION) {
    throw new WorkbookError([
      { path: 'version', message: `version ${String(version)} is newer than this release reads (${WORKBOOK_VERSION})` },
    ]);
  }
  // A later version that encodes something differently adds a step here: if (version === 2) json = v2ToV3(json); ...
  return json;
}

/**
 * Check a workbook from outside (a file, a request, a database) and return
 * a clean copy of it: known fields only (unknown ones are dropped), with
 * every value checked and bounded by `limits`. Older versions are migrated.
 *
 * @throws {WorkbookError} With every problem found, each with its path
 */
export function parseWorkbook(json: unknown, limits: Partial<WorkbookLimits> = {}): Workbook {
  const lim: WorkbookLimits = { ...DEFAULT_WORKBOOK_LIMITS, ...limits };
  const problems: WorkbookProblem[] = [];
  const problem = (path: string, message: string): void => {
    if (problems.length < MAX_PROBLEMS) problems.push({ path, message });
  };
  const done = (): void => {
    if (problems.length > 0) throw new WorkbookError(problems);
  };

  if (!isObject(json)) throw new WorkbookError([{ path: '', message: 'a workbook must be an object' }]);
  if (own(json, 'format') !== 'y11n-workbook') problem('format', 'must be "y11n-workbook"');
  done();
  const input = migrateWorkbook(json) as Json;

  const check = workbookValidators(lim, problem);
  const { meta, text, range, cell, conditionalRule } = check;

  const out: Workbook = { format: 'y11n-workbook', version: 1, sheets: [] };
  const sheets = own(input, 'sheets');
  if (!Array.isArray(sheets) || sheets.length === 0) problem('sheets', 'must be a list of at least one sheet');
  else if (sheets.length > lim.sheets) problem('sheets', `must be at most ${lim.sheets} sheets`);
  done();

  const ids = new Set<string>();
  const names: string[] = [];
  let totalCells = 0;
  const tableNames = new Set<string>();
  const tableIds = new Set<string>();
  (sheets as unknown[]).forEach((value, index) => {
    const path = `sheets[${index}]`;
    if (!isObject(value)) return problem(path, 'must be an object');
    const id = own(value, 'id');
    if (typeof id !== 'string' || !SHEET_ID.test(id)) problem(`${path}.id`, 'must be 1 to 64 letters, digits, _ or -');
    else if (ids.has(id)) problem(`${path}.id`, `"${id}" is the id of another sheet`);
    else ids.add(id);
    const name = own(value, 'name');
    if (typeof name !== 'string') problem(`${path}.name`, 'must be text');
    else {
      const wrong = validateSheetName(name, names);
      if (wrong) problem(`${path}.name`, wrong);
      names.push(name);
    }
    const rows = own(value, 'rows');
    const cols = own(value, 'cols');
    const rowsOk = Number.isInteger(rows) && (rows as number) >= 1 && (rows as number) <= lim.rows;
    const colsOk = Number.isInteger(cols) && (cols as number) >= 1 && (cols as number) <= lim.cols;
    if (!rowsOk) problem(`${path}.rows`, `must be a whole number from 1 to ${lim.rows}`);
    if (!colsOk) problem(`${path}.cols`, `must be a whole number from 1 to ${lim.cols}`);
    const R = rowsOk ? (rows as number) : lim.rows;
    const C = colsOk ? (cols as number) : lim.cols;
    const sheet: WorkbookSheet = { id: id as string, name: name as string, rows: R, cols: C, cells: {} };

    const local = own(value, 'local');
    if (local === true) sheet.local = true;
    else if (local !== undefined && local !== false) problem(`${path}.local`, 'must be true or left out');

    const cells = own(value, 'cells');
    if (cells !== undefined && !isObject(cells)) problem(`${path}.cells`, 'must be an object keyed by "row:col"');
    else if (cells) {
      const keys = Object.keys(cells);
      totalCells += keys.length;
      if (keys.length > lim.cellsPerSheet) problem(`${path}.cells`, `must be at most ${lim.cellsPerSheet} cells`);
      else if (totalCells > lim.cells) problem(`${path}.cells`, `the workbook must have at most ${lim.cells} cells`);
      else {
        for (const key of keys) {
          const cellPath = `${path}.cells[${JSON.stringify(key)}]`;
          if (!isCellKey(key, lim.rows, lim.cols)) {
            problem(cellPath, 'must be a "row:col" key');
            continue;
          }
          const stored = cell(cells[key], cellPath);
          if (stored) sheet.cells[key] = stored;
        }
      }
    }

    for (const key of ['frozenRows', 'frozenCols'] as const) {
      const v = own(value, key);
      if (v === undefined) continue;
      if (isIndex(v, (key === 'frozenRows' ? R : C) + 1)) {
        if (v > 0) sheet[key] = v;
      } else problem(`${path}.${key}`, 'must be a whole number, at most the sheet size');
    }

    const widths = own(value, 'colWidths');
    if (widths !== undefined) {
      if (!isObject(widths)) problem(`${path}.colWidths`, 'must be an object keyed by column index');
      else {
        const out: Record<string, number> = {};
        for (const [key, width] of Object.entries(widths)) {
          if (!COLUMN_KEY.test(key) || !isIndex(Number(key), C)) problem(`${path}.colWidths[${JSON.stringify(key)}]`, 'must be a column of the sheet');
          else if (!isColumnWidth(width)) {
            problem(`${path}.colWidths[${JSON.stringify(key)}]`, 'must be a positive width in px');
          } else out[String(Number(key))] = width;
        }
        if (Object.keys(out).length > 0) sheet.colWidths = out;
      }
    }

    const filter = own(value, 'filter');
    if (filter !== undefined && filter !== null) {
      const fpath = `${path}.filter`;
      if (!isObject(filter)) problem(fpath, 'must be an object');
      else {
        const area = range(own(filter, 'range'), `${fpath}.range`, R, C);
        const columns = own(filter, 'columns') ?? [];
        if (!Array.isArray(columns)) problem(`${fpath}.columns`, 'must be a list');
        else if (area) {
          const seen = new Set<number>();
          const kept: FilterColumn[] = [];
          columns.forEach((column, i) => {
            const cpath = `${fpath}.columns[${i}]`;
            const col = isObject(column) ? own(column, 'col') : undefined;
            const values = isObject(column) ? own(column, 'values') : undefined;
            if (!Number.isInteger(col) || (col as number) < area.start.col || (col as number) > area.end.col || seen.has(col as number)) {
              return problem(`${cpath}.col`, 'must be a column of the filter range, once');
            }
            if (!Array.isArray(values) || values.length > lim.cellsPerSheet || values.some((v) => typeof v !== 'string' || v.length > lim.rawValueLength)) {
              return problem(`${cpath}.values`, 'must be a list of texts');
            }
            seen.add(col as number);
            kept.push({ col: col as number, values: [...(values as string[])] });
          });
          sheet.filter = { range: area, columns: kept };
        }
      }
    }

    const rules = own(value, 'conditionalFormats');
    if (rules !== undefined) {
      if (!Array.isArray(rules)) problem(`${path}.conditionalFormats`, 'must be a list');
      else if (rules.length > lim.conditionalFormatsPerSheet) {
        problem(`${path}.conditionalFormats`, `must be at most ${lim.conditionalFormatsPerSheet} rules`);
      } else {
        const ruleIds = new Set<string>();
        const kept: ConditionalFormatRule[] = [];
        rules.forEach((rule, i) => {
          const rpath = `${path}.conditionalFormats[${i}]`;
          const id = isObject(rule) ? own(rule, 'id') : undefined;
          if (typeof id !== 'string' || id === '' || id.length > 128 || ruleIds.has(id)) {
            return problem(`${rpath}.id`, 'must be a unique text of at most 128 characters');
          }
          const normalized = conditionalRule(rule, rpath, R, C);
          if (!normalized) return;
          ruleIds.add(id);
          kept.push(normalized);
        });
        if (kept.length > 0) sheet.conditionalFormats = kept;
      }
    }

    const protection = own(value, 'protection');
    if (protection === null) sheet.protection = null;
    else if (protection !== undefined) {
      if (!isObject(protection)) problem(`${path}.protection`, 'must be an object or null');
      else {
        const allow = own(protection, 'allowFilter');
        if (allow !== undefined && typeof allow !== 'boolean') problem(`${path}.protection.allowFilter`, 'must be true or false');
        sheet.protection = typeof allow === 'boolean' ? { allowFilter: allow } : {};
      }
    }

    const objects = readObjects(
      value,
      { path, rows: R, cols: C, formulaLength: lim.formulaLength, problem, check },
      (limit) => Math.min(lim.objectsPerSheet, limit * 4)
    );
    objects.tables.forEach((table, i) => {
      const tpath = `${path}.tables (${table.id})`;
      if (tableNames.has(foldCase(table.name))) problem(tpath, `"${table.name}" is the name of another table`);
      tableNames.add(foldCase(table.name));
      if (tableIds.has(table.id)) problem(tpath, `"${table.id}" is the id of another table`);
      tableIds.add(table.id);
      if (objects.tables.slice(0, i).some((other) => rangesOverlap(other.range, table.range))) problem(tpath, 'overlaps another table');
    });
    storeObjects(sheet, objects);

    const sheetMeta = meta(own(value, 'meta'), `${path}.meta`);
    if (sheetMeta) sheet.meta = sheetMeta;
    out.sheets.push(sheet);
  });

  const definedNames = own(input, 'names');
  if (definedNames !== undefined) {
    if (!Array.isArray(definedNames)) problem('names', 'must be a list');
    else if (definedNames.length > lim.names) problem('names', `must be at most ${lim.names} names`);
    else {
      const seen = new Set<string>();
      out.names = [];
      definedNames.forEach((value, i) => {
        const path = `names[${i}]`;
        if (!isObject(value)) return problem(path, 'must be an object');
        const name = own(value, 'name');
        if (typeof name !== 'string' || name.length > 255 || !isValidName(name)) return problem(`${path}.name`, 'is not a valid name');
        if (seen.has(foldCase(name))) return problem(`${path}.name`, `"${name}" is defined twice`);
        if (tableNames.has(foldCase(name))) return problem(`${path}.name`, `"${name}" is the name of a table`);
        seen.add(foldCase(name));
        const refersTo = text(own(value, 'refersTo'), `${path}.refersTo`, lim.formulaLength);
        const sheet = own(value, 'sheet');
        if (sheet !== null && (typeof sheet !== 'string' || !ids.has(sheet))) {
          return problem(`${path}.sheet`, 'must be the id of a sheet, or null');
        }
        if (refersTo !== undefined) out.names!.push({ name, refersTo, sheet: sheet as string | null });
      });
    }
  }

  const protection = own(input, 'protection');
  if (protection !== undefined) {
    if (!isObject(protection)) problem('protection', 'must be an object');
    else {
      const structure = own(protection, 'structure');
      if (structure !== undefined && typeof structure !== 'boolean') problem('protection.structure', 'must be true or false');
      out.protection = typeof structure === 'boolean' ? { structure } : {};
    }
  }

  const calcLocale = own(input, 'calcLocale');
  if (calcLocale !== undefined) {
    if (typeof calcLocale !== 'string' || calcLocale.length > 35 || !LANGUAGE_TAG.test(calcLocale)) {
      problem('calcLocale', 'must be a language tag such as "tr-TR"');
    } else out.calcLocale = calcLocale;
  }

  const bookMeta = meta(own(input, 'meta'), 'meta');
  if (bookMeta) out.meta = bookMeta;
  done();
  out.version = requiredVersion(out.sheets);
  return out;
}

/**
 * Cells as the engine and the grid hold them, from the JSON form (or a
 * `GridData` map, passed through). Display values are left to `prepareCells()`.
 */
export function cellEntries(cells: Map<string, CellData> | Record<string, WorkbookCell>): Iterable<[string, CellData]> {
  if (cells instanceof Map) return cells;
  return Object.entries(cells).map(([key, cell]): [string, CellData] => {
    const data: CellData = { rawValue: cell.rawValue, displayValue: '', type: 'text' };
    if (cell.format) data.format = cell.format;
    if (cell.readOnly) data.readOnly = true;
    if (cell.unlocked) data.unlocked = true;
    return [key, data];
  });
}
