/**
 * A workbook computed without a grid: what a server uses to read a saved
 * workbook (for an AI assistant, an export, a check). It computes and
 * displays every cell exactly as `<y11n-spreadsheet>` does, through the same
 * engine and `display.ts`.
 *
 * Validation does not bound compute: a legal formula like
 * `=SEQUENCE(1000000, 10)` is expensive. Run it in a `worker_threads`
 * Worker with a timeout and `resourceLimits` when the workbook is untrusted.
 */
import {
  type CellData,
  type CellValue,
  type FormulaFunction,
  type FormulaFunctionOptions,
  type GridData,
  type NumberFormatOptions,
  type SelectionRange,
  type SheetChart,
  type SheetSizeOptions,
  type TableInfo,
  coordToRef,
  parseKey,
  refToCoord,
} from '../types.js';
import type { ChartData } from '../charts/data.js';
import { chartTitle, describeChart } from '../charts/describe.js';
import { type ChartCells, sourceChart } from '../charts/source.js';
import { resolveLocalization } from '../i18n/messages.js';
import { engineChartCells } from './chart-cells.js';
import { sheetSizeFor } from '../utils/cells.js';
import { parseA1Range } from '../utils/conditional-format.js';
import { applyDisplay, displayText, hasTextFormat, numberFormatOf, prepareCells, setPivotFormats } from './display.js';
import { filteredRows } from './filter.js';
import { type EngineCell, FormulaEngine } from './formula-engine.js';
import { cellGoal } from './goal-cells.js';
import { type SheetObjects, fitSheetObjects, objectsOf } from '../sheet-objects.js';
import { type GoalSeekResult, goalSeek } from '../whatif/goal-seek.js';
import { jsonClone } from '../utils/json.js';
import { type WorkbookCell, type WorkbookLimits, cellEntries, parseWorkbook } from './workbook.js';

/** A sheet's cells as given to `load({ sheetCells })` or `setSheetCells()`: a `GridData` map or the JSON form. */
export type SheetCellsInput = GridData | Record<string, WorkbookCell>;

/** A custom function, as `registerFunction()` takes it. */
export type HeadlessFunction = FormulaFunction | { fn: FormulaFunction; options?: FormulaFunctionOptions };

/** Options for `HeadlessWorkbook.load()` and `renderWorkbook()`. */
export interface HeadlessLoadOptions {
  /** Custom functions, by name: the same ones the grids register, or results differ */
  functions?: Record<string, HeadlessFunction>;
  /** The current date and time as a date serial, for NOW() and TODAY() (default: the local time) */
  now?: () => number;
  /**
   * Cells by sheet id that replace the stored ones (a local sheet's cells,
   * which are never stored). A sheet grows to hold the cells it is given.
   */
  sheetCells?: Record<string, SheetCellsInput>;
  /** Bounds for `parseWorkbook()`, which checks the workbook first */
  limits?: Partial<WorkbookLimits>;
  /**
   * Optional Unix epoch timestamp (ms, e.g. `Date.now() + 5000`) after which
   * formula evaluation aborts with `EvalTimeoutError`.
   */
  deadline?: number;
}

/** One cell as the grid would show it. */
export interface RenderedCell {
  /** `"row:col"` */
  key: string;
  /** `"A1"` */
  ref: string;
  /** The stored raw value (`''` for a cell that shows a spilled value) */
  raw: string;
  /** The value with full precision (`FormulaEngine.cellValue()`) */
  value: CellValue;
  type: CellData['type'];
  /** The text the grid shows, number format applied */
  display: string;
  /** The error code, when `type` is `'error'` */
  error?: string;
  /** For a cell that shows a spilled value: the key of the formula that spills it */
  spilledFrom?: string;
  /** For a formula that spills: the size of the range */
  spill?: { rows: number; cols: number };
}

/** A sheet as `render()` gives it: every cell that shows something or is stored, row by row. */
export interface RenderedSheet {
  id: string;
  name: string;
  rows: number;
  cols: number;
  cells: RenderedCell[];
}

/** A chart as `charts()` gives it. */
export interface RenderedChart {
  chart: SheetChart;
  /** Its title, or what it is called without one */
  title: string;
  /** What it draws; null when its source is an error */
  data: ChartData | null;
  /** The error code of its source */
  error?: string;
  /** What it shows, in words */
  description: string;
}

/** A cell of a workbook: the id of its sheet, and its key (`"2:0"`) or reference (`"A3"`). */
export interface HeadlessCell {
  sheet: string;
  cell: string;
}

/** A cell read as something else: a value, or raw text (a literal or a formula) as it would be stored. */
export type HeadlessOverride = HeadlessCell & ({ value: string | number | boolean | null } | { rawValue: string });

export interface HeadlessGoal {
  /** The cell with the formula */
  cell: HeadlessCell;
  /** The value it should have */
  goal: number;
  /** The cell to change, which holds a number or nothing */
  changing: HeadlessCell;
  /** Most times the workbook is computed. Default 100 */
  maxSteps?: number;
  /** How near to the goal is there, relative to the size of the numbers. Default 1e-9 */
  tolerance?: number;
}

const GOAL_PROBLEMS = {
  'no-formula': 'the cell with the goal must have a formula',
  'changing-formula': 'the changing cell must not be computed by a formula',
  'changing-text': 'the changing cell must hold a number or nothing',
};

interface HeadlessSheet {
  objects: SheetObjects;
  id: string;
  name: string;
  rows: number;
  cols: number;
}

function compareKeys(a: string, b: string): number {
  const pa = parseKey(a);
  const pb = parseKey(b);
  return pa.row - pb.row || pa.col - pb.col;
}

function keyOf(cell: string, method: string): string {
  if (/^\d+:\d+$/.test(cell)) return cell;
  try {
    const { row, col } = refToCoord(cell);
    return `${row}:${col}`;
  } catch {
    throw new RangeError(`${method}: "${cell}" is neither a cell key nor a reference`);
  }
}

export class HeadlessWorkbook {
  private constructor(
    private readonly _engine: FormulaEngine,
    private readonly _sheets: HeadlessSheet[],
    /** The rows filters hide, by sheet name */
    private readonly _hidden: ReadonlyMap<string, ReadonlySet<number>>
  ) {}

  /**
   * Check a workbook (`parseWorkbook()`, so it can come straight from JSON)
   * and compute it, in its calculation locale (`Workbook.calcLocale`).
   *
   * @param json - A `Workbook`, or anything that should be one
   * @throws {WorkbookError} If it is not a valid workbook
   * @throws {RangeError} If a `sheetCells` id is not a sheet of the workbook
   */
  static load(json: unknown, options: HeadlessLoadOptions = {}): HeadlessWorkbook {
    const workbook = parseWorkbook(json, options.limits);
    const hidden = new Map<string, Set<number>>();
    const engine = new FormulaEngine({
      now: options.now, calcLocale: workbook.calcLocale, deadline: options.deadline,
      filteredRows: (name) => hidden.get(name),
    });
    for (const [name, entry] of Object.entries(options.functions ?? {})) {
      if (typeof entry === 'function') engine.registerFunction(name, entry);
      else engine.registerFunction(name, entry.fn, entry.options);
    }
    const sheetCells = options.sheetCells ?? {};
    for (const id of Object.keys(sheetCells)) {
      if (!workbook.sheets.some((s) => s.id === id)) throw new RangeError(`load: there is no sheet with the id "${id}"`);
    }
    const sheets = workbook.sheets.map((s) => {
      const data = prepareCells(engine, cellEntries(sheetCells[s.id] ?? s.cells));
      const size = sheetSizeFor(data, s);
      return { id: s.id, name: s.name, data, ...size, objects: objectsOf(s) };
    });
    const nameOf = new Map(workbook.sheets.map((s) => [s.id, s.name]));
    engine.replaceSheets(
      sheets.map(({ name, data, rows, cols }) => ({ name, data, rows, cols })),
      // A name whose sheet is unknown keeps no sheet: its unqualified references are #REF!
      (workbook.names ?? []).map((n) => ({
        name: n.name,
        formula: n.refersTo,
        sheet: (n.sheet !== null && nameOf.get(n.sheet)) || '',
      }))
    );
    for (const s of sheets) {
      engine.setTables(s.objects.tables, s.name);
      setPivotFormats(engine, s.objects.pivots, s.name, []);
    }
    const book = new HeadlessWorkbook(
      engine,
      sheets.map(({ id, name, rows, cols, objects }) => ({ id, name, rows, cols, objects })),
      hidden
    );
    book._recalculate();
    // Like a grid load, apply the saved criteria once, after formulas and formats are ready.
    workbook.sheets.forEach(({ filter }, i) => {
      if (!filter) return;
      const { name, data, rows } = sheets[i];
      const criteria = new Map(filter.columns.map((c) => [c.col, new Set(c.values)]));
      const excluded = filteredRows(data, rows, filter.range, criteria);
      if (excluded.size) hidden.set(name, excluded);
    });
    if (hidden.size && engine.recalculateFilters([...hidden.keys()])) book._applyChangedDisplay();
    return book;
  }

  /** The sheets in tab order. */
  get sheets(): Array<{ id: string; name: string; rows: number; cols: number }> {
    return this._sheets.map(({ id, name, rows, cols }) => ({ id, name, rows, cols }));
  }

  /**
   * Replace a sheet's cells (a local sheet's rows, fetched again), then
   * recalculate once. The sheet takes the size given (`size.rows`,
   * `size.cols`), keeps its size where none is given, and grows to hold the
   * cells: whole-column references such as `Rows!A:A` end at its size.
   *
   * @throws {RangeError} If there is no sheet with that id
   */
  setSheetCells(sheetId: string, cells: SheetCellsInput, size: SheetSizeOptions = {}): void {
    const sheet = this._require(sheetId, 'setSheetCells');
    const data = prepareCells(this._engine, cellEntries(cells));
    const next = sheetSizeFor(data, sheet, size);
    sheet.rows = next.rows;
    sheet.cols = next.cols;
    this._engine.setSheetSize(next.rows, next.cols, sheet.name);
    sheet.objects = fitSheetObjects(sheet.objects, next.rows, next.cols);
    this._engine.setTables(sheet.objects.tables, sheet.name);
    setPivotFormats(this._engine, sheet.objects.pivots, sheet.name, []);
    this._engine.replaceSheet(data, sheet.name);
    this._applyChangedDisplay();
  }

  /**
   * One cell, by key (`"2:0"`) or reference (`"A3"`); null when it is blank.
   *
   * @throws {RangeError} If there is no sheet with that id, or the cell is not a key or reference
   */
  cell(sheetId: string, cell: string): RenderedCell | null {
    const sheet = this._require(sheetId, 'cell');
    const key = keyOf(cell, 'cell');
    const data = this._engine.getSheetData(sheet.name).get(key);
    return data ? this._render(sheet, key, data) : null;
  }

  /**
   * The cells of a sheet that show something or are stored, row by row; with
   * a range (`"A1:C20"` or a `SelectionRange`), only those inside it, so a
   * large sheet can be read a page at a time.
   *
   * @throws {RangeError} If there is no sheet with that id, or the range is not one
   */
  cells(sheetId: string, range?: SelectionRange | string): RenderedCell[] {
    const sheet = this._require(sheetId, 'cells');
    const area = typeof range === 'string' ? parseA1Range(range) : range;
    if (range !== undefined && !area) throw new RangeError(`cells: "${String(range)}" is not a range`);
    const out: Array<[string, CellData]> = [];
    for (const [key, cell] of this._engine.getSheetData(sheet.name)) {
      if (area) {
        const { row, col } = parseKey(key);
        if (row < area.start.row || row > area.end.row || col < area.start.col || col > area.end.col) continue;
      }
      out.push([key, cell]);
    }
    out.sort(([a], [b]) => compareKeys(a, b));
    return out.map(([key, cell]) => this._render(sheet, key, cell));
  }

  /** Every sheet with every cell, as the grid shows them. */
  render(): RenderedSheet[] {
    return this.sheets.map((s) => ({ ...s, cells: this.cells(s.id) }));
  }

  /**
   * The tables of a sheet with their column names.
   *
   * @throws {RangeError} If there is no sheet with that id
   */
  tables(sheetId: string): TableInfo[] {
    return this._require(sheetId, 'tables').objects.tables.map((table) => ({
      ...jsonClone(table),
      columns: [...(this._engine.findTable(table.name)?.columns ?? [])],
    }));
  }

  /**
   * The charts of a sheet: how each is drawn, its values, and what it shows
   * in words, for a report or an alternative text.
   *
   * @param locale - Language of the description, as a BCP 47 tag. Default: English
   * @throws {RangeError} If there is no sheet with that id
   */
  charts(sheetId: string, { locale }: { locale?: string } = {}): RenderedChart[] {
    const sheet = this._require(sheetId, 'charts');
    const l10n = resolveLocalization(locale, null);
    const { strings } = l10n;
    const cells = engineChartCells(this._engine, sheet.name, (name) => this._hidden.get(name), l10n.explicit ? l10n.locale : null);
    return sheet.objects.charts.map((chart) => {
      const read = sourceChart(chart, cells, { series: (number) => l10n.t(strings.charts.defaultSeries, { number }) });
      const copy = jsonClone(chart);
      if (typeof read === 'string') {
        return { chart: copy, title: chartTitle(null, chart, l10n), data: null, error: read, description: l10n.t(strings.charts.sourceError, { error: read }) };
      }
      return { chart: copy, title: chartTitle(read.data, chart, l10n), data: read.data, description: describeChart(read.data, chart, l10n, read.left) };
    });
  }

  /**
   * What cells would give if others held something else. The workbook stays
   * as it is, and what the given cells can't change is not computed again.
   *
   * @param overrides - Cells to read as something else
   * @param target - The cell wanted, or several, which costs less than one call each
   * @throws {RangeError} If there is no sheet with an id, or a cell is not a key or reference
   */
  evaluateWith(overrides: readonly HeadlessOverride[], target: HeadlessCell): CellValue;
  evaluateWith(overrides: readonly HeadlessOverride[], target: readonly HeadlessCell[]): CellValue[];
  evaluateWith(overrides: readonly HeadlessOverride[], target: HeadlessCell | readonly HeadlessCell[]): CellValue | CellValue[] {
    const at = (cell: HeadlessCell): EngineCell => this._engineCell(cell, 'evaluateWith');
    const replaced = overrides.map((o) => ({ ...at(o), ...('rawValue' in o ? { rawValue: o.rawValue } : { value: o.value }) }));
    if (Array.isArray(target)) return this._engine.evaluateWith(replaced, (target as readonly HeadlessCell[]).map(at));
    return this._engine.evaluateWith(replaced, at(target as HeadlessCell));
  }

  /**
   * Find the number in one cell for which another has a wanted value. The
   * workbook stays as it is: the number found is in the result.
   *
   * @throws {RangeError} If a cell is not one, the first has no formula, or the changing one no number
   */
  goalSeek({ cell, changing, ...options }: HeadlessGoal): GoalSeekResult {
    const search = cellGoal(this._engine, {
      ...options,
      cell: this._engineCell(cell, 'goalSeek'),
      changing: this._engineCell(changing, 'goalSeek'),
    });
    if (typeof search === 'string') throw new RangeError(`goalSeek: ${GOAL_PROBLEMS[search]}`);
    return goalSeek(search);
  }

  private _engineCell({ sheet, cell }: HeadlessCell, method: string): EngineCell {
    return { key: keyOf(cell, method), sheet: this._require(sheet, method).name };
  }

  /**
   * The rows the filter of a sheet hides.
   *
   * @throws {RangeError} If there is no sheet with that id
   */
  hiddenRows(sheetId: string): ReadonlySet<number> {
    return new Set(this._hidden.get(this._require(sheetId, 'hiddenRows').name));
  }

  /**
   * The number format a cell is shown in: its own, or the one a pivot table
   * gives its field.
   *
   * @throws {RangeError} If there is no sheet with that id
   */
  numberFormat(sheetId: string, key: string): NumberFormatOptions | undefined {
    const { name } = this._require(sheetId, 'numberFormat');
    const cell = this._engine.getSheetData(name).get(key);
    return cell && numberFormatOf(this._engine, key, cell, name);
  }

  /**
   * What `sourceChart()` reads the sources of a sheet's charts with, filtered rows included.
   *
   * @throws {RangeError} If there is no sheet with that id
   * @internal
   */
  chartCells(sheetId: string): ChartCells {
    return engineChartCells(this._engine, this._require(sheetId, 'chartCells').name, () => undefined);
  }

  /**
   * The names of the functions formulas can use, the custom ones included.
   */
  functionNames(): string[] {
    return this._engine.functionNames();
  }

  private _require(sheetId: string, method: string): HeadlessSheet {
    const sheet = this._sheets.find((s) => s.id === sheetId);
    if (!sheet) throw new RangeError(`${method}: there is no sheet with the id "${sheetId}"`);
    return sheet;
  }

  private _recalculate(): void {
    this._engine.recalculate();
    for (const sheet of this._sheets) {
      for (const [key, cell] of this._engine.getSheetData(sheet.name)) applyDisplay(this._engine, key, cell, sheet.name);
    }
  }

  private _applyChangedDisplay(): void {
    for (const [name, keys] of this._engine.changes) {
      const data = this._engine.getSheetData(name);
      for (const key of keys) {
        const cell = data.get(key);
        if (cell) applyDisplay(this._engine, key, cell, name);
      }
    }
  }

  private _render(sheet: HeadlessSheet, key: string, cell: CellData): RenderedCell {
    const rendered: RenderedCell = {
      key,
      ref: coordToRef(parseKey(key)),
      raw: cell.rawValue,
      value: this._engine.cellValue(key, sheet.name),
      type: cell.type,
      display: hasTextFormat(cell) ? displayText(this._engine, key, cell, sheet.name) : cell.displayValue,
    };
    if (cell.type === 'error') rendered.error = cell.displayValue;
    if (cell.spilledFrom !== undefined) rendered.spilledFrom = cell.spilledFrom;
    if (cell.spill) rendered.spill = { ...cell.spill };
    return rendered;
  }
}

/** Compute a workbook and give every sheet with every cell, as the grid shows them. */
export function renderWorkbook(workbook: unknown, options?: HeadlessLoadOptions): RenderedSheet[] {
  return HeadlessWorkbook.load(workbook, options).render();
}
