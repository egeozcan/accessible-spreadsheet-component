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
  type CellBorders,
  type CellData,
  type CellValue,
  type FormulaFunction,
  type FormulaFunctionOptions,
  type GridData,
  type NumberFormatOptions,
  type SelectionRange,
  type SheetChart,
  type SheetSizeOptions,
  type SheetValidation,
  type TableInfo,
  cellKey,
  coordToRef,
  parseKey,
  refToCoord,
} from '../types.js';
import type { ChartData } from '../charts/data.js';
import { chartTitle, describeChart } from '../charts/describe.js';
import { type ChartCells, sourceChart } from '../charts/source.js';
import { chartLocalizer } from '../i18n/chart-messages.js';
import { engineChartCells } from './chart-cells.js';
import { sheetFilters } from './sheet-filters.js';
import { engineValidationFormulas } from './validation-cells.js';
import { MergeIndex, effectiveMerges } from '../merges/merge.js';
import { sheetSizeFor } from '../utils/cells.js';
import { parseA1Range } from '../utils/conditional-format.js';
import { displayText, formatSteps, isFormatted, numberFormatOf, plainCells, setPivotFormats } from './display.js';
import { filteredRows } from './filter.js';
import { type EngineCell, FormulaEngine } from './formula-engine.js';
import { cellGoal } from './goal-cells.js';
import { type SheetObjects, fitSheetObjects, objectsOf } from '../sheet-objects.js';
import { type GoalSeekResult, goalSeek } from '../whatif/goal-seek.js';
import { jsonClone } from '../utils/json.js';
import { type LineRange, effectiveLines, fitLines, hasLine, lineSet, linesOf, normalizeLines } from '../utils/line-ranges.js';
import { mayNeedHeight } from '../utils/row-fit.js';
import { isAllowed } from '../validation/check.js';
import { ruleAt } from '../validation/rule.js';
import { type Workbook, type WorkbookCell, type WorkbookLimits, cellEntries, parseWorkbook } from './workbook.js';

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
   * formula evaluation aborts with `EvalTimeoutError`. A function is asked for
   * it again each time (`FormulaEngineOptions.deadline`).
   */
  deadline?: number | (() => number);
  /**
   * About how many bytes the formulas may take, with their results. Past it
   * loading aborts with `EvalLimitError` (an `EvalTimeoutError`): a few legal
   * formulas can ask for more memory than there is.
   */
  maxBytes?: number;
  /** How many steps computing may take in all, the same on every machine (`FormulaEngineOptions.maxSteps`) */
  maxSteps?: number;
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
  borders?: CellBorders;
  /** For a merged cell: how many rows and columns it covers, hidden ones included */
  rowSpan?: number;
  colSpan?: number;
}

/** A row that isn't as tall as the others. */
export interface RenderedRow {
  row: number;
  /** In px: a height set by hand */
  height?: number;
  /** It is as tall as its cells need (wrapped or large text), which takes a font to tell */
  fit?: true;
}

/** A sheet as `render()` gives it: every cell that shows something or is stored, row by row. */
export interface RenderedSheet {
  id: string;
  name: string;
  rows: number;
  cols: number;
  /** Without those a merged cell covers */
  cells: RenderedCell[];
  /** Merged cells, also those that show nothing and are not in `cells` */
  merges?: SelectionRange[];
  /** Rows with a height of their own. The others have the default one */
  rowHeights?: RenderedRow[];
  /** Columns with a width of their own, in px */
  colWidths?: Array<{ col: number; width: number }>;
  /** In px, when the sheet sets them */
  defaultRowHeight?: number;
  defaultColWidth?: number;
  /** Rows a filter leaves out or that were hidden by hand, as `[from, to]` pairs */
  hiddenRows?: LineRange[];
  hiddenCols?: LineRange[];
}

/** A cell whose value breaks its validation rule. */
export interface InvalidCell {
  /** Id of the sheet */
  sheet: string;
  cell: RenderedCell;
  rule: SheetValidation;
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
  rowHeights: ReadonlyArray<readonly [row: number, height: number]>;
  colWidths: ReadonlyArray<readonly [col: number, width: number]>;
  defaultRowHeight?: number;
  defaultColWidth?: number;
  /** Hidden by hand, not by a filter */
  hiddenRows: readonly LineRange[];
  hiddenCols: readonly LineRange[];
  /** Made when first asked for */
  merges?: MergeIndex;
}

function sizesOf(sizes: Record<string, number> = {}, count: number): Array<readonly [number, number]> {
  return Object.entries(sizes)
    .map(([line, size]) => [Number(line), size] as const)
    .filter(([line]) => line < count)
    .sort(([a], [b]) => a - b);
}

function mergesOf(sheet: HeadlessSheet): MergeIndex {
  return (sheet.merges ??= new MergeIndex(sheet.objects.merges, sheet));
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

/** @internal */
export interface ShownCell {
  cell: CellData;
  value: CellValue;
  /** What `text()` takes */
  steps: number;
  text(): string;
}
/** @internal */
export interface ShownCells {
  keys: Iterable<string>;
  get(key: string): ShownCell | undefined;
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
    return HeadlessWorkbook.compute(parseWorkbook(json, options.limits), options);
  }

  /**
   * `load()` for a workbook that `parseWorkbook()` gave: it isn't checked again.
   *
   * @internal
   */
  static compute(workbook: Workbook, options: HeadlessLoadOptions = {}): HeadlessWorkbook {
    const hidden = new Map<string, Set<number>>();
    const byHand = new Map<string, readonly LineRange[]>();
    const engine = new FormulaEngine({
      now: options.now, calcLocale: workbook.calcLocale, deadline: options.deadline, maxBytes: options.maxBytes, maxSteps: options.maxSteps,
      filteredRows: (name) => hidden.get(name),
      hiddenRows: (name) => {
        const lines = byHand.get(name);
        return lines && { has: (row) => hasLine(lines, row) };
      },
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
      const data = plainCells(engine, cellEntries(sheetCells[s.id] ?? s.cells));
      const size = sheetSizeFor(data, s);
      const hiddenRows = effectiveLines(s.hiddenRows ?? [], size.rows);
      if (hiddenRows.length > 0) byHand.set(s.name, hiddenRows);
      return { data, id: s.id, name: s.name, ...size, objects: objectsOf(s), hiddenRows, stored: s };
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
      engine.setMerges(s.objects.merges, s.name);
      setPivotFormats(engine, s.objects.pivots, s.name, []);
    }
    const book = new HeadlessWorkbook(
      engine,
      sheets.map(({ data: _data, stored, ...s }): HeadlessSheet => ({
        ...s,
        rowHeights: sizesOf(stored.rowHeights, s.rows),
        colWidths: sizesOf(stored.colWidths, s.cols),
        defaultRowHeight: stored.defaultRowHeight,
        defaultColWidth: stored.defaultColWidth,
        hiddenCols: effectiveLines(stored.hiddenCols ?? [], s.cols),
      })),
      hidden
    );
    engine.recalculate();
    // Like a grid load, apply the saved criteria once, after formulas and formats are ready.
    workbook.sheets.forEach((stored, i) => {
      const { name, data, rows } = sheets[i];
      const excluded = new Set<number>();
      for (const { range, columns } of sheetFilters(stored)) {
        const criteria = new Map(columns.map((c) => [c.col, new Set(c.values)]));
        for (const row of filteredRows(data, rows, range, criteria, (key, cell) => book._text(name, key, cell))) excluded.add(row);
      }
      if (excluded.size) hidden.set(name, excluded);
    });
    if (hidden.size) engine.recalculateFilters([...hidden.keys()]);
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
    const data = plainCells(this._engine, cellEntries(cells));
    const next = sheetSizeFor(data, sheet, size);
    sheet.rows = next.rows;
    sheet.cols = next.cols;
    this._engine.setSheetSize(next.rows, next.cols, sheet.name);
    sheet.objects = fitSheetObjects(sheet.objects, next.rows, next.cols);
    sheet.merges = undefined;
    sheet.rowHeights = sheet.rowHeights.filter(([row]) => row < next.rows);
    sheet.colWidths = sheet.colWidths.filter(([col]) => col < next.cols);
    sheet.hiddenRows = fitLines(sheet.hiddenRows, next.rows);
    sheet.hiddenCols = fitLines(sheet.hiddenCols, next.cols);
    this._engine.setTables(sheet.objects.tables, sheet.name);
    this._engine.setMerges(sheet.objects.merges, sheet.name);
    setPivotFormats(this._engine, sheet.objects.pivots, sheet.name, []);
    this._engine.replaceSheet(data, sheet.name);
  }

  /**
   * One cell, by key (`"2:0"`) or reference (`"A3"`); null when it is blank.
   * One that a merged cell covers is given as it is stored.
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
   * large sheet can be read a page at a time. Cells that a merged cell
   * covers are left out: they show nothing.
   *
   * @throws {RangeError} If there is no sheet with that id, or the range is not one
   */
  cells(sheetId: string, range?: SelectionRange | string): RenderedCell[] {
    const sheet = this._require(sheetId, 'cells');
    const area = typeof range === 'string' ? parseA1Range(range) : range;
    if (range !== undefined && !area) throw new RangeError(`cells: "${String(range)}" is not a range`);
    const out: Array<[string, CellData]> = [];
    const merges = mergesOf(sheet);
    for (const [key, cell] of this._engine.getSheetData(sheet.name)) {
      const { row, col } = parseKey(key);
      if (area && (row < area.start.row || row > area.end.row || col < area.start.col || col > area.end.col)) continue;
      if (merges.isCovered({ row, col })) continue;
      out.push([key, cell]);
    }
    out.sort(([a], [b]) => compareKeys(a, b));
    return out.map(([key, cell]) => this._render(sheet, key, cell));
  }

  /** Every sheet with every cell, as the grid shows them. */
  render(): RenderedSheet[] {
    return this._sheets.map((sheet) => {
      const { id, name, rows, cols, defaultRowHeight, defaultColWidth } = sheet;
      const out: RenderedSheet = { id, name, rows, cols, cells: this.cells(id) };
      const merges = effectiveMerges(sheet.objects.merges);
      if (merges.length > 0) out.merges = merges.map((m) => jsonClone(m.range));
      const heights = this._heightsOf(sheet, out.cells);
      if (heights.length > 0) out.rowHeights = heights;
      if (sheet.colWidths.length > 0) out.colWidths = sheet.colWidths.map(([col, width]) => ({ col, width }));
      if (defaultRowHeight !== undefined) out.defaultRowHeight = defaultRowHeight;
      if (defaultColWidth !== undefined) out.defaultColWidth = defaultColWidth;
      const hidden = normalizeLines([...sheet.hiddenRows, ...linesOf(this._hidden.get(name) ?? [])]);
      if (hidden.length > 0) out.hiddenRows = [...hidden];
      if (sheet.hiddenCols.length > 0) out.hiddenCols = [...sheet.hiddenCols];
      return out;
    });
  }

  /** The rows with a height of their own, and those whose cells may need more than the default. */
  private _heightsOf(sheet: HeadlessSheet, cells: readonly RenderedCell[]): RenderedRow[] {
    const rows = new Map(sheet.rowHeights.map(([row, height]): [number, RenderedRow] => [row, { row, height }]));
    const data = this._engine.getSheetData(sheet.name);
    for (const { key, display, rowSpan = 1 } of cells) {
      if (display === '' || rowSpan > 1 || !mayNeedHeight(data.get(key)?.format, sheet.defaultRowHeight)) continue;
      const { row } = parseKey(key);
      if (!rows.has(row)) rows.set(row, { row, fit: true });
    }
    return [...rows.values()].sort((a, b) => a.row - b.row);
  }

  /**
   * The cells with a value their validation rule doesn't allow, on one sheet
   * or all of them. Cells without a value are not looked at.
   *
   * @param options.deadline - Unix epoch timestamp (ms) after which checking
   *   aborts. Default: the one given to `load()`, if any
   * @throws {RangeError} If there is no sheet with that id
   * @throws {EvalTimeoutError} When the deadline passes
   */
  validate(sheetId?: string, { deadline = Infinity }: { deadline?: number } = {}): InvalidCell[] {
    const sheets = sheetId === undefined ? this._sheets : [this._require(sheetId, 'validate')];
    const check = (sheet: HeadlessSheet): InvalidCell[] => {
      const { validations } = sheet.objects;
      if (validations.length === 0) return [];
      const formulas = engineValidationFormulas(this._engine, sheet.name);
      return this.cells(sheet.id).flatMap((cell): InvalidCell[] => {
        const at = parseKey(cell.key);
        const rule = cell.value === null ? null : ruleAt(validations, at);
        return rule && !isAllowed(rule, at, cell.value, formulas) ? [{ sheet: sheet.id, cell, rule: jsonClone(rule) }] : [];
      });
    };
    return this._engine.before(deadline, () => this._engine.reader()(() => sheets.flatMap(check)));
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
    const l10n = chartLocalizer.resolve(locale);
    const { strings } = l10n;
    const cells = engineChartCells(this._engine, sheet.name, (name) => this._hiddenRowsOf(name), l10n.explicit ? l10n.locale : null, (name) => {
      const hiddenCols = this._sheets.find((s) => s.name === name)?.hiddenCols ?? [];
      return hiddenCols.length > 0 ? lineSet(hiddenCols) : undefined;
    });
    return sheet.objects.charts.map((chart) => {
      const read = sourceChart(chart, cells, { series: (number) => l10n.t(strings.charts.defaultSeries, { number }) });
      const copy = jsonClone(chart);
      if (typeof read === 'string') {
        return { chart: copy, title: chartTitle(null, chart, l10n), data: null, error: read, description: l10n.t(strings.charts.sourceError, { error: read }) };
      }
      return { chart: copy, title: chartTitle(read.data, chart, l10n), data: read.data, description: describeChart(read.data, chart, l10n, read.left) };
    });
  }

  /** Hidden by a filter or by hand. */
  private _hiddenRowsOf(name: string): ReadonlySet<number> | undefined {
    const filtered = this._hidden.get(name);
    const byHand = this._sheets.find((s) => s.name === name)?.hiddenRows ?? [];
    return byHand.length > 0 ? lineSet(normalizeLines([...linesOf(filtered ?? []), ...byHand])) : filtered;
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
   * `cell()` as it is without its number format: `display` is the text of its
   * value, as a program that shows it itself needs it.
   *
   * @throws {RangeError} If there is no sheet with that id
   * @internal
   */
  plainCell(sheetId: string, key: string): RenderedCell | null {
    const sheet = this._require(sheetId, 'plainCell');
    const data = this._engine.getSheetData(sheet.name).get(key);
    return data ? this._render(sheet, key, data, true) : null;
  }

  /**
   * The cells of a sheet as the engine has them, with their value and what they show: what filters go by.
   * The limits this was loaded with are for computing: who asks for a text counts its `steps`.
   *
   * @throws {RangeError} If there is no sheet with that id
   * @internal
   */
  shownCells(sheetId: string): ShownCells {
    const { name } = this._require(sheetId, 'shownCells');
    const cells = this._engine.getSheetData(name);
    return {
      keys: cells.keys(),
      get: (key) => {
        const cell = cells.get(key);
        return cell && {
          cell,
          value: this._engine.cellValue(key, name),
          steps: this._textSteps(name, key, cell),
          text: () => (isFormatted(this._engine, key, cell, name) ? displayText(this._engine, key, cell, name) : cell.displayValue),
        };
      },
    };
  }

  /**
   * What `sourceChart()` reads the sources of a sheet's charts with, filtered rows included.
   *
   * @throws {RangeError} If there is no sheet with that id
   * @internal
   */
  chartCells(sheetId: string): ChartCells {
    return {
      ...engineChartCells(this._engine, this._require(sheetId, 'chartCells').name, () => undefined),
      text: (name, row, col) => {
        const key = cellKey(row, col);
        const cell = this._engine.getSheetData(name).get(key);
        return cell ? this._text(name, key, cell) : '';
      },
    };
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

  /**
   * What a cell shows. The engine's cells hold what they would without number
   * formats: a text for each number, as long as its format's code, can take
   * more than all of the workbook, and most of them nobody asks for.
   */
  private _text(sheet: string, key: string, cell: CellData): string {
    this._engine.count(this._textSteps(sheet, key, cell));
    return isFormatted(this._engine, key, cell, sheet) ? displayText(this._engine, key, cell, sheet) : cell.displayValue;
  }

  private _textSteps(sheet: string, key: string, cell: CellData): number {
    return 1 + (isFormatted(this._engine, key, cell, sheet) ? formatSteps(numberFormatOf(this._engine, key, cell, sheet)) : 0);
  }

  private _render(sheet: HeadlessSheet, key: string, cell: CellData, plain = false): RenderedCell {
    const rendered: RenderedCell = {
      key,
      ref: coordToRef(parseKey(key)),
      raw: cell.rawValue,
      value: this._engine.cellValue(key, sheet.name),
      type: cell.type,
      display: plain ? cell.displayValue : this._text(sheet.name, key, cell),
    };
    if (cell.type === 'error') rendered.error = cell.displayValue;
    if (cell.spilledFrom !== undefined) rendered.spilledFrom = cell.spilledFrom;
    if (cell.spill) rendered.spill = { ...cell.spill };
    if (cell.format?.borders) rendered.borders = jsonClone(cell.format.borders);
    const { row, col } = parseKey(key);
    const merge = mergesOf(sheet).mergeAt({ row, col })?.range;
    if (merge && merge.start.row === row && merge.start.col === col) {
      rendered.rowSpan = merge.end.row - row + 1;
      rendered.colSpan = merge.end.col - col + 1;
    }
    return rendered;
  }
}

/** Compute a workbook and give every sheet with every cell, as the grid shows them. */
export function renderWorkbook(workbook: unknown, options?: HeadlessLoadOptions): RenderedSheet[] {
  return HeadlessWorkbook.load(workbook, options).render();
}
