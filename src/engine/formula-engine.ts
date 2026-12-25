import {
  type CellArray,
  type CellData,
  type CellValue,
  type FormulaArgumentKind,
  type FormulaContext,
  type FormulaFunction,
  type FormulaFunctionOptions,
  type GridData,
  type NumberFormatOptions,
  type SheetMerge,
  type SheetTable,
  cellKey,
  colToLetter,
  keepsEmptyCell,
  parseKey,
  refToCoord,
} from '../types.js';
import {
  MAX_COLS,
  MAX_ROWS,
  type Node,
  type RefInfo,
  type StructRef,
  callsAny,
  functionKey,
  isValidName,
  parseFormula,
  sheetPrefix,
} from './parser.js';
import {
  type CalcConventions,
  type EngineSheet,
  type Scope,
  ERROR_CODES,
  LambdaValue,
  RangeValue,
  RefValue,
  arrayToText,
  cellArraysEqual,
  flattenDeep,
  foldCase,
  foldText,
  functionError,
  isErrorCode,
  literalValue,
  looseNumber,
  numberToText,
  swapCalcConventions,
  textNumber,
  toBoolean,
  toCellArray,
  toErrorCode,
  toNumber,
  toText,
} from './values.js';
import { sameValue } from './functions-logical-info.js';
import { ArgumentError, MAX_ARRAY_CELLS, type Registrar, asArray, checkArraySize, power, registerPureBuiltins, transpose } from './functions.js';
import { type ArrayLayout, RangeReader, SKIP, type SpillFormats, type Totals, layoutFormat } from './arrays.js';
import { type FormulaShape, type ShapeSources, formulaShape } from './array-shape.js';
import { arrayBytes, resultBytes } from './memory.js';
import { callBytes, callSteps } from './steps.js';
import { dropIndexes, growsFrom, totalsOf } from './value-index.js';
import { CHARS_PER_STEP, type Watch, room, swapWatch, tick } from './watch.js';
import { cellId, idCol, idRow, idSheet } from './cell-id.js';
import { Overlay, type RangeTemplate, type Reach, type Replacement, type Size, type SpillReach, sameSize, spilledIds } from './overlay.js';
import { type AggregateFunction, type GroupRequest, computeGroups, numberList, pivotCell } from './group.js';
import { renameSheetInFormula } from '../utils/references.js';
import { calcConventionsFor } from './calc-locale.js';
import { effectiveMerges } from '../merges/merge.js';
import { RangeIndex } from '../objects/range-index.js';
import { TableLookup } from '../tables/lookup.js';
import { resolveStruct } from '../tables/structured-refs.js';

// Moved to utils/references.ts; kept here so existing imports keep working
export { renameSheetInFormula };
// Moved to parser.ts
export { isValidName };

export { RangeValue, RefValue, LambdaValue } from './values.js';

/**
 * FormulaEngine -- parser and evaluator for Excel-like formulas.
 *
 * Formulas are parsed once into an AST (`parser.ts`) and evaluated against a
 * workbook of one or more sheets. On top of scalar formulas it supports:
 *
 * - Arrays: operators and single-value functions broadcast over arrays, and
 *   a formula whose result is an array spills into the cells below and to
 *   the right of it (`#SPILL!` when something is in the way). The engine
 *   writes spilled values into the sheet data as cells with `spilledFrom` set.
 * - Several values in one cell: an array whose result is a single element
 *   that is itself an array (`={{1;2;3}}`, `={FILTER(...)}`) stays in the cell.
 * - References as values: whole columns/rows (`A:A`, `1:1`), `A1:INDEX(...)`,
 *   OFFSET, INDIRECT, the spill operator (`A1#`) and `@`.
 * - Defined names, LET and LAMBDA, and sheet-qualified references (`Sheet2!A1`).
 *
 * Dependencies are recorded while evaluating (cells, and range nodes for
 * larger ranges), so `recalculateAffected()` re-evaluates only what a change
 * can reach. Circular references are detected at evaluation time.
 */

/** Maximum nesting depth for formula evaluation to prevent stack overflow from deeply nested formulas */
const MAX_EVAL_DEPTH = 64;

/** Upper bound on deferred cells when resolving reference chains deeper than MAX_EVAL_DEPTH */
const MAX_DEFERRED_CELLS = 100_000;

/** Ranges up to this many cells are tracked cell by cell; larger ones as one range node */
const SMALL_RANGE = 64;

/**
 * How often a recalculation re-runs cells that read a range a spill grew
 * into or left. A chain of spills that each depend on the previous one's
 * size needs one round per link; the limit only stops shapes that never settle.
 */
const MAX_SPILL_ROUNDS = 2000;

/**
 * How often the spill of a formula that reads a whole column or row may grow
 * in one recalculation before the engine checks whether the growth has an end.
 */
const MAX_SPILL_GROWTHS = 3;
/**
 * Most cells a spill covers (a sheet's stored-cell limit, `DEFAULT_WORKBOOK_LIMITS.cellsPerSheet`).
 * Every spilled cell is written into the sheet, which no deadline can interrupt: a larger
 * array is #SPILL!, like one that would leave the sheet.
 */
const MAX_SPILL_CELLS = 250_000;

/** Parsed formulas kept for reuse */
const AST_CACHE_LIMIT = 20_000;
/** And characters they have: long ones take hundreds of kB each */
const AST_CACHE_CHARS = 4_000_000;
/** Rows from which a range is worth starting from one read before */
const MIN_HEAD = 32;
/** Values of ranges kept while a pass lasts: past it all of them are read again */
const MAX_RANGE_VALUES = MAX_ARRAY_CELLS;
/** Steps between two looks at the clock: a fraction of a millisecond, though what is counted may take a hundred times as long */
const STEPS_UNSEEN = 1000;
/**
 * Cells from which a range is large: the formulas in it are computed before
 * its values are put together, so that ranges that are read for each other
 * (`=SUM(A2:J900000)` in A1, `=SUM(A3:J900000)` in A2, ...) don't all wait in
 * memory. 64 smaller ones may.
 */
const LARGE_RANGE = 50_000;
/** Bytes a formula takes with its result, about, each cell or range it reads, and each cell that is read */
const FORMULA = 900;
const EDGE = 80;
const TARGET = 220;

const ONE_CELL: Size = { rows: 1, cols: 1 };

const MAX_LAMBDA_DEPTH = 256;

/** How often a what-if evaluation starts again because a spill turned out larger or smaller */
const MAX_OVERLAY_ROUNDS = 50;

/** Formulas whose shape is kept (`_formulaShape`) */
const SHAPE_CACHE_LIMIT = 20_000;

/**
 * Thrown when resolving a reference would exceed MAX_EVAL_DEPTH. `id` is the
 * cell that could not be entered; the top-level evaluation computes it on its
 * own first (memoizing the result) and then retries, so long reference chains
 * resolve without growing the JS call stack.
 */
class EvalDepthError extends Error {
  constructor(readonly id: number) {
    super('#ERROR!');
  }
}

/** A range read larger than any array may be (`#NUM!` to formulas). */
class RangeTooLargeError extends Error {
  constructor() {
    super('#NUM!');
  }
}

/**
 * Thrown when evaluation passes the `deadline` given to `new FormulaEngine({ deadline })`
 * or `HeadlessWorkbook.load(wb, { deadline })`. Never caught by formula error handlers
 * (`IFERROR`, `IFNA`, etc.).
 */
export class EvalTimeoutError extends Error {
  constructor(message = 'Formula evaluation exceeded its deadline') {
    super(message);
    this.name = 'EvalTimeoutError';
  }
}

/** Thrown when formulas take more than `maxBytes` or `maxSteps`. It ends an evaluation as a deadline does. */
export class EvalLimitError extends EvalTimeoutError {
  constructor(
    readonly limit: 'bytes' | 'steps',
    readonly most: number
  ) {
    super(`The formulas take more than about ${most} ${limit}`);
    this.name = 'EvalLimitError';
  }
}

function isControlError(e: unknown): boolean {
  return e instanceof EvalDepthError || e instanceof EvalTimeoutError;
}

type EvalResult = {
  displayValue: string;
  type: 'text' | 'number' | 'boolean' | 'error';
  /** Set when the value is several values in one cell */
  array?: CellArray;
};

/** What a formula cell evaluated to. */
interface CellResult {
  raw: string;
  /** The cell's own value: a scalar, or an array kept in the cell. Undefined when `error` is set (or blank). */
  value?: unknown;
  error?: string;
  /** The whole array, when the result spills over more than this cell */
  full?: RangeValue;
  volatile?: boolean;
}

type ArgKind = 'n' | 't' | 'v' | 'a' | 'b' | 'r' | 'x' | 's' | 'y';

interface FunctionEntry {
  fn?: FormulaFunction;
  /** Kinds of the leading arguments */
  kinds: ArgKind[];
  /** Kinds that repeat for the arguments after `kinds` */
  repeat: ArgKind[];
  agg?: (values: unknown[]) => unknown;
  propagate?: boolean;
  /** An aggregate that sees text and booleans from references and arrays too (`Registrar.agg`) */
  allValues?: boolean;
  /** An aggregate of numbers, from what is known of a range that has grown */
  total?: (totals: Totals) => number;
  arity?: [number, number];
  volatile?: boolean;
  /** Registered by the host, so it replaces a built-in of the same name */
  custom?: boolean;
}

interface EvalCtx {
  sheet: EngineSheet;
  /** The cell being evaluated; (0, 0) when there is none */
  row: number;
  col: number;
  scope: Scope | null;
  fctx?: FormulaContext;
}

interface RangeNode {
  key: string;
  sheet: EngineSheet;
  top: number;
  left: number;
  bottom: number;
  right: number;
  dependents: Set<number>;
}

const RANGE_NARROW_SPAN = 16;
const RANGE_BAND_SHIFT = 8; // 256 rows per band
const RANGE_TALL_SPAN = 1024;

/**
 * Spatial index of range dependency nodes for one sheet, so `_eachDependent()`
 * checks only the buckets covering a cell rather than every range node on the sheet.
 */
class RangeNodeIndex {
  readonly byKey = new Map<string, RangeNode>();
  private _byCol = new Map<number, Set<RangeNode>>();
  private _byColBand = new Map<number, Set<RangeNode>>();
  private _byRow = new Map<number, Set<RangeNode>>();
  private _wide = new Set<RangeNode>();

  get size(): number {
    return this.byKey.size;
  }

  get(key: string): RangeNode | undefined {
    return this.byKey.get(key);
  }

  add(node: RangeNode): void {
    this.byKey.set(node.key, node);
    const colSpan = node.right - node.left + 1;
    const rowSpan = node.bottom - node.top + 1;
    if (colSpan <= RANGE_NARROW_SPAN) {
      if (rowSpan <= RANGE_TALL_SPAN) {
        const b0 = node.top >> RANGE_BAND_SHIFT;
        const b1 = node.bottom >> RANGE_BAND_SHIFT;
        for (let c = node.left; c <= node.right; c++) {
          for (let b = b0; b <= b1; b++) {
            const bk = b * MAX_COLS + c;
            let set = this._byColBand.get(bk);
            if (!set) this._byColBand.set(bk, (set = new Set()));
            set.add(node);
          }
        }
      } else {
        for (let c = node.left; c <= node.right; c++) {
          let set = this._byCol.get(c);
          if (!set) this._byCol.set(c, (set = new Set()));
          set.add(node);
        }
      }
    } else if (rowSpan <= RANGE_NARROW_SPAN) {
      for (let r = node.top; r <= node.bottom; r++) {
        let set = this._byRow.get(r);
        if (!set) this._byRow.set(r, (set = new Set()));
        set.add(node);
      }
    } else {
      this._wide.add(node);
    }
  }

  delete(node: RangeNode): void {
    if (!this.byKey.delete(node.key)) return;
    const colSpan = node.right - node.left + 1;
    const rowSpan = node.bottom - node.top + 1;
    if (colSpan <= RANGE_NARROW_SPAN) {
      if (rowSpan <= RANGE_TALL_SPAN) {
        const b0 = node.top >> RANGE_BAND_SHIFT;
        const b1 = node.bottom >> RANGE_BAND_SHIFT;
        for (let c = node.left; c <= node.right; c++) {
          for (let b = b0; b <= b1; b++) {
            const bk = b * MAX_COLS + c;
            const set = this._byColBand.get(bk);
            if (set) {
              set.delete(node);
              if (set.size === 0) this._byColBand.delete(bk);
            }
          }
        }
      } else {
        for (let c = node.left; c <= node.right; c++) {
          const set = this._byCol.get(c);
          if (set) {
            set.delete(node);
            if (set.size === 0) this._byCol.delete(c);
          }
        }
      }
    } else if (rowSpan <= RANGE_NARROW_SPAN) {
      for (let r = node.top; r <= node.bottom; r++) {
        const set = this._byRow.get(r);
        if (set) {
          set.delete(node);
          if (set.size === 0) this._byRow.delete(r);
        }
      }
    } else {
      this._wide.delete(node);
    }
  }

  forPoint(row: number, col: number, visit: (dep: number) => void): void {
    const band = this._byColBand.get((row >> RANGE_BAND_SHIFT) * MAX_COLS + col);
    if (band) {
      for (const node of band) {
        if (row >= node.top && row <= node.bottom) {
          for (const dep of node.dependents) visit(dep);
        }
      }
    }
    const cols = this._byCol.get(col);
    if (cols) {
      for (const node of cols) {
        if (row >= node.top && row <= node.bottom) {
          for (const dep of node.dependents) visit(dep);
        }
      }
    }
    const rows = this._byRow.get(row);
    if (rows) {
      for (const node of rows) {
        if (col >= node.left && col <= node.right) {
          for (const dep of node.dependents) visit(dep);
        }
      }
    }
    for (const node of this._wide) {
      if (row >= node.top && row <= node.bottom && col >= node.left && col <= node.right) {
        for (const dep of node.dependents) visit(dep);
      }
    }
  }

  forRect(top: number, left: number, bottom: number, right: number, visit: (dep: number) => void): void {
    const b0 = top >> RANGE_BAND_SHIFT;
    const b1 = bottom >> RANGE_BAND_SHIFT;
    const probes = (right - left + 1) * (b1 - b0 + 1);
    if (probes > this.byKey.size) {
      for (const node of this.byKey.values()) {
        if (node.top <= bottom && node.bottom >= top && node.left <= right && node.right >= left) {
          for (const dep of node.dependents) visit(dep);
        }
      }
      return;
    }
    for (let c = left; c <= right; c++) {
      const cols = this._byCol.get(c);
      if (cols) {
        for (const node of cols) {
          if (node.top <= bottom && node.bottom >= top) {
            for (const dep of node.dependents) visit(dep);
          }
        }
      }
      for (let b = b0; b <= b1; b++) {
        const band = this._byColBand.get(b * MAX_COLS + c);
        if (band) {
          for (const node of band) {
            if (node.top <= bottom && node.bottom >= top) {
              for (const dep of node.dependents) visit(dep);
            }
          }
        }
      }
    }
    if (bottom - top <= RANGE_NARROW_SPAN) {
      for (let r = top; r <= bottom; r++) {
        const rows = this._byRow.get(r);
        if (rows) {
          for (const node of rows) {
            if (node.left <= right && node.right >= left) {
              for (const dep of node.dependents) visit(dep);
            }
          }
        }
      }
    } else {
      for (const set of this._byRow.values()) {
        for (const node of set) {
          if (node.top <= bottom && node.bottom >= top && node.left <= right && node.right >= left) {
            for (const dep of node.dependents) visit(dep);
          }
        }
      }
    }
    for (const node of this._wide) {
      if (node.top <= bottom && node.bottom >= top && node.left <= right && node.right >= left) {
        for (const dep of node.dependents) visit(dep);
      }
    }
  }

  allDependents(visit: (dep: number) => void): void {
    for (const node of this.byKey.values()) {
      for (const dep of node.dependents) visit(dep);
    }
  }
}

interface CachedRange {
  key: string;
  top: number;
  left: number;
  bottom: number;
  right: number;
  value: RangeValue;
}

interface Precedents {
  cells: Set<number>;
  nodes: Set<RangeNode>;
}

interface DefinedName {
  name: string;
  formula: string;
  /** Sheet that unqualified references in the formula point to */
  sheetId: number;
}

/**
 * State of one evaluation pass (one `evaluate()`, or a whole
 * `recalculate()` / `recalculateAffected()`).
 *
 * - `pure`: nothing is stored; every formula cell a reference reaches is
 *   computed afresh once (memoized), so the result never depends on stale caches.
 * - `root`: like `pure`, but the dependencies of everything reached are
 *   recorded for one cell, whose result is cached (`evaluate(raw, key)`).
 * - `commit`: a recalculation. Cells record their own dependencies, results
 *   are cached and spills are written to the sheets.
 */
interface Pass {
  mode: 'pure' | 'root' | 'commit';
  /** Read unchanged formula cells from the last commit, including volatile ones. */
  committed: boolean;
  memo: Map<number, CellResult>;
  /** Values of ranges read in this pass, grouped by sheet id for targeted spill invalidation */
  ranges: Map<number, Map<string, CachedRange>>;
  /** The longest range read from each top, by sheet, top, left and right: `=SUM(A$1:A2)` filled down is each time the last one and a row more */
  heads: Map<string, CachedRange>;
  /** How many values they have */
  rangeValues: number;
  /** With a limit: bytes the ranges take, with what finds values in them, and those of results kept only here */
  bytes: number;
  resultBytes: number;
  /** commit: the row after the last one that a spill covered in this pass, also one that left again */
  spillEnd: number;
  /** commit: cells that must be recomputed rather than read from the cache */
  stale: Set<number> | null;
  /** commit: cells computed in this pass, whose display values are written at the end */
  touched: Set<number>;
  changed: Map<EngineSheet, Set<string>>;
  seq: number;
  started: Map<number, number>;
  /** Cells a spill started or stopped covering, with when */
  shapeChanges: Array<{ id: number; seq: number; released?: boolean }>;
  /** Cells a spill covered at some point in this pass → its anchor, so a formula reading its own spill range is circular */
  claimed: Map<number, number>;
  /** commit: how often the spill of a whole-column reader grew in this pass */
  growths: Map<number, number>;
  /**
   * commit: whole-column readers whose spill grows without end, because it
   * moves the end of what they read (`=A:A*2` below row 1). No size settles
   * that, so they are #SPILL! for the rest of the pass, as in Excel.
   */
  selfFeeding: Set<number>;
  /** commit: whole-column readers that grew but were found to have a size they stop at */
  bounded: Set<number>;
  /** The cell that is reading whole columns and rows in full, to see how large its result can get */
  untrimmed: number | null;
  /**
   * pure / root: the ranges that formulas computed in this pass would spill
   * over. Nothing is written to the sheet in these passes, so cells in them
   * are read from here.
   */
  pureSpills: Array<{ anchor: number; rows: number; cols: number }>;
  /** pure: cells that are read as something else (`evaluateWith()`, `TABLE`) */
  overlay: Overlay<Pass> | null;
}

function newPass(mode: Pass['mode'], committed: boolean, overlay: Overlay<Pass> | null = null): Pass {
  return {
    mode,
    committed,
    memo: new Map(),
    ranges: new Map(),
    heads: new Map(),
    rangeValues: 0,
    bytes: 0,
    resultBytes: 0,
    spillEnd: 0,
    stale: null,
    touched: new Set(),
    changed: new Map(),
    seq: 0,
    started: new Map(),
    shapeChanges: [],
    claimed: new Map(),
    growths: new Map(),
    selfFeeding: new Set(),
    bounded: new Set(),
    untrimmed: null,
    pureSpills: [],
    overlay,
  };
}

/** A cell for `evaluateWith()`: its key (`"row:col"`) and the name of its sheet (default: the active one). */
export interface EngineCell {
  key: string;
  sheet?: string;
}

/** A cell that `evaluateWith()` reads as something else: as a value, or as raw text (a literal or a formula). */
export type CellOverride = EngineCell & ({ value: string | number | boolean | null } | { rawValue: string });

const SUBTOTAL = new Set(['SUBTOTAL']);
const TOTALS = new Set(['SUBTOTAL', 'AGGREGATE']);
const COMPARISONS = new Set(['=', '<>', '<', '>', '<=', '>=']);

/** Stands in for the sheet of a defined name whose sheet was removed: references without a sheet name are #REF! on it. */
const NO_SHEET: EngineSheet = { id: 0, name: '', data: new Map(), rows: MAX_ROWS, cols: MAX_COLS, used: null };

function parseKinds(spec: string): { kinds: ArgKind[]; repeat: ArgKind[] } {
  const [head, tail] = spec.split('|');
  const kinds = [...head] as ArgKind[];
  const repeat = tail !== undefined ? ([...tail] as ArgKind[]) : kinds.length ? [kinds[kinds.length - 1]] : ['a' as ArgKind];
  return { kinds, repeat };
}

const PUBLIC_KINDS: Record<FormulaArgumentKind, ArgKind> = {
  number: 'n',
  text: 't',
  value: 'v',
  array: 'a',
  reference: 'r',
};

/** Options for `new FormulaEngine()`. */
export interface FormulaEngineOptions {
  /** The current date and time as a date serial (days since 1899-12-30), for NOW() and TODAY() */
  now?: () => number;
  /**
   * The workbook's calculation locale (BCP-47, default `'en-US'`): how text
   * in formulas reads and writes numbers and dates (`VALUE("1,5")`,
   * `"Toplam: "&1.5`, `COUNTIF(A:A, ">1,5")`, `TEXT(A1, "#.##0,00")`,
   * `DATEVALUE("30.11.2026")`), UPPER/LOWER/PROPER casing and SORT order.
   * It is workbook data (`Workbook.calcLocale`), the same for every viewer
   * and the server, never the viewer's locale. Resolved with `resolveLocale`.
   */
  calcLocale?: string;
  /**
   * Optional Unix epoch timestamp (ms, e.g. `Date.now() + 5000`) after which
   * evaluation aborts with `EvalTimeoutError`. A function is asked for it
   * again each time, for a moment that moves (time others take not counted).
   */
  deadline?: number | (() => number);
  /**
   * About how many bytes the formulas may take together, with their results
   * (spilled values, arrays in a cell, texts) and the notes of which cells
   * they read. Past it a recalculation aborts with `EvalLimitError`, an
   * `EvalTimeoutError`: running out of memory can't be caught.
   */
  maxBytes?: number;
  /**
   * How much the engine may compute in all, in steps: a part of a formula, a
   * cell that is read for a range, a value a function is given (`callSteps()`), what it does with them (`tick()`).
   * Past it evaluation aborts with `EvalLimitError`. Where a deadline depends
   * on the machine, this is the same everywhere: a step is something like
   * 0.1 µs. What custom functions do is not counted.
   */
  maxSteps?: number;
  /** Zero-based rows excluded by the filters on the named sheet. Call `recalculateFilters` after a change. */
  filteredRows?: (sheet: string) => RowSet | undefined;
  /**
   * Zero-based rows hidden by hand on the named sheet, which only
   * `SUBTOTAL` 101 to 111 and some options of `AGGREGATE` leave out. Call
   * `recalculateFilters` after a change.
   */
  hiddenRows?: (sheet: string) => RowSet | undefined;
}

/** Rows of a sheet: a `Set` of them, or whatever can tell. */
export interface RowSet {
  has(row: number): boolean;
}

/** A sheet as `FormulaEngine.replaceSheets()` takes it. */
export interface EngineSheetInput {
  name: string;
  data: GridData;
  /** Grid size, which bounds spills and whole-column references. Default: the largest grid */
  rows?: number;
  cols?: number;
}

export class FormulaEngine {
  private _functions: Map<string, FunctionEntry> = new Map();
  private _builtinFunctionNames: Set<string> = new Set();
  private _volatileNames: Set<string> = new Set();

  private _sheets: EngineSheet[] = [];
  private _sheetsByName: Map<string, EngineSheet> = new Map();
  private _sheetsById: Map<number, EngineSheet> = new Map();
  private _active!: EngineSheet;
  private _nextSheetId = 1;

  private _names: Map<string, DefinedName> = new Map();
  private _nameDepth = 0;
  private _lambdaDepth = 0;

  private readonly _tables = new TableLookup((id) => this._sheetsById.get(id)?.data);
  /** Merged cells by sheet id, which nothing spills into */
  private readonly _merges = new Map<number, { list: readonly SheetMerge[]; index: RangeIndex }>();
  private _mergesChanged = false;
  /** Formula cells that looked up a table: the folded names they used, `''` for brackets without a name */
  private _tableReaders: Map<number, Set<string>> = new Map();

  private _evaluating: Set<number> = new Set(); // circular reference detection
  private _evalDepth = 0;

  // Dependency tracking for targeted recalculation
  private _precedents: Map<number, Precedents> = new Map();
  private _cellDependents: Map<number, Set<number>> = new Map();
  /** Per-sheet set of cellIds currently present in `_cellDependents`, for fast sheet replacement */
  private _sheetCellDepTargets: Map<number, Set<number>> = new Map();
  private _rangeNodes: Map<number, RangeNodeIndex> = new Map();
  /** The cell whose dependencies are being recorded */
  private _tracking: number | null = null;
  private readonly _filteredRows: FormulaEngineOptions['filteredRows'];
  private readonly _hiddenRows: FormulaEngineOptions['hiddenRows'];
  /** Formula cell → sheets whose row visibility it reads through SUBTOTAL or AGGREGATE. */
  private _filterReaders = new Map<number, Set<number>>();

  /** Results of formula cells, valid for the formula text they were computed from */
  private _results: Map<number, CellResult> = new Map();
  /** Per-sheet set of formula cellIds present in `_results`, for fast sheet replacement */
  private _sheetResults: Map<number, Set<number>> = new Map();
  /**
   * Formula cells that read a whole column or row, with the used extent they
   * read up to. That extent depends on the used part of the workbook (and not
   * on the reader's own spill), so a reader is recomputed when its extent moves.
   */
  private _wholeReaders: Map<number, { rows: number; cols: number }> = new Map();
  /** Cached result of `_spillReach()`; null when spills changed */
  private _reach: SpillReach | null = null;
  /** Counts what changes the dependency graph or the results of formulas: a `Reach` is of one version */
  private _version = 0;
  /** What the cells replaced last can change, for the next evaluation that replaces the same ones */
  private _lastReach: { key: string; reach: Reach } | null = null;
  /** Formulas with TABLE: the cells it replaces, and the formulas it knew that may spill differently then */
  private _dataTables: Map<number, { inputs: number[]; spillers: ReadonlySet<number> }> = new Map();
  private _shapes: Map<string, FormulaShape> = new Map();
  /** Whether a cell with several values was ever shown: single references may then give arrays */
  private _holdsArrays = false;
  /** The formula cell being computed (innermost), whatever the kind of pass */
  private _current: number | null = null;
  /** Formula cells whose result is volatile (NOW, TODAY, ...): recomputed by every recalculation */
  private _volatileCells: Set<number> = new Set();
  /** Spilled cell → the anchor cell whose formula spills into it */
  private _ghosts: Map<number, number> = new Map();
  /** Anchor → size of the range it currently spills over */
  private _spills: Map<number, { rows: number; cols: number }> = new Map();
  /** Anchor → size of the range it would spill over if nothing were in the way */
  private _blocked: Map<number, { rows: number; cols: number }> = new Map();

  private _pass: Pass | null = null;
  private _asts: Map<string, Node | Error> = new Map();
  private _astChars = 0;
  /** Number formats of pivot tables, by sheet and cell */
  private _spillFormats = new Map<number, ReadonlyMap<string, SpillFormats>>();
  /** The calculation locale's conventions, current while this engine evaluates */
  private _conventions: CalcConventions;
  private _deadline: number | (() => number) | null;
  /** Steps until the next look at the clock */
  private _untilLook = 0;
  private _onTimeout: 'throw' | 'busy' = 'throw';
  private _timedOut = false;
  private readonly _maxBytes: number;
  private readonly _maxSteps: number;
  private _steps = 0;
  /** While results are written into the sheets and the notes about them: what that takes is counted, but ends nothing */
  private _writing = false;
  /** Whether a recalculation was given up before its end, so that the next one has to start from nothing */
  private _givenUp = false;
  /** Told by the built-in functions what they do (`tick()`) */
  private readonly _watch: Watch = {
    steps: (steps) => this._count(steps),
    room: (bytes) => this._room(bytes),
    keep: (bytes) => {
      if (this._pass) this._pass.bytes += bytes;
      this._room(0);
    },
  };
  /** Bytes each formula takes, counted when there is a limit, and their sum */
  private _bytes = new Map<number, number>();
  private _bytesTotal = 0;
  /**
   * With a limit: bytes of the arrays that the formulas being computed hold.
   * What evaluating a part of a formula made is gone when it is done, but for
   * its result (`_evalHeld()`), and that of a formula with the formula.
   */
  private _live = 0;
  /** Passes that wait for the one that is running (what-if evaluations): what they keep is there too */
  private readonly _waiting: Pass[] = [];
  /** Cells left #BUSY! by a recalculation that ran out of time; the next one recomputes everything */
  private _busyCells = new Set<number>();
  /** Those of them that were spilling, which keep their place among the spills */
  private _busySpilling = new Set<number>();

  /**
   * Cells whose display value changed in the last recalculation,
   * by sheet name. Includes cells that started or
   * stopped showing a spilled value.
   */
  changes: Map<string, Set<string>> = new Map();

  /**
   * @param options.now - The current date and time as a date serial, for
   *   NOW() and TODAY() (default: the local wall-clock time). A server passes
   *   the time in the workbook's timezone, so its results match the users'.
   */
  constructor(options: FormulaEngineOptions = {}) {
    this._conventions = calcConventionsFor(options.calcLocale);
    this._deadline = options.deadline ?? null;
    this._maxBytes = options.maxBytes ?? Infinity;
    this._maxSteps = options.maxSteps ?? Infinity;
    this._filteredRows = options.filteredRows;
    this._hiddenRows = options.hiddenRows;
    this._active = this._createSheet('Sheet1', new Map());
    this._registerBuiltins(options.now);
    this._builtinFunctionNames = new Set(this._functions.keys());
  }

  /**
   * Set or clear the evaluation deadline (Unix epoch ms, or `null` for no limit).
   *
   * @param onTimeout - `'throw'` (default): evaluation aborts with
   *   `EvalTimeoutError`. `'busy'`: a recalculation finishes instead, and
   *   every formula cell it had not finished when the deadline passed shows
   *   `#BUSY!` and is volatile, so the next recalculation tries it again.
   *   `timedOut` says whether that happened.
   */
  setDeadline(deadline: number | (() => number) | null, onTimeout: 'throw' | 'busy' = 'throw'): void {
    this._deadline = deadline;
    this._onTimeout = onTimeout;
    this._timedOut = false;
  }

  /** Compute something by a deadline of its own, or by the one that is set when that is earlier (`EvalTimeoutError`). */
  before<T>(deadline: number, work: () => T): T {
    const outer = this._deadline;
    this._deadline = Math.min(deadline, this._ends);
    try {
      return work();
    } finally {
      this._deadline = outer;
      this._timedOut = false;
    }
  }

  /** Whether the deadline set by the last `setDeadline()` has passed during evaluation. */
  get timedOut(): boolean {
    return this._timedOut;
  }

  /** Whether a timeout left unfinished formulas that the next recalculation must retry. */
  get hasBusyCells(): boolean {
    return this._busyCells.size > 0;
  }

  /** When the deadline is, now */
  private get _ends(): number {
    const deadline = this._deadline;
    return typeof deadline === 'function' ? deadline() : (deadline ?? Infinity);
  }

  /** Whether what formulas do is counted at all */
  private get _counts(): boolean {
    return this._deadline !== null || this._maxSteps < Infinity;
  }

  /** Count one step; `force`: look at the clock whatever was counted since the last time. */
  private _checkDeadline(force = false): void {
    if (force) this._untilLook = 0;
    this._count(1);
  }

  /**
   * Everything the engine and its built-in functions do goes through here:
   * it ends with the steps there may be, and every so many of them it looks
   * at the clock. So no loop may go on for long without a word to it. What
   * is found while something is written (`_write()`) has to wait for the next
   * call after it: only computing can be given up.
   */
  private _count(steps: number): void {
    this._steps += steps;
    this._untilLook -= steps;
    if (this._writing) return;
    if (this._steps > this._maxSteps) throw new EvalLimitError('steps', this._maxSteps);
    if (this._deadline === null) return;
    // Once passed, every check fails at once: with 'busy' the cells left are not evaluated at all
    if (this._timedOut) throw new EvalTimeoutError();
    if (this._untilLook > 0) return;
    this._untilLook = STEPS_UNSEEN;
    if (Date.now() > this._ends) {
      this._timedOut = true;
      throw new EvalTimeoutError();
    }
  }

  /**
   * Do something that must not be left half done: writing results and spills
   * into the sheets, and the notes of what depends on what. Nothing in it
   * evaluates a formula, and no limit ends it.
   */
  private _write<T>(work: () => T): T {
    const outer = this._writing;
    this._writing = true;
    try {
      return work();
    } finally {
      this._writing = outer;
    }
  }

  /**
   * Say that so many more bytes are about to be taken. Ranges are only kept
   * so that they need not be read again: they go first.
   */
  private _room(bytes: number): void {
    if (this._maxBytes === Infinity || this._writing) return;
    const passes = this._pass ? [...this._waiting, this._pass] : this._waiting;
    let held = this._bytesTotal + TARGET * this._cellDependents.size + this._live + bytes;
    let kept = this._lastReach?.reach.bytes ?? 0;
    for (const pass of passes) {
      held += pass.resultBytes;
      kept += pass.bytes + (pass.overlay?.reach?.bytes ?? 0);
    }
    if (held + kept <= this._maxBytes) return;
    for (const pass of passes) {
      this._dropRanges(pass);
      if (pass.overlay?.reach) dropTemplates(pass.overlay.reach);
    }
    if (this._lastReach) dropTemplates(this._lastReach.reach);
    dropIndexes();
    if (held > this._maxBytes) throw new EvalLimitError('bytes', this._maxBytes);
  }

  /** Something else that is done with the cells of this engine (formatting, filters), counted like its own work. */
  count(steps: number): void {
    this._count(steps);
  }

  /** Whether a passed deadline turns the cells left into `#BUSY!` rather than aborting. */
  private get _timeoutIsBusy(): boolean {
    return this._onTimeout === 'busy' && this._pass?.mode === 'commit';
  }

  // ─── Calculation locale ─────────────────────────────

  /** The calculation locale in effect: the tag of the locale `calcLocale` resolved to (`'en-US'`, `'tr-TR'`). */
  get calcLocale(): string {
    return this._conventions.locale.tag;
  }

  /**
   * Change the calculation locale (see `FormulaEngineOptions.calcLocale`).
   * Every cached result is dropped when it changes, so call `recalculate()`
   * afterwards; the grid does when its `calcLocale` changes or a workbook loads.
   *
   * @param tag - BCP-47 tag; `undefined` or `''` is en-US
   */
  setCalcLocale(tag: string | undefined): void {
    const next = calcConventionsFor(tag);
    if (next === this._conventions) return;
    this._conventions = next;
    this._reset();
  }

  // ─── Functions ──────────────────────────────────────

  /**
   * Register a user-defined formula function.
   * The name is normalized (`functionKey`: case folded, ASCII letters in
   * uppercase) for case-insensitive lookup.
   *
   * @param name - Function name (e.g. "MYFUNC"); stored as its `functionKey`
   * @param fn - The function implementation
   * @param options - How arguments are passed, and whether the result is volatile
   */
  registerFunction(name: string, fn: FormulaFunction, options: FormulaFunctionOptions = {}): void {
    const upper = functionKey(name);
    const kinds = (options.args ?? []).map((k) => PUBLIC_KINDS[k] ?? 'a');
    this._functions.set(upper, {
      fn: (...args) => ownArray(fn(...args)),
      kinds,
      repeat: [kinds.length ? kinds[kinds.length - 1] : 'a'],
      volatile: options.volatile,
      custom: true,
    });
    if (options.volatile) this._volatileNames.add(upper);
    else if (!this._builtinFunctionNames.has(upper)) this._volatileNames.delete(upper);
    this._asts.clear();
    this._astChars = 0;
    this._shapes.clear();
    this._version++;
    // Which formulas are volatile depends on the functions
    this._volatility.clear();
    for (const result of this._results.values()) delete result.volatile;
    this._volatileCells.clear();
  }

  /**
   * Replace the entire set of user-defined functions while keeping built-ins.
   *
   * @param functions - New custom functions keyed by name
   */
  setFunctions(functions: Record<string, FormulaFunction>): void {
    for (const name of Array.from(this._functions.keys())) {
      if (!this._builtinFunctionNames.has(name)) {
        this._functions.delete(name);
        this._volatileNames.delete(name);
      }
    }

    for (const [name, fn] of Object.entries(functions)) {
      this.registerFunction(name, fn);
    }
    this._volatility.clear();
    this._shapes.clear();
  }

  /** Names of all registered functions (upper case), built-in and custom. */
  functionNames(): string[] {
    return [...new Set([...this._functions.keys(), ...Object.keys(this._special)])].sort();
  }

  // ─── Sheets ─────────────────────────────────────────

  private _createSheet(name: string, data: GridData, rows = MAX_ROWS, cols = MAX_COLS): EngineSheet {
    const sheet: EngineSheet = { id: this._nextSheetId++, name, data, rows, cols, used: null };
    this._sheets.push(sheet);
    this._sheetsByName.set(foldCase(name), sheet);
    this._sheetsById.set(sheet.id, sheet);
    return sheet;
  }

  private _sheet(name?: string): EngineSheet {
    if (name === undefined) return this._active;
    const sheet = this._sheetsByName.get(foldCase(name));
    if (!sheet) throw new Error(`Unknown sheet: ${name}`);
    return sheet;
  }

  /** Names of the sheets, in order. */
  sheetNames(): string[] {
    return this._sheets.map((s) => s.name);
  }

  hasSheet(name: string): boolean {
    return this._sheetsByName.has(foldCase(name));
  }

  /** The sheet that keys and unqualified formulas refer to when no sheet is named. */
  get activeSheet(): string {
    return this._active.name;
  }

  setActiveSheet(name: string): void {
    this._active = this._sheet(name);
  }

  /**
   * Add a sheet. Formulas that already refer to its name start resolving
   * after the next `recalculate()`.
   *
   * @param name - Sheet name; must be unique ignoring case
   * @param data - The sheet's cells (default: empty)
   */
  addSheet(name: string, data: GridData = new Map(), rows?: number, cols?: number): void {
    if (this.hasSheet(name)) throw new Error(`Sheet already exists: ${name}`);
    this._createSheet(name, data, rows, cols);
  }

  /**
   * Remove a sheet. Formulas referring to it evaluate to `#REF!` after the
   * next `recalculate()`. The last sheet cannot be removed.
   */
  removeSheet(name: string): void {
    const sheet = this._sheet(name);
    if (this._sheets.length === 1) throw new Error('A workbook needs at least one sheet');
    this._sheets = this._sheets.filter((s) => s !== sheet);
    this._sheetsByName.delete(foldCase(name));
    this._tables.set(sheet.id, []);
    this._merges.delete(sheet.id);
    this._spillFormats.delete(sheet.id);
    this._sheetsById.delete(sheet.id);
    if (this._active === sheet) this._active = this._sheets[0];
    this._reset();
  }

  /**
   * Rename a sheet and rewrite every formula (and defined name) that refers
   * to it, in all sheets.
   *
   * @returns The keys of the cells whose formula text changed, by (new) sheet name
   */
  renameSheet(oldName: string, newName: string): Map<string, string[]> {
    const sheet = this._sheet(oldName);
    const existing = this._sheetsByName.get(foldCase(newName));
    if (existing && existing !== sheet) throw new Error(`Sheet already exists: ${newName}`);
    const rewrite = (formula: string) => renameSheetInFormula(formula, oldName, newName);
    this._sheetsByName.delete(foldCase(oldName));
    sheet.name = newName;
    this._sheetsByName.set(foldCase(newName), sheet);

    const changed = new Map<string, string[]>();
    for (const s of this._sheets) {
      const keys: string[] = [];
      for (const [key, cell] of s.data) {
        if (!cell.rawValue.startsWith('=')) continue;
        const next = rewrite(cell.rawValue);
        if (next !== cell.rawValue) {
          cell.rawValue = next;
          keys.push(key);
        }
      }
      if (keys.length) changed.set(s.name, keys);
    }
    for (const def of this._names.values()) def.formula = rewrite(def.formula);
    this._reset();
    return changed;
  }

  /** Move a sheet to a new position in the order. */
  moveSheet(name: string, index: number): void {
    const sheet = this._sheet(name);
    this._sheets = this._sheets.filter((s) => s !== sheet);
    this._sheets.splice(Math.max(0, Math.min(index, this._sheets.length)), 0, sheet);
  }

  /**
   * Replace every sheet and defined name at once, keeping the registered
   * functions. The first sheet becomes the active one. Call `recalculate()`
   * afterwards.
   *
   * @param sheets - The sheets in order; names must be unique ignoring case
   * @param names - Defined names; `sheet` is the name of the sheet their unqualified references point to
   * @throws {Error} If there are no sheets, or two have the same name
   */
  replaceSheets(sheets: EngineSheetInput[], names: Array<{ name: string; formula: string; sheet?: string }> = []): void {
    if (sheets.length === 0) throw new Error('A workbook needs at least one sheet');
    // What a timed-out recalculation left is about the sheets being replaced (their ids are reused)
    this._busyCells.clear();
    this._busySpilling.clear();
    const seen = new Set<string>();
    for (const sheet of sheets) {
      if (seen.has(foldCase(sheet.name))) throw new Error(`Sheet already exists: ${sheet.name}`);
      seen.add(foldCase(sheet.name));
    }
    this._sheets = [];
    this._sheetsByName.clear();
    this._sheetsById.clear();
    this._nextSheetId = 1;
    this._tables.clear();
    this._merges.clear();
    for (const sheet of sheets) {
      this._createSheet(sheet.name, sheet.data);
      this.setSheetSize(sheet.rows ?? MAX_ROWS, sheet.cols ?? MAX_COLS, sheet.name);
    }
    this._active = this._sheets[0];
    this._reset();
    this.changes = new Map();
    this.setNames(names);
  }

  /**
   * Set a sheet's grid size, which whole-column/row references and spills are bounded by.
   *
   * @returns Whether the size changed
   */
  setSheetSize(rows: number, cols: number, sheet?: string): boolean {
    const s = this._sheet(sheet);
    const nextRows = Math.min(MAX_ROWS, Math.max(1, rows));
    const nextCols = Math.min(MAX_COLS, Math.max(1, cols));
    if (s.rows === nextRows && s.cols === nextCols) return false;
    s.rows = nextRows;
    s.cols = nextCols;
    return true;
  }

  /** The data map of a sheet. */
  getSheetData(sheet?: string): GridData {
    return this._sheet(sheet).data;
  }

  /** Update the data reference for evaluation (full reset of dep graph and cache) */
  setData(data: GridData, sheet?: string): void {
    const s = this._sheet(sheet);
    s.data = data;
    s.used = null;
    this._busyCells.clear();
    this._busySpilling.clear();
    this._reset();
  }

  /**
   * Update the data reference while preserving the dependency graph for
   * unchanged cells. Only clears deps and cache for the specified changed keys,
   * allowing recalculateAffected() to use the existing graph for BFS traversal.
   */
  updateData(data: GridData, changedKeys: string[], sheet?: string): void {
    const s = this._sheet(sheet);
    const sameMap = s.data === data;
    s.data = data;
    this._version++;
    if (sameMap) this._updateUsed(s, changedKeys);
    else s.used = null;
    for (const key of changedKeys) {
      const { row, col } = parseKey(key);
      const id = cellId(s, row, col);
      this._tables.cellChanged(s.id, row, col);
      this._clearDeps(id);
      this._deleteResult(id);
    }
  }

  /**
   * Replace one sheet's data and recalculate only formulas affected by that
   * sheet (formulas on it, formulas reading it, volatile formulas, and whole
   * column/row readers whose extent moved). Unrelated sheets keep their
   * dependency graph and cached results.
   */
  replaceSheet(data: GridData, sheet?: string): Set<string> {
    const s = this._sheet(sheet);
    // Nothing to go on from, or a recalculation that wasn't finished
    if ((this._precedents.size === 0 && this._results.size === 0) || this._busyCells.size > 0 || this._givenUp) {
      s.data = data;
      s.used = null;
      const changed = this.recalculate();
      return sheet === undefined || s === this._active ? changed : this.changes.get(s.name) ?? new Set();
    }
    const roots: number[] = [];
    const directTargets = this._sheetCellDepTargets.get(s.id);
    if (directTargets) {
      for (const target of directTargets) {
        const deps = this._cellDependents.get(target);
        if (deps) for (const dep of deps) roots.push(dep);
      }
    }
    const rangeIdx = this._rangeNodes.get(s.id);
    if (rangeIdx) rangeIdx.allDependents((dep) => roots.push(dep));

    // Drop old results, deps and spills owned by formulas on this sheet
    const oldResults = this._sheetResults.get(s.id);
    if (oldResults) {
      for (const id of [...oldResults]) {
        this._clearDeps(id);
        this._deleteResult(id);
        this._volatileCells.delete(id);
        this._blocked.delete(id);
      }
    }
    for (const [anchor, spill] of [...this._spills]) {
      if (idSheet(anchor) !== s.id) continue;
      const r0 = idRow(anchor);
      const c0 = idCol(anchor);
      for (let r = 0; r < spill.rows; r++) {
        for (let c = 0; c < spill.cols; c++) {
          if (r === 0 && c === 0) continue;
          const ghost = cellId(s, r0 + r, c0 + c);
          if (this._ghosts.get(ghost) === anchor) this._ghosts.delete(ghost);
        }
      }
      this._spills.delete(anchor);
      this._reach = null;
    }

    s.data = data;
    s.used = null;
    this._tables.forgetColumns();
    for (const id of this._tableReaders.keys()) roots.push(id);
    return this._inPass('commit', (pass) => {
      for (const [key, cell] of s.data) {
        if (cell.spilledFrom !== undefined || (cell.rawValue === '' && (cell.spill || cell.array))) {
          this._releaseGhostCell(s, key, cell, pass);
        } else if (cell.rawValue.startsWith('=')) {
          const { row, col } = parseKey(key);
          roots.push(cellId(s, row, col));
        } else if (cell.spill || cell.array) this._releaseAnchor(s, key, cell, pass);
      }
      for (const id of this._volatileCells) roots.push(id);
      for (const id of this._movedWholeReaders(pass)) roots.push(id);
      this._runCommit(pass, this._closure(roots));
      return this._write(() => this._finishCommit(pass, s));
    });
  }

  private _setResult(id: number, result: CellResult): void {
    this._version++;
    this._results.set(id, result);
    const sid = idSheet(id);
    let set = this._sheetResults.get(sid);
    if (!set) this._sheetResults.set(sid, (set = new Set()));
    set.add(id);
  }

  private _deleteResult(id: number): void {
    if (!this._results.delete(id)) return;
    this._version++;
    this._bytesTotal -= this._bytes.get(id) ?? 0;
    this._bytes.delete(id);
    const sid = idSheet(id);
    const set = this._sheetResults.get(sid);
    if (set) {
      set.delete(id);
      if (set.size === 0) this._sheetResults.delete(sid);
    }
  }

  private _updateUsed(sheet: EngineSheet, changedKeys: string[]): void {
    if (!sheet.used) return;
    for (const key of changedKeys) {
      const { row, col } = parseKey(key);
      const cell = sheet.data.get(key);
      if (cell && cell.rawValue !== '') {
        if (row >= sheet.used.rows) sheet.used.rows = row + 1;
        if (col >= sheet.used.cols) sheet.used.cols = col + 1;
      } else if (row === sheet.used.rows - 1 || col === sheet.used.cols - 1) {
        sheet.used = null;
        return;
      }
    }
  }

  /** Forget every cached result, dependency and spill (the next recalculation rebuilds them). */
  private _reset(): void {
    this._version++;
    this._holdsArrays = false;
    this._shapes.clear();
    this._dataTables.clear();
    this._precedents.clear();
    this._cellDependents.clear();
    this._sheetCellDepTargets.clear();
    this._rangeNodes.clear();
    this._results.clear();
    this._bytes.clear();
    this._bytesTotal = 0;
    this._sheetResults.clear();
    this._volatileCells.clear();
    this._wholeReaders.clear();
    this._filterReaders.clear();
    this._tableReaders.clear();
    this._tables.forgetColumns();
    this._reach = null;
    this._ghosts.clear();
    this._spills.clear();
    this._blocked.clear();
  }

  // ─── Defined names ──────────────────────────────────

  /**
   * Define (or redefine) a name for a formula: a reference (`=A1:A10`,
   * `=Sheet2!B2`), a constant (`=0.19`) or a LAMBDA. Names are workbook-wide
   * and case-insensitive. Call `recalculate()` afterwards.
   *
   * @param name - The name; must be an identifier that is not a cell reference
   * @param formula - What the name stands for, with or without the leading `=`
   * @param sheet - Sheet that unqualified references in the formula point to (default: the active sheet)
   */
  defineName(name: string, formula: string, sheet?: string): void {
    if (!isValidName(name)) throw new Error(`Invalid name: ${name}`);
    this._shapes.clear();
    this._names.set(foldCase(name), {
      name,
      formula: formula.startsWith('=') ? formula : '=' + formula,
      sheetId: this._sheet(sheet).id,
    });
  }

  /** Remove a defined name. Returns whether it existed. */
  removeName(name: string): boolean {
    this._shapes.clear();
    return this._names.delete(foldCase(name));
  }

  hasName(name: string): boolean {
    return this._names.has(foldCase(name));
  }

  /** All defined names with their formulas and the sheet their unqualified references point to. */
  getNames(): Array<{ name: string; formula: string; sheet: string }> {
    return [...this._names.values()].map((d) => ({
      name: d.name,
      formula: d.formula,
      sheet: this._sheetsById.get(d.sheetId)?.name ?? '',
    }));
  }

  /**
   * Change the formula of an existing name, keeping the sheet its
   * unqualified references point to (even one that no longer exists).
   *
   * @returns Whether the name exists
   */
  setNameFormula(name: string, formula: string): boolean {
    const def = this._names.get(foldCase(name));
    if (!def) return false;
    this._shapes.clear();
    def.formula = formula.startsWith('=') ? formula : '=' + formula;
    return true;
  }

  /** Apply a rewrite to the formula of every defined name, in place. */
  mapNameFormulas(rewrite: (formula: string) => string): void {
    this._shapes.clear();
    for (const def of this._names.values()) def.formula = rewrite(def.formula);
  }

  /**
   * Replace all defined names. A name without `sheet` is based on the active
   * sheet. One whose `sheet` is not a sheet of the workbook (as `getNames()`
   * reports, with `''`, a name whose sheet was removed) keeps having no
   * sheet: its references without a sheet name stay `#REF!`.
   */
  setNames(names: Array<{ name: string; formula: string; sheet?: string }>): void {
    this._names.clear();
    this._shapes.clear();
    for (const n of names) {
      if (n.sheet === undefined || this.hasSheet(n.sheet)) {
        this.defineName(n.name, n.formula, n.sheet);
        continue;
      }
      if (!isValidName(n.name)) throw new Error(`Invalid name: ${n.name}`);
      this._names.set(foldCase(n.name), {
        name: n.name,
        formula: n.formula.startsWith('=') ? n.formula : '=' + n.formula,
        sheetId: NO_SHEET.id,
      });
    }
  }

  // ─── Tables ─────────────────────────────────────────

  /**
   * Set the tables of a sheet, which structured references (`Sales[Amount]`)
   * resolve to. Their column names are read from the header cells. The next
   * `recalculateAffected()` (with or without changed cells) or
   * `recalculate()` recomputes the formulas that use them.
   */
  setTables(tables: readonly SheetTable[], sheet?: string): void {
    this._tables.set(this._sheet(sheet).id, tables);
  }

  /**
   * Set the merged cells of a sheet (`WorkbookSheet.merges`). As in Excel a
   * formula can't spill into them, nor from one: `#SPILL!`. The next
   * `recalculateAffected()` or `recalculate()` takes them into account.
   */
  setMerges(merges: readonly SheetMerge[], sheet?: string): void {
    const { id } = this._sheet(sheet);
    if ((this._merges.get(id)?.list ?? []) === merges || (merges.length === 0 && !this._merges.has(id))) return;
    if (merges.length > 0) this._merges.set(id, { list: merges, index: new RangeIndex(effectiveMerges(merges).map((m) => m.range)) });
    else this._merges.delete(id);
    this._mergesChanged = true;
  }

  /** The table with a name, ignoring case, with its sheet and column names. */
  findTable(name: string): { table: SheetTable; sheet: string; columns: readonly string[] } | null {
    const entry = this._tables.byName(foldCase(name));
    const sheet = entry && this._sheetsById.get(entry.sheetId);
    return sheet ? { table: entry.table, sheet: sheet.name, columns: this._tables.columns(entry) } : null;
  }

  /** The formulas that looked up a table that changed, and those whose spill is or was blocked by one or by merged cells. */
  private _changedTableReaders(): number[] {
    const changed = this._tables.takeChanges();
    if (changed.size === 0 && !this._mergesChanged) return [];
    this._mergesChanged = false;
    const roots: number[] = [];
    for (const [id, names] of this._tableReaders) {
      if (names.has('')) roots.push(id);
      else for (const name of names) if (changed.has(name)) { roots.push(id); break; }
    }
    // Where a table or a merge now is, nothing may spill; where one was, it may again
    for (const id of this._blocked.keys()) roots.push(id);
    for (const id of this._spills.keys()) roots.push(id);
    return roots;
  }

  /** Remember that the cell being computed depends on what `name` means as a table. */
  private _trackTable(name: string): void {
    if (this._tracking === null) return;
    let names = this._tableReaders.get(this._tracking);
    if (!names) this._tableReaders.set(this._tracking, (names = new Set()));
    names.add(name);
  }

  private _structRef(name: string | null, ref: StructRef, ctx: EvalCtx): RefValue {
    const key = name === null ? '' : foldCase(name);
    this._trackTable(key);
    const entry = name === null ? this._tables.at(ctx.sheet.id, ctx.row, ctx.col) : this._tables.byName(key);
    const sheet = entry && this._sheetsById.get(entry.sheetId);
    if (!sheet) throw new Error('#REF!');
    const { range, totalsRow } = entry.table;
    const cells = resolveStruct(ref, { range, totalsRow, columns: this._tables.columns(entry) }, ctx.sheet === sheet ? ctx.row : null);
    if (typeof cells === 'string') throw new Error(cells);
    const { start, end } = cells;
    return this._makeRef(sheet, start.row, start.col, end.row, end.col, null, start.row !== end.row || start.col !== end.col);
  }

  // ─── Evaluation API ─────────────────────────────────

  /**
   * A cell's value with its type and full precision (its display text is
   * rounded to 15 digits): a literal as it reads, a formula's result as the
   * last recalculation computed it, a spilled value, or `null` for a blank
   * cell. A formula that was not computed yet is evaluated without
   * recording anything.
   *
   * @param key - Cell key in `"row:col"` format
   * @param sheet - Sheet name (default: the active sheet)
   */
  cellValue(key: string, sheet?: string): CellValue {
    const s = this._sheet(sheet);
    const { row, col } = parseKey(key);
    const id = cellId(s, row, col);
    const raw = s.data.get(key)?.rawValue ?? '';
    if (raw === '') {
      const anchor = this._ghosts.get(id);
      const full = anchor === undefined ? undefined : this._results.get(anchor)?.full;
      if (anchor === undefined || !full) return null;
      return toCellValue(full.get(row - idRow(anchor), col - idCol(anchor)));
    }
    if (!raw.startsWith('=')) return toCellValue(literalValue(raw));
    let result = this._results.get(id);
    if (!result || result.raw !== raw) result = this._evaluateRaw(raw, undefined, s.name, { row, col });
    return result.error !== undefined ? { error: result.error } : toCellValue(result.value);
  }

  /**
   * What cells would give if others held something else, without changing
   * anything: what a goal seek, a scenario or a data table asks. Whatever
   * the given cells can't change is read as the last recalculation left it
   * (a volatile formula is not rolled again); the rest is computed for this
   * call only. The column names of tables are those of the stored header
   * cells. The deadline applies (`EvalTimeoutError`).
   *
   * @param overrides - Cells to read as something else
   * @param target - The cell wanted, or several, which costs less than one call each
   * @returns Their values as `cellValue()` gives them
   */
  evaluateWith(overrides: readonly CellOverride[], target: EngineCell): CellValue;
  evaluateWith(overrides: readonly CellOverride[], target: readonly EngineCell[]): CellValue[];
  evaluateWith(overrides: readonly CellOverride[], target: EngineCell | readonly EngineCell[]): CellValue | CellValue[] {
    const many = Array.isArray(target) ? (target as readonly EngineCell[]) : null;
    const values = this.readWith(overrides, (valueOf) => (many ?? [target as EngineCell]).map(valueOf));
    return many ? values : values[0];
  }

  /**
   * Compute something with cells that hold something else, without changing
   * anything: what the validation of typed values needs, whose rules are
   * formulas of their own. Within `read`, `evaluateArray()` and the function
   * it is given see the workbook as it would be. `read` can be called more
   * than once, so it only computes.
   */
  readWith<T>(overrides: readonly CellOverride[], read: (valueOf: (cell: EngineCell) => CellValue) => T): T {
    const at = ({ key, sheet }: EngineCell) => ({ sheet: this._sheet(sheet), ...parseKey(key) });
    const replaced = overrides.map((given): Replacement =>
      'rawValue' in given ? { ...at(given), cell: { rawValue: given.rawValue } } : replacement(at(given), given.value ?? undefined)
    );
    const valueOf = (cell: EngineCell) => {
      const { sheet, row, col } = at(cell);
      return toCellValue(this._valueAt(sheet, row, col));
    };
    return this._inPass('pure', () => this._readOver(this._newOverlay(null), replaced, () => read(valueOf)), true);
  }

  /**
   * The unformatted result of a cell's raw value: for a formula, the result
   * cached by the last evaluation of that cell (`recalculate()`,
   * `recalculateAffected()` or `evaluate(rawValue, key)`), when it was
   * computed from the same formula text; for a cell showing a spilled value,
   * that value. Falls back to evaluating `rawValue` without recording
   * dependencies (cells not evaluated yet).
   *
   * Prefer this over `evaluate(rawValue)` for cells that were just
   * recalculated: a standalone evaluation re-walks every precedent, which
   * makes formatting a long formula chain quadratic.
   *
   * @param key - Cell key in `"row:col"` format
   * @param rawValue - The cell's raw value
   * @param sheet - Sheet name (default: the active sheet)
   * @returns The display value and resolved type
   */
  resultFor(key: string, rawValue: string, sheet?: string): EvalResult {
    const s = this._sheet(sheet);
    const { row, col } = parseKey(key);
    const id = cellId(s, row, col);
    if (rawValue.startsWith('=')) {
      // Also for a volatile formula: what the last recalculation gave is what its
      // dependents were computed from, and asking for it must not roll again
      const cached = this._results.get(id);
      if (cached && cached.raw === rawValue) return this._resultToDisplay(cached);
      return this.evaluate(rawValue, undefined, sheet, { row, col });
    }
    if (rawValue === '') {
      const anchor = this._ghosts.get(id);
      if (anchor !== undefined) {
        const full = this._results.get(anchor)?.full;
        if (full) return this._toDisplay(full.get(row - idRow(anchor), col - idCol(anchor)));
      }
    }
    return this.evaluate(rawValue);
  }

  /**
   * Evaluate a raw value. If it starts with `=`, parse and execute the formula.
   * Otherwise, return the value as-is (possibly coerced to number/boolean).
   * For a formula whose result is an array of several cells, this is the
   * top-left value; use `evaluateValue()` for the whole array.
   *
   * @param rawValue - The raw cell value (formula or literal)
   * @param forCellKey - If provided, registers dependencies for this cell key
   *   (side-effect: updates the dep graph and result cache)
   * @param sheet - Sheet the formula is on (default: the active sheet)
   * @param at - Cell the formula is evaluated as, for ROW() and COLUMN(), when no key is given
   * @returns The display value and resolved type
   */
  evaluate(rawValue: string, forCellKey?: string, sheet?: string, at?: { row: number; col: number }): EvalResult {
    if (!rawValue || rawValue.trim() === '' || !rawValue.startsWith('=')) {
      if (forCellKey) {
        const s = this._sheet(sheet);
        const { row, col } = parseKey(forCellKey);
        const id = cellId(s, row, col);
        this._clearDeps(id);
        this._deleteResult(id);
      }
      if (!rawValue || rawValue.trim() === '') return { displayValue: '', type: 'text' };
      return this.coerceValue(rawValue);
    }
    return this._resultToDisplay(this._evaluateRaw(rawValue, forCellKey, sheet, at));
  }

  /**
   * Evaluate a formula and return its value rather than its display text: a
   * number, string or boolean (a blank result is `0`, as in a cell), a
   * `RangeValue` for an array result, or an error code string such as `'#DIV/0!'`.
   * Nothing is cached or recorded.
   *
   * @param formula - The formula, starting with `=`
   * @param sheet - Sheet the formula is on (default: the active sheet)
   * @param at - Cell the formula is evaluated as, for ROW() and COLUMN()
   */
  evaluateValue(formula: string, sheet?: string, at?: { row: number; col: number }): unknown {
    const result = this._evaluateRaw(formula.startsWith('=') ? formula : '=' + formula, undefined, sheet, at);
    // An array whose first element is an error is still the whole array
    if (result.full) return result.full;
    return result.error !== undefined ? result.error : result.value;
  }

  /**
   * Evaluate a formula against the sheet as the last recalculation left it:
   * formula cells it refers to give the results they have (a volatile one is
   * not rolled again), instead of being computed afresh as `evaluate()` does.
   * For formulas that test what the grid shows, such as conditional formats.
   * Only cells that have no result yet are computed. Nothing is cached or recorded.
   *
   * @param rawValue - The formula, starting with `=` (other text is returned as a literal)
   * @param sheet - Sheet the formula is on (default: the active sheet)
   * @param at - Cell the formula is evaluated as, for ROW() and COLUMN()
   */
  evaluateCommitted(rawValue: string, sheet?: string, at?: { row: number; col: number }): EvalResult {
    if (!rawValue || rawValue.trim() === '') return { displayValue: '', type: 'text' };
    if (!rawValue.startsWith('=')) return this.coerceValue(rawValue);
    const s = this._sheet(sheet);
    const result = this._inPass(
      'pure',
      () => this._deferring(null, () => this._computeExpression(rawValue, s, at?.row ?? 0, at?.col ?? 0)),
      true
    );
    return this._resultToDisplay(result);
  }

  private _evaluateRaw(
    rawValue: string,
    forCellKey: string | undefined,
    sheet: string | undefined,
    at: { row: number; col: number } | undefined
  ): CellResult {
    const s = this._sheet(sheet);
    if (!forCellKey) {
      return this._inPass('pure', () =>
        this._deferring(null, () => this._computeExpression(rawValue, s, at?.row ?? 0, at?.col ?? 0))
      );
    }

    const { row, col } = parseKey(forCellKey);
    const id = cellId(s, row, col);
    const cached = this._results.get(id);
    if (cached && cached.raw === rawValue && !cached.volatile) return cached;

    // Keep the cell marked in-progress across deferred retries so a long chain
    // leading back to it is reported as circular rather than reading its old value.
    return this._inPass('root', () => {
      this._clearDeps(id);
      const previous = this._tracking;
      this._tracking = id;
      try {
        const result = this._deferring(id, () => this._computeCell(id, s, row, col, rawValue));
        this._setResult(id, result);
        // A volatile formula registered this way is recomputed by every recalculation too
        if (result.volatile) this._volatileCells.add(id);
        else this._volatileCells.delete(id);
        return result;
      } finally {
        this._tracking = previous;
      }
    });
  }

  /**
   * Re-evaluate all formula cells in every sheet.
   * Clears and rebuilds the entire dependency graph and result cache.
   *
   * @returns Keys of the active sheet's cells whose display value or type changed
   *   (see `changes` for all sheets)
   */
  recalculate(): Set<string> {
    const busySpilling = this._busySpilling;
    this._busyCells = new Set();
    this._busySpilling = new Set();
    this._mergesChanged = false;
    this._givenUp = false;
    this._reset();
    return this._inPass('commit', (pass) => {
      const stale = new Set<number>();
      // Spilled values are recomputed from scratch. Formulas that were spilling
      // go first, so of two overlapping spills the same one keeps its range.
      for (const sheet of this._sheets) {
        sheet.used = null;
        for (const [key, cell] of sheet.data) {
          if (cell.spilledFrom !== undefined || (cell.rawValue === '' && (cell.spill || cell.array))) {
            this._releaseGhostCell(sheet, key, cell, pass);
          } else if (cell.rawValue.startsWith('=')) {
            const { row, col } = parseKey(key);
            const id = cellId(sheet, row, col);
            // One that was spilling when a recalculation ran out of time lost its spill, not its place
            if (cell.spill || busySpilling.has(id)) stale.add(id);
          } else if (cell.spill || cell.array) this._releaseAnchor(sheet, key, cell, pass);
        }
      }
      for (const sheet of this._sheets) {
        for (const [key, cell] of sheet.data) {
          if (cell.rawValue.startsWith('=')) {
            const { row, col } = parseKey(key);
            stale.add(cellId(sheet, row, col));
          }
        }
      }
      this._runCommit(pass, stale);
      return this._write(() => this._finishCommit(pass));
    });
  }

  /**
   * Recalculate only formulas affected by the given changed cell keys.
   * Uses BFS traversal of the reverse dependency graph for targeted recalculation.
   * Falls back to full `recalculate()` if the dep graph is empty.
   *
   * @param changedKeys - Cell keys whose raw values changed
   * @param sheet - Sheet the keys are on (default: the active sheet)
   * @returns Keys of that sheet's cells whose display value or type changed
   *   (see `changes` for all sheets)
   */
  recalculateAffected(changedKeys: string[], sheet?: string): Set<string> {
    const s = this._sheet(sheet);
    // If the dependency graph is empty but data exists, fall back to a full
    // recalculate so we never silently skip dependents after a setData() call.
    // So too after a recalculation ran out of time: what it left unfinished
    // lost its spills and its place among them, which only a full pass restores.
    if (
      this._givenUp ||
      this._busyCells.size > 0 ||
      (this._precedents.size === 0 && this._results.size === 0 && this._sheets.some((sh) => sh.data.size > 0))
    ) {
      const changed = this.recalculate();
      return sheet === undefined || s === this._active ? changed : this.changes.get(s.name) ?? new Set();
    }

    // Only the changed sheet's stored cells changed; spills update `_reach` separately
    this._updateUsed(s, changedKeys);
    return this._inPass('commit', (pass) => {
      const roots: number[] = [];
      for (const key of changedKeys) {
        const { row, col } = parseKey(key);
        const id = cellId(s, row, col);
        roots.push(id);
        this._tables.cellChanged(s.id, row, col);
        // A value written into a spill range blocks the spill; one removed from
        // a blocked range lets it through
        const anchor = this._ghosts.get(id);
        if (anchor !== undefined) roots.push(anchor);
        for (const [blockedId, size] of this._blocked) {
          if (idSheet(blockedId) !== s.id) continue;
          const r0 = idRow(blockedId);
          const c0 = idCol(blockedId);
          if (row >= r0 && row < r0 + size.rows && col >= c0 && col < c0 + size.cols) roots.push(blockedId);
        }
      }
      for (const id of this._changedTableReaders()) roots.push(id);
      for (const id of this._volatileCells) roots.push(id);
      // The change may have moved the end of the used part of the workbook
      for (const id of this._movedWholeReaders(pass)) roots.push(id);
      this._runCommit(pass, this._closure(roots));
      return this._write(() => this._finishCommit(pass, s));
    });
  }

  /**
   * Recompute formulas that read which rows of the given sheets are filtered
   * out or hidden by hand (`SUBTOTAL`, `AGGREGATE`), and their dependents.
   * Keeps the values (including volatile inputs) on which the filters were based.
   * Returns whether a recalculation ran. See `changes` for the changed cells.
   */
  recalculateFilters(sheets: string[]): boolean {
    const changed = new Set(sheets.map((name) => this._sheet(name).id));
    // A previous timeout may have left a formula without its dependencies or its spill.
    // During a load the original deadline still applies to the filter pass.
    if (this._givenUp || (this._busyCells.size && !this._timedOut)) {
      this.recalculate();
      return true;
    }
    const roots: number[] = [];
    for (const [id, sources] of this._filterReaders) {
      for (const sheet of sources) {
        if (changed.has(sheet)) {
          roots.push(id);
          break;
        }
      }
    }
    if (!roots.length) {
      this.changes = new Map();
      return false;
    }
    this._inPass(
      'commit',
      (pass) => {
        this._runCommit(pass, this._closure(roots));
        this._write(() => this._finishCommit(pass));
      },
      true
    );
    return true;
  }

  /**
   * The cells a reference or a defined name stands for: `"B5"`, `"A1:C3"`,
   * `"Sheet2!A:A"`, `"sales"`, `"A1#"`. Null when the text is neither, or the name
   * does not refer to cells (a constant, a LAMBDA).
   *
   * @param text - A reference or name, with or without a leading `=`
   * @param sheet - Sheet that a reference without a sheet name points to (default: the active sheet)
   */
  referenceOf(
    text: string,
    sheet?: string
  ): { sheet: string; start: { row: number; col: number }; end: { row: number; col: number } } | null {
    const s = this._sheet(sheet);
    const formula = text.startsWith('=') ? text : '=' + text;
    return this._inPass('pure', () => {
      try {
        const ast = this._parse(formula);
        // Only something that names cells: no arithmetic, no function calls
        const names = (node: Node): boolean =>
          node.t === 'ref' || node.t === 'name' || node.t === 'struct' || (node.t === 'unary' && node.op === '#' && names(node.x)) || (node.t === 'bin' && node.op === ':' && names(node.l) && names(node.r));
        if (!names(ast)) return null;
        const ref = this._eval(ast, { sheet: s, row: 0, col: 0, scope: null });
        if (!(ref instanceof RefValue)) return null;
        return {
          sheet: ref.sheet.name,
          start: { row: ref.top, col: ref.left },
          end: { row: ref.bottom, col: ref.right },
        };
      } catch (e) {
        if (e instanceof EvalTimeoutError) throw e;
        return null;
      }
    });
  }

  /** The size of the range a cell's formula spills over, or null when it doesn't spill. */
  spillRange(key: string, sheet?: string): { rows: number; cols: number } | null {
    const s = this._sheet(sheet);
    const { row, col } = parseKey(key);
    return this._spills.get(cellId(s, row, col)) ?? null;
  }

  /**
   * For a formula that shows `#SPILL!`: the size of the range its result
   * needs. Null when the cell's result is not a blocked spill.
   */
  blockedSpill(key: string, sheet?: string): { rows: number; cols: number } | null {
    const s = this._sheet(sheet);
    const { row, col } = parseKey(key);
    return this._blocked.get(cellId(s, row, col)) ?? null;
  }

  // ─── Passes ─────────────────────────────────────────

  private _inPass<T>(mode: Pass['mode'], fn: (pass: Pass) => T, committed = false): T {
    // Coercions read the conventions of the engine evaluating now; put back the caller's
    // (another engine's, when a custom function of it called this one) when done
    const outer = swapCalcConventions(this._conventions);
    const outerWatch = swapWatch(this._counts ? this._watch : null);
    try {
      return this._inOwnPass(mode, fn, committed);
    } finally {
      swapWatch(outerWatch);
      swapCalcConventions(outer);
    }
  }

  /**
   * Runs what only computes on the workbook as the last recalculation left it
   * (`evaluateCommitted()`, `evaluateArray()`, `cellValue()`), and reads each
   * range once for all of it, over any number of calls: for asking something
   * for many cells one by one. Take a new one when what is stored changed; a
   * recalculation makes it start again by itself.
   */
  reader(): <T>(read: () => T) => T {
    let kept: { pass: Pass; version: number } | null = null;
    return (read) =>
      this._inPass(
        'pure',
        (pass) => {
          // Within something else (a custom function), which has a pass of its own
          if (pass.mode !== 'pure' || !pass.committed || pass.overlay) return read();
          if (kept?.version !== this._version) kept = { pass: newPass('pure', true), version: this._version };
          this._pass = kept.pass;
          try {
            return read();
          } catch (e) {
            // What was cut short is not known
            kept = null;
            throw e;
          } finally {
            this._pass = pass;
          }
        },
        true
      );
  }

  private _noteArrays(): void {
    if (this._holdsArrays) return;
    this._holdsArrays = true;
    this._version++;
  }

  private _inOwnPass<T>(mode: Pass['mode'], fn: (pass: Pass) => T, committed: boolean): T {
    if (this._pass) {
      this._checkDeadline(true);
      // Reentrant call (e.g. a custom function evaluating something): share the pass
      return fn(this._pass);
    }
    try {
      // A recalculation under a 'busy' deadline always runs, to mark what it cannot finish
      if (!(this._onTimeout === 'busy' && mode === 'commit')) this._checkDeadline(true);
      if (mode !== 'pure') this._version++;
      return fn((this._pass = newPass(mode, committed)));
    } catch (e) {
      if (mode === 'commit') this._givenUp = true;
      throw e;
    } finally {
      this._pass = null;
      this._live = 0;
    }
  }

  /** Compute every stale cell, then again whatever read a range that a spill grew into or left. */
  private _runCommit(pass: Pass, stale: Set<number>): void {
    for (let round = 0; round < MAX_SPILL_ROUNDS && stale.size > 0; round++) {
      pass.stale = stale;
      this._dropRanges(pass);
      for (const id of stale) pass.memo.delete(id);
      pass.shapeChanges = [];

      for (const id of stale) {
        if (this._onTimeout === 'busy') {
          // Checked before every cell, as one cell can take long; past it, the cells left become #BUSY!
          if (!this._timedOut && Date.now() > this._ends) this._timedOut = true;
        } else {
          this._checkDeadline();
        }
        if (pass.memo.has(id)) continue;
        const sheet = this._sheetsById.get(idSheet(id));
        if (!sheet) continue;
        const row = idRow(id);
        const col = idCol(id);
        const cell = sheet.data.get(cellKey(row, col));
        if (!cell || !cell.rawValue.startsWith('=')) {
          // No longer a formula: drop what it left behind
          this._clearDeps(id);
          this._deleteResult(id);
          this._volatileCells.delete(id);
          this._write(() => this._materialize(id, sheet, row, col, { raw: '' }, pass));
          if (cell && (cell.spill || cell.array) && cell.spilledFrom === undefined) this._releaseAnchor(sheet, cellKey(row, col), cell, pass);
          continue;
        }
        this._deferring(id, () => this._computeCell(id, sheet, row, col, cell.rawValue));
      }

      stale = this._write(() => this._unsettled(pass, stale));
    }
    pass.stale = null;
  }

  /** The cells to compute again after a round of a recalculation, because of the spills written in it. */
  private _unsettled(pass: Pass, stale: ReadonlySet<number>): Set<number> {
    // Cells that read a cell before a spill started (or stopped) covering it saw the wrong value
    const again: number[] = [];
    for (const change of pass.shapeChanges) {
      this._eachDependent(change.id, (dep) => {
        const started = pass.started.get(dep);
        if (started === undefined || started < change.seq) again.push(dep);
      });
    }
    // A spill that left a cell may have made room for one that was blocked there
    if (this._blocked.size > 0) {
      for (const [blockedId, size] of this._blocked) {
        const sid = idSheet(blockedId);
        const top = idRow(blockedId);
        const left = idCol(blockedId);
        for (const change of pass.shapeChanges) {
          if (!change.released || idSheet(change.id) !== sid) continue;
          const row = idRow(change.id);
          const col = idCol(change.id);
          if (row >= top && row < top + size.rows && col >= left && col < left + size.cols) {
            again.push(blockedId);
            break;
          }
        }
      }
    }
    // Spills written in this round may have moved the end of the used part of the workbook
    for (const id of this._movedWholeReaders(pass)) again.push(id);
    for (const id of this._uninformedDataTables(stale)) again.push(id);
    return again.length ? this._closure(again) : new Set();
  }

  /** The whole-column readers whose extent is no longer the one they were computed with. */
  private _movedWholeReaders(pass: Pass): number[] {
    const moved: number[] = [];
    for (const [id, read] of this._wholeReaders) {
      const now = this._usedExtent(pass, id);
      if (now.rows !== read.rows || now.cols !== read.cols) moved.push(id);
    }
    return moved;
  }

  /** Write the display values of everything computed, and report what changed. */
  private _finishCommit(pass: Pass, primary: EngineSheet = this._active): Set<string> {
    for (const id of pass.touched) {
      const sheet = this._sheetsById.get(idSheet(id));
      const result = pass.memo.get(id);
      if (!sheet || !result) continue;
      const key = cellKey(idRow(id), idCol(id));
      const cell = sheet.data.get(key);
      if (!cell || cell.rawValue !== result.raw) continue;
      const display = this._resultToDisplay(result);
      const spill = this._spills.get(id);
      let changed = false;
      if (cell.displayValue !== display.displayValue || cell.type !== display.type) {
        cell.displayValue = display.displayValue;
        cell.type = display.type;
        changed = true;
      }
      if (!cellArraysEqual(cell.array, display.array)) {
        if (display.array) cell.array = display.array;
        else delete cell.array;
        changed = true;
      }
      if (cell.spill?.rows !== spill?.rows || cell.spill?.cols !== spill?.cols) {
        if (spill) cell.spill = { ...spill };
        else delete cell.spill;
        changed = true;
      }
      if (cell.spilledFrom !== undefined) {
        delete cell.spilledFrom;
        changed = true;
      }
      if (changed) this._markChanged(pass, sheet, key);
    }

    this.changes = new Map();
    for (const [sheet, keys] of pass.changed) this.changes.set(sheet.name, keys);
    return pass.changed.get(primary) ?? new Set();
  }

  private _markChanged(pass: Pass, sheet: EngineSheet, key: string): void {
    let keys = pass.changed.get(sheet);
    if (!keys) pass.changed.set(sheet, (keys = new Set()));
    keys.add(key);
  }

  /**
   * Run `compute`, which evaluates the cell `rootId` (or a standalone
   * expression when null). Cells whose evaluation hits the depth limit are
   * computed on their own first (innermost last), then `compute` is retried.
   */
  private _deferring(rootId: number | null, compute: () => CellResult): CellResult {
    const pass = this._pass!;
    const ownsRoot = rootId !== null && !this._evaluating.has(rootId);
    if (ownsRoot) this._evaluating.add(rootId!);
    try {
      const deferred: number[] = [];
      for (;;) {
        const target = deferred.length > 0 ? deferred[deferred.length - 1] : null;
        try {
          if (target === null) return compute();
          const sheet = this._sheetsById.get(idSheet(target));
          const cell = sheet && this._cellAt(sheet, idRow(target), idCol(target));
          if (sheet && cell?.rawValue.startsWith('=') && !pass.memo.has(target)) {
            this._computeCell(target, sheet, idRow(target), idCol(target), cell.rawValue);
          }
          deferred.pop();
        } catch (e) {
          if (!(e instanceof EvalDepthError)) throw e;
          const cycleStart = deferred.indexOf(e.id);
          if (cycleStart !== -1) {
            // deferred[cycleStart..] form a (long) cycle. Memoize the verdict
            // for its members so later evaluations in this pass don't walk the
            // cycle again (quadratic otherwise), then retry the cells that
            // merely depend on it so they can handle the error (e.g. IFERROR).
            for (const id of deferred.slice(cycleStart)) {
              const sheet = this._sheetsById.get(idSheet(id));
              const raw = (sheet && this._cellAt(sheet, idRow(id), idCol(id)))?.rawValue ?? '';
              this._memoize(id, { raw, error: '#CIRC!' });
            }
            deferred.length = cycleStart;
            continue;
          }
          if (deferred.length >= MAX_DEFERRED_CELLS) {
            return { raw: '', error: '#ERROR!' };
          }
          deferred.push(e.id);
        }
      }
    } finally {
      if (ownsRoot) this._evaluating.delete(rootId!);
    }
  }

  private _memoize(id: number, result: CellResult): void {
    const pass = this._pass!;
    pass.memo.set(id, result);
    if (pass.mode === 'commit') {
      this._setResult(id, result);
      if (result.volatile) this._volatileCells.add(id);
      else this._volatileCells.delete(id);
      pass.touched.add(id);
    }
  }

  /** Evaluate an expression that belongs to no cell. */
  private _computeExpression(rawValue: string, sheet: EngineSheet, row: number, col: number, blanks = false): CellResult {
    try {
      const ast = this._parse(rawValue);
      const value = this._value(ast, { sheet, row, col, scope: null });
      if (blanks && value === undefined) return { raw: rawValue, full: new RangeValue([undefined], 1, 1) };
      const result = this._makeResult(rawValue, value);
      return blanks && value instanceof RangeValue && value.rows * value.cols > 0 && value.values.includes(undefined) ? { raw: rawValue, full: value } : result;
    } catch (e) {
      if (isControlError(e)) throw e;
      return { raw: rawValue, error: toErrorCode(e) };
    }
  }

  /**
   * Evaluate a formula cell and memoize the result. Throws only
   * EvalDepthError; every other failure becomes an error result.
   */
  private _computeCell(id: number, sheet: EngineSheet, row: number, col: number, raw: string): CellResult {
    const pass = this._pass!;
    const commit = pass.mode === 'commit';
    const owns = !this._evaluating.has(id);
    if (owns) this._evaluating.add(id);
    const previousTracking = this._tracking;
    if (commit) {
      this._clearDeps(id);
      this._tracking = id;
      pass.started.set(id, ++pass.seq);
    }
    this._evalDepth++;
    const held = this._live;
    const outerCurrent = this._current;
    this._current = id;
    const outerVolatile = this._usedVolatile;
    this._usedVolatile = false;
    let result: CellResult;
    // Known before evaluating, so a volatile formula that fails is still volatile
    let volatile = false;
    try {
      if (this._timedOut && this._timeoutIsBusy) throw new EvalTimeoutError();
      const ast = this._parse(raw);
      volatile = this._isVolatile(raw, ast);
      result = this._makeResult(raw, this._value(ast, { sheet, row, col, scope: null }));
      if (commit && result.full && this._wholeReaders.has(id) && this._growsWithoutEnd(id, sheet, row, col, ast, result.full, pass)) {
        result = { raw, error: '#SPILL!' };
      }
      if (volatile || this._usedVolatile) result.volatile = true;
      if (commit) this._countBytes(id, result);
    } catch (e) {
      if (e instanceof EvalTimeoutError && this._timeoutIsBusy) {
        // Out of time: shown as busy, and tried again by the next recalculation
        result = { raw, error: '#BUSY!', volatile: true };
        this._busyCells.add(id);
        // Spilling before this pass, or already in it (the cell's metadata is written at its end)
        if (sheet.data.get(cellKey(row, col))?.spill || this._spills.has(id)) this._busySpilling.add(id);
      } else {
        if (isControlError(e)) throw e;
        // Preserve specific error codes (#DIV/0!, #NAME?, #CIRC!)
        result = { raw, error: toErrorCode(e) };
        if (volatile || this._usedVolatile) result.volatile = true;
      }
    } finally {
      this._usedVolatile = outerVolatile;
      this._current = outerCurrent;
      this._evalDepth--;
      this._live = held;
      this._tracking = previousTracking;
      if (owns) this._evaluating.delete(id);
    }
    if (commit) {
      // Out of the reach of any limit: what is computed is written as a whole
      this._write(() => this._materialize(id, sheet, row, col, result, pass));
    } else if (result.full) {
      // Nothing is written in this pass, but the result is what the sheet would show
      if (this._spillBlocked(id, sheet, row, col, result.full)) {
        result = { raw, error: '#SPILL!', volatile: result.volatile };
      } else {
        pass.pureSpills.push({ anchor: id, rows: result.full.rows, cols: result.full.cols });
      }
    }
    if (!commit && this._maxBytes < Infinity) {
      pass.resultBytes += FORMULA + raw.length + resultBytes(result);
      this._room(0);
    }
    this._memoize(id, result);
    return result;
  }

  /** Count what a formula and its result take in place of the last one, before the result is written anywhere. */
  private _countBytes(id: number, result: CellResult): void {
    if (this._maxBytes === Infinity) return;
    const read = this._precedents.get(id);
    const bytes = FORMULA + result.raw.length + resultBytes(result) + EDGE * (read ? read.cells.size + 4 * read.nodes.size : 0);
    this._bytesTotal += bytes - (this._bytes.get(id) ?? 0);
    this._bytes.set(id, bytes);
    this._room(0);
  }

  /** The result of the formula cell `id`, computing it if this pass has not yet. */
  private _pull(id: number, sheet: EngineSheet, row: number, col: number, raw: string): CellResult {
    const pass = this._pass!;
    const memoized = pass.memo.get(id);
    if (memoized) return memoized;
    if (this._evaluating.has(id)) throw new Error('#CIRC!');
    if (pass.overlay) {
      const unaffected = this._unaffectedResult(pass.overlay, id, sheet, row, col, raw);
      if (unaffected) return unaffected;
    } else if ((pass.committed || pass.mode === 'commit') && !pass.stale?.has(id)) {
      const cached = this._results.get(id);
      // Filter changes and display reads keep the last committed volatile inputs.
      if (cached && cached.raw === raw && (pass.committed || !cached.volatile)) {
        pass.memo.set(id, cached);
        return cached;
      }
    }
    if (this._evalDepth >= MAX_EVAL_DEPTH) throw new EvalDepthError(id);
    return this._computeCell(id, sheet, row, col, raw);
  }

  private _parse(raw: string): Node {
    let ast = this._asts.get(raw);
    if (ast === undefined) {
      try {
        ast = parseFormula(raw.substring(1));
      } catch (e) {
        ast = e instanceof Error ? e : new Error('#ERROR!');
      }
      if (this._asts.size >= AST_CACHE_LIMIT || this._astChars > AST_CACHE_CHARS) {
        this._asts.clear();
        this._astChars = 0;
      }
      this._asts.set(raw, ast);
      this._astChars += raw.length;
    }
    if (ast instanceof Error) throw ast;
    return ast;
  }

  private _volatility: Map<string, boolean> = new Map();
  /** Set while a cell is evaluated, when a defined name it uses is volatile */
  private _usedVolatile = false;

  private _isVolatile(raw: string, ast: Node): boolean {
    let v = this._volatility.get(raw);
    if (v === undefined) {
      v = callsAny(ast, this._volatileNames);
      if (this._volatility.size >= AST_CACHE_LIMIT) this._volatility.clear();
      this._volatility.set(raw, v);
    }
    return v;
  }

  /** Turn the value of a formula into the cell's result: its own value, plus the array to spill. */
  private _makeResult(raw: string, value: unknown): CellResult {
    if (value instanceof LambdaValue) return { raw, error: functionError(value, '#CALC!') };
    if (value instanceof RangeValue) {
      if (value.rows * value.cols === 0) return { raw, error: '#CALC!' };
      if (value.values.some((v) => v instanceof LambdaValue)) {
        const shown = value.values.map((v) => (v instanceof LambdaValue ? functionError(v, '#CALC!') : v));
        return this._makeResult(raw, new RangeValue(shown, value.rows, value.cols));
      }
      const first = value.values[0];
      if (value.rows * value.cols === 1) {
        // A 1×1 array is its element; an element that is an array stays in the cell
        if (first instanceof RangeValue) this._noteArrays();
        return isErrorCode(first) ? { raw, error: first } : { raw, value: first ?? 0 };
      }
      // A blank in a result is 0, for the cell that shows it and for whatever reads that cell
      const full = value.values.includes(undefined)
        ? new RangeValue(value.values.map((v) => v ?? 0), value.rows, value.cols)
        : value;
      const top = full.values[0];
      return isErrorCode(top) ? { raw, error: top, full } : { raw, value: top, full };
    }
    if (isErrorCode(value)) return { raw, error: value };
    return { raw, value: value ?? 0 };
  }

  // ─── Spilling ───────────────────────────────────────

  /**
   * Make the sheet show what the formula in `id` spills: write the spilled
   * values into the cells of its range, and clear the cells it no longer covers.
   * A spill that doesn't fit turns the result into #SPILL!.
   */
  private _materialize(id: number, sheet: EngineSheet, row: number, col: number, result: CellResult, pass: Pass): void {
    const previous = this._spills.get(id);
    let full = result.full;

    if (full) {
      if (this._spillBlocked(id, sheet, row, col, full)) {
        this._blocked.set(id, { rows: full.rows, cols: full.cols });
        result.error = '#SPILL!';
        result.value = undefined;
        result.full = undefined;
        full = undefined;
      } else {
        this._blocked.delete(id);
      }
    } else {
      this._blocked.delete(id);
    }

    if (!full && !previous) return;
    const anchorKey = cellKey(row, col);

    // Leave the cells the spill no longer covers
    if (previous) {
      for (let r = 0; r < previous.rows; r++) {
        for (let c = 0; c < previous.cols; c++) {
          if (r === 0 && c === 0) continue;
          if (full && r < full.rows && c < full.cols) continue;
          const ghost = cellId(sheet, row + r, col + c);
          if (this._ghosts.get(ghost) !== id) continue;
          this._ghosts.delete(ghost);
          const key = cellKey(row + r, col + c);
          const cell = sheet.data.get(key);
          if (cell) this._releaseGhostCell(sheet, key, cell, pass);
          pass.shapeChanges.push({ id: ghost, seq: ++pass.seq, released: true });
        }
      }
    }

    // How far the spills reach is worked out again when asked for
    this._reach = null;
    const maxRows = Math.max(previous?.rows ?? 0, full?.rows ?? 0);
    const maxCols = Math.max(previous?.cols ?? 0, full?.cols ?? 0);
    if (!full) {
      this._spills.delete(id);
      this._invalidateRanges(pass, sheet.id, row, col, row + maxRows - 1, col + maxCols - 1);
      return;
    }

    for (let r = 0; r < full.rows; r++) {
      for (let c = 0; c < full.cols; c++) {
        if (r === 0 && c === 0) continue;
        const ghost = cellId(sheet, row + r, col + c);
        const key = cellKey(row + r, col + c);
        if (this._ghosts.get(ghost) !== id) {
          this._ghosts.set(ghost, id);
          pass.claimed.set(ghost, id);
          pass.spillEnd = Math.max(pass.spillEnd, row + r + 1);
          pass.shapeChanges.push({ id: ghost, seq: ++pass.seq });
        }
        const display = this._toDisplay(full.get(r, c));
        const cell = sheet.data.get(key);
        if (!cell) {
          const created: CellData = {
            rawValue: '',
            displayValue: display.displayValue,
            type: display.type,
            spilledFrom: anchorKey,
          };
          if (display.array) created.array = display.array;
          sheet.data.set(key, created);
          this._markChanged(pass, sheet, key);
        } else if (
          cell.spilledFrom !== anchorKey ||
          cell.displayValue !== display.displayValue ||
          cell.type !== display.type ||
          !cellArraysEqual(cell.array, display.array)
        ) {
          cell.spilledFrom = anchorKey;
          cell.displayValue = display.displayValue;
          cell.type = display.type;
          if (display.array) cell.array = display.array;
          else delete cell.array;
          this._markChanged(pass, sheet, key);
        }
      }
    }
    this._spills.set(id, { rows: full.rows, cols: full.cols });
    this._invalidateRanges(pass, sheet.id, row, col, row + maxRows - 1, col + maxCols - 1);
  }

  private _dropRanges(pass: Pass): void {
    pass.ranges.clear();
    pass.heads.clear();
    pass.rangeValues = 0;
    pass.bytes = 0;
  }

  /** Drop cached ranges on `sheetId` that overlap `[top..bottom, left..right]`. */
  private _invalidateRanges(pass: Pass, sheetId: number, top: number, left: number, bottom: number, right: number): void {
    const map = pass.ranges.get(sheetId);
    if (!map || map.size === 0) return;
    this._count(map.size);
    for (const [key, entry] of map) {
      if (entry.top <= bottom && entry.bottom >= top && entry.left <= right && entry.right >= left) {
        map.delete(key);
      }
    }
  }

  /**
   * Whether the spill of a formula that reads a whole column or row can
   * never settle: the spill moves the end of what the formula reads, so each
   * recomputation makes it larger (`=A:A*2` below row 1).
   *
   * A spill that has grown a few times in this pass is put to the test: the
   * formula is evaluated reading its whole columns and rows in full. If even
   * that result fits on the sheet, the growth has an end (`=TAKE(A:A, 10)`,
   * or a formula that merely follows another one's growth) and is left to
   * settle. If it doesn't fit, nothing will.
   */
  private _growsWithoutEnd(
    id: number,
    sheet: EngineSheet,
    row: number,
    col: number,
    ast: Node,
    full: RangeValue,
    pass: Pass
  ): boolean {
    if (pass.selfFeeding.has(id)) return true;
    if (pass.bounded.has(id)) return false;
    const shown = this._spills.get(id);
    if (!shown || (full.rows <= shown.rows && full.cols <= shown.cols)) return false;
    const growths = (pass.growths.get(id) ?? 0) + 1;
    pass.growths.set(id, growths);
    if (growths < MAX_SPILL_GROWTHS) return false;

    let fits = true;
    const outer = pass.untrimmed;
    pass.untrimmed = id;
    try {
      const largest = this._value(ast, { sheet, row, col, scope: null });
      if (largest instanceof RangeValue) {
        fits = row + largest.rows <= sheet.rows && col + largest.cols <= sheet.cols;
      }
    } catch (e) {
      if (isControlError(e)) throw e;
      // Read in full, what it reads is larger than any array: it does not fit
      if (e instanceof RangeTooLargeError) fits = false;
    } finally {
      pass.untrimmed = outer;
    }
    (fits ? pass.bounded : pass.selfFeeding).add(id);
    return !fits;
  }

  /** Whether an array can't spill from a cell: it would leave the sheet, or a value or another spill is in the way. */
  private _spillBlocked(id: number, sheet: EngineSheet, row: number, col: number, full: RangeValue): boolean {
    if (row + full.rows > sheet.rows || col + full.cols > sheet.cols) return true;
    if (full.rows * full.cols > MAX_SPILL_CELLS) return true;
    const end = { row: row + full.rows - 1, col: col + full.cols - 1 };
    const overlay = this._pass?.overlay;
    if (overlay?.known) {
      // Of two that are new, the one computed first has the place
      for (const other of this._pass!.pureSpills) {
        if (other.anchor === id || idSheet(other.anchor) !== sheet.id) continue;
        const [r, c] = [idRow(other.anchor), idCol(other.anchor)];
        if (r <= end.row && r + other.rows > row && c <= end.col && c + other.cols > col) return true;
      }
    }
    // As in Excel, nothing spills into, or inside, a table
    if (this._tables.size > 0 && this._tables.overlaps(sheet.id, { start: { row, col }, end })) return true;
    // ... nor into, or out of, merged cells
    const merges = this._merges.get(sheet.id);
    if (merges && merges.index.anyIn({ start: { row, col }, end }) >= 0) return true;
    for (let r = 0; r < full.rows; r++) {
      for (let c = 0; c < full.cols; c++) {
        if (r === 0 && c === 0) continue;
        const owner = this._spillOwner(cellId(sheet, row + r, col + c));
        if (owner !== undefined && owner !== id) return true;
        const cell = this._cellAt(sheet, row + r, col + c);
        if (cell && cell.rawValue !== '') return true;
      }
    }
    return false;
  }

  /** Stop a cell from showing a spilled value: empty it, or remove it when it holds nothing else. */
  private _releaseGhostCell(sheet: EngineSheet, key: string, cell: CellData, pass: Pass): void {
    delete cell.spilledFrom;
    if (cell.rawValue !== '') return;
    delete cell.array;
    delete cell.spill;
    if (keepsEmptyCell(cell)) {
      cell.displayValue = '';
      cell.type = 'text';
    } else {
      sheet.data.delete(key);
    }
    this._markChanged(pass, sheet, key);
  }

  /** A value written over a formula in place no longer spills or holds an array. */
  private _releaseAnchor(sheet: EngineSheet, key: string, cell: CellData, pass: Pass): void {
    delete cell.spill;
    delete cell.array;
    this._markChanged(pass, sheet, key);
  }

  // ─── What-if evaluation ─────────────────────────────

  /** @param table - The cell of the TABLE formula it is for (-1 when it is in none), or null */
  private _newOverlay(table: number | null): Overlay<Pass> {
    const pass = this._pass!;
    const outer = pass.overlay;
    const commit = pass.mode === 'commit';
    return new Overlay(
      outer ? outer.base : commit ? pass : null,
      outer ? outer.baseEvaluating : this._evaluating,
      new Set(this._evaluating),
      outer ? outer.known : commit || pass.committed,
      table
    );
  }

  /**
   * The values of cells with others replaced, errors as their codes. Every
   * call of one overlay replaces the same cells.
   */
  private _valuesOver(
    overlay: Overlay<Pass>,
    replacements: readonly Replacement[],
    targets: ReadonlyArray<{ sheet: EngineSheet; row: number; col: number }>
  ): unknown[] {
    return this._readOver(overlay, replacements, () => targets.map(({ sheet, row, col }) => this._valueAt(sheet, row, col)));
  }

  /** What `read` gives with cells replaced. It is called again when it reached cells whose spills weren't known. */
  private _readOver<T>(overlay: Overlay<Pass>, replacements: readonly Replacement[], read: () => T): T {
    const outer = this._pass!;
    this._waiting.push(outer);
    try {
      return this._readAgain(outer, overlay, replacements, read);
    } finally {
      this._waiting.pop();
    }
  }

  private _readAgain<T>(outer: Pass, overlay: Overlay<Pass>, replacements: readonly Replacement[], read: () => T): T {
    const evaluating = this._evaluating;
    // Within another what-if evaluation (a data table that a goal seek goes through), on top of that
    const replaced = new Map(outer.overlay?.replaced);
    for (const r of replacements) replaced.set(cellId(r.sheet, r.row, r.col), r);
    overlay.replace(replaced);
    for (let round = 1; ; round++) {
      const pass = newPass('pure', false, overlay);
      for (const [id, { cell, value }] of replaced) {
        if (value === undefined) continue;
        if (value instanceof RangeValue) this._noteArrays();
        pass.memo.set(id, isErrorCode(value) ? { raw: cell.rawValue, error: value } : { raw: cell.rawValue, value });
      }
      this._pass = pass;
      this._evaluating = overlay.evaluating;
      try {
        const settled = !overlay.known || this._settleSpills(overlay) || round >= MAX_OVERLAY_ROUNDS;
        if (!settled) continue;
        const { reach } = overlay;
        const values = read();
        // Cells computed on the way (in the recalculation) can be affected too, and spill
        if (!overlay.known || this._reachOf(overlay) === reach || round >= MAX_OVERLAY_ROUNDS) return values;
      } finally {
        this._pass = outer;
        this._evaluating = evaluating;
      }
    }
  }

  /** A cell's value, an error as its code. Reference chains of any length are followed. */
  private _valueAt(sheet: EngineSheet, row: number, col: number): unknown {
    let value: unknown;
    const { error } = this._deferring(null, () => {
      try {
        value = this._readCell(sheet, row, col);
        return { raw: '' };
      } catch (e) {
        if (isControlError(e)) throw e;
        return { raw: '', error: toErrorCode(e) };
      }
    });
    return error ?? value;
  }

  /** Do something in the recalculation a what-if evaluation is part of, with the cells as they are. */
  private _inBase<T>(overlay: Overlay<Pass>, fn: (base: Pass) => T): T {
    const { _pass: pass, _evaluating: evaluating } = this;
    this._waiting.push(pass!);
    this._pass = overlay.base;
    this._evaluating = overlay.baseEvaluating;
    try {
      return fn(overlay.base!);
    } finally {
      this._waiting.pop();
      this._pass = pass;
      this._evaluating = evaluating;
    }
  }

  /** The result of a formula cell that the replaced cells don't change; null for one they may change. */
  private _unaffectedResult(overlay: Overlay<Pass>, id: number, sheet: EngineSheet, row: number, col: number, raw: string): CellResult | null {
    if (!overlay.known || this._reachOf(overlay).affected.has(id)) return null;
    const { base } = overlay;
    if (!base) {
      const cached = this._results.get(id);
      return cached?.raw === raw ? cached : null;
    }
    const result = base.memo.get(id) ?? this._inBase(overlay, () => this._deferring(null, () => this._pull(id, sheet, row, col, raw)));
    // What it depends on may only be known now that it was computed
    return this._reachOf(overlay).affected.has(id) ? null : result;
  }

  /** What the replaced cells can change, by the dependencies known now. */
  private _reachOf(overlay: Overlay<Pass>): Reach {
    if (overlay.reach?.version === this._version) return overlay.reach;
    const ids = [...overlay.replaced.keys()];
    const formulas = [...overlay.replaced.values()].flatMap(({ cell, value }) => (value === undefined && cell.rawValue.startsWith('=') ? [cell.rawValue] : []));
    const key = JSON.stringify([overlay.table, ids, formulas]);
    if (this._lastReach?.key !== key || this._lastReach.reach.version !== this._version) {
      const roots = [...ids];
      for (const id of ids) {
        // A value in a spill's way, or one no longer in the way
        const owner = this._ghosts.get(id);
        if (owner !== undefined) roots.push(owner);
      }
      for (const id of this._blocked.keys()) roots.push(id);
      const reach: Reach = { version: this._version, affected: new Set(), spillers: [], ranges: new Map(), bytes: 0 };
      this._extendReach(overlay, reach, roots);
      this._lastReach = { key, reach };
    }
    const { reach } = this._lastReach;
    if (overlay.also.some((id) => !reach.affected.has(id))) this._extendReach(overlay, reach, overlay.also);
    overlay.reach = reach;
    return reach;
  }

  private _extendReach(overlay: Overlay<Pass>, reach: Reach, roots: number[]): void {
    const { affected } = reach;
    for (const id of this._closure(roots)) affected.add(id);
    for (const [anchor, size] of this._spills) {
      if (affected.has(anchor)) for (const id of spilledIds(anchor, size)) affected.add(id);
    }
    dropTemplates(reach);
    reach.spillers = this._spillersOf(overlay, affected);
  }

  /** The formulas among affected cells whose spill may change its size: those already spilling first, as in a recalculation. */
  private _spillersOf(overlay: Overlay<Pass>, affected: ReadonlySet<number>): number[] {
    const { table, replaced } = overlay;
    // What depends on the data table can't be read by its formulas (that is circular)
    const downstream = table !== null && table >= 0 ? this._closure([table]) : null;
    const formulas: Array<{ id: number; ast: Node; shape: FormulaShape }> = [];
    let arrays = this._holdsArrays;
    for (const id of affected) {
      const sheet = this._sheetsById.get(idSheet(id));
      if (!sheet || downstream?.has(id)) continue;
      const [row, col] = [idRow(id), idCol(id)];
      const given = replaced.get(id);
      const raw = (given ? given.cell : sheet.data.get(cellKey(row, col)))?.rawValue ?? '';
      const shape = raw.length > 1 && raw.startsWith('=') ? this._formulaShape(raw) : null;
      if (!shape) continue;
      const ast = this._parse(raw);
      if (ast.t === 'call' && ast.name === 'TABLE' && (table !== null || this._keepsSize(id, ast.args.length, affected, replaced))) continue;
      arrays ||= shape.nested;
      formulas.push({ id, ast, shape });
    }
    const found = formulas.filter(({ shape }) => arrays || shape.array).map(({ id }) => id);
    return [...found.filter((id) => this._spills.has(id)), ...found.filter((id) => !this._spills.has(id))];
  }

  /** Whether a data table stays as large as it is: none of the cells its size comes from is affected. */
  private _keepsSize(id: number, args: number, affected: ReadonlySet<number>, replaced: ReadonlyMap<number, Replacement>): boolean {
    const size = this._spills.get(id);
    if (!size || args > 2) return false;
    for (let c = 0; c <= size.cols; c++) if (affected.has(id - MAX_COLS + c)) return false;
    for (let r = 0; r <= size.rows; r++) if (affected.has(id - 1 + r * MAX_COLS)) return false;
    // Nor is it blocked by a value put into it
    return ![...replaced.keys()].some((key) => this._ghosts.get(key) === id);
  }

  /** What the text of a formula says about the size of its result; null when it isn't one. */
  private _formulaShape(raw: string): FormulaShape | null {
    let shape = this._shapes.get(raw);
    if (!shape) {
      let ast: Node;
      try {
        ast = this._parse(raw);
      } catch {
        return null;
      }
      shape = formulaShape(ast, this._shapeSources);
      if (this._shapes.size >= SHAPE_CACHE_LIMIT) this._shapes.clear();
      this._shapes.set(raw, shape);
    }
    return shape;
  }

  private readonly _shapeSources: ShapeSources = {
    isCustom: (fn) => this._functions.get(fn)?.custom === true || !this._functions.has(fn),
    isAggregate: (fn) => this._functions.get(fn)?.agg !== undefined,
    lifts: (fn, i) => {
      const { kinds, repeat } = this._functions.get(fn)!;
      const kind = i < kinds.length ? kinds[i] : repeat[(i - kinds.length) % repeat.length];
      return kind === 'n' || kind === 't' || kind === 'v';
    },
    name: (name) => {
      const def = this._names.get(foldCase(name));
      try {
        return def ? this._parse(def.formula) : null;
      } catch {
        return null;
      }
    },
  };

  /**
   * Compute the affected formulas that may spill, to know which cells they
   * spill over now. Returns whether that is what the overlay goes by; if not
   * it is told, and the evaluation has to start again.
   */
  private _settleSpills(overlay: Overlay<Pass>): boolean {
    const pass = this._pass!;
    const reach = this._reachOf(overlay);
    if (this._wholeReaders.size > 0) {
      const moved = this._movedWholeReaders(pass).filter((id) => !reach.affected.has(id));
      if (moved.length > 0) {
        this._alsoAffected(overlay, reach, moved);
        return false;
      }
    }
    const sizes = new Map<number, Size | null>();
    const changed: number[] = [];
    for (const id of reach.spillers) {
      if (this._evaluating.has(id)) continue;
      const sheet = this._sheetsById.get(idSheet(id))!;
      const [row, col] = [idRow(id), idCol(id)];
      this._trackCell(id);
      const raw = this._cellAt(sheet, row, col)?.rawValue ?? '';
      const full = raw.startsWith('=') ? this._deferring(null, () => this._pull(id, sheet, row, col, raw)).full : undefined;
      const size = full ? { rows: full.rows, cols: full.cols } : null;
      const before = overlay.sizes.has(id) ? overlay.sizes.get(id)! : (this._spills.get(id) ?? null);
      sizes.set(id, size);
      if (sameSize(size, before)) continue;
      const [now, then] = [size, before].map((s) => new Set(s ? spilledIds(id, s) : []));
      for (const cell of now) if (!then.has(cell)) changed.push(cell);
      for (const cell of then) if (!now.has(cell)) changed.push(cell);
    }
    if (changed.length === 0) return this._reachOf(overlay) === reach;
    overlay.setSizes(sizes);
    this._alsoAffected(overlay, this._reachOf(overlay), changed);
    return false;
  }

  private _alsoAffected(overlay: Overlay<Pass>, reach: Reach, ids: number[]): void {
    for (const id of ids) overlay.also.push(id);
    if (ids.some((id) => !reach.affected.has(id))) this._extendReach(overlay, reach, ids);
  }

  /**
   * Data tables that did not know, when they were computed, of a formula that
   * may spill into what they read when their inputs change: nothing they read
   * says so, since it doesn't spill there now.
   */
  private _uninformedDataTables(computed: ReadonlySet<number>): number[] {
    if (this._dataTables.size === 0) return [];
    let arrays = false;
    for (const id of computed) {
      const raw = this._sheetsById.get(idSheet(id))?.data.get(cellKey(idRow(id), idCol(id)))?.rawValue ?? '';
      if (this._dataTables.has(id) || !raw.startsWith('=')) continue;
      arrays = this._holdsArrays || this._formulaShape(raw)?.array === true;
      if (arrays) break;
    }
    if (!arrays) return [];
    return [...this._dataTables].flatMap(([id, { inputs, spillers }]) => {
      const overlay = new Overlay<Pass>(null, new Set(), new Set(), true, id);
      overlay.replace(new Map(inputs.map((input) => [input, replacement({ sheet: this._sheetsById.get(idSheet(input))!, row: idRow(input), col: idCol(input) }, 0)])));
      return this._reachOf(overlay).spillers.every((s) => spillers.has(s)) ? [] : [id];
    });
  }

  /**
   * TABLE(row_input, col_input, [rows], [cols]): Excel's data table, written in
   * its first result cell. The cells above are put into `row_input` and the
   * cells to the left into `col_input`, one of each per result; the formula
   * is in the corner. With one input left out, the formulas are where its
   * values would be: `TABLE(, B3)` has values to the left and formulas above.
   * It goes as far as those cells are filled, or as many rows and columns as given.
   */
  private _dataTable(args: Array<Node | null>, ctx: EvalCtx): RangeValue {
    if (args.length < 2 || args.length > 4 || (!args[0] && !args[1])) throw new Error('#VALUE!');
    if (this._pass!.overlay && this._pass!.overlay.table !== null) throw new Error('#CALC!');
    const { sheet, row, col } = ctx;
    if (row === 0 || col === 0) throw new Error('#REF!');
    const [rowInput, colInput] = [args[0], args[1]].map((node) => {
      if (!node) return null;
      const ref = this._eval(node, ctx);
      if (!(ref instanceof RefValue) || ref.rows !== 1 || ref.cols !== 1 || ref.sheet !== sheet) throw new Error('#REF!');
      return { sheet, row: ref.top, col: ref.left };
    });
    const value = (r: number, c: number): unknown => {
      try {
        return this._readCell(sheet, r, c);
      } catch (e) {
        if (isControlError(e)) throw e;
        return toErrorCode(e);
      }
    };
    /** The cells of an axis: as many as given, or those up to the first blank one (which is read, so filling it lengthens the table). */
    const axis = (count: Node | null | undefined, room: number, at: (i: number) => unknown): unknown[] => {
      const values: unknown[] = [];
      if (count) {
        const n = this._value(count, ctx);
        const length = n instanceof RangeValue ? 0 : Math.trunc(toNumber(n));
        if (length < 1) throw new Error('#VALUE!');
        if (length > room) throw new Error('#REF!');
        for (let i = 0; i < length; i++) {
          this._checkDeadline();
          values.push(at(i));
        }
        return values;
      }
      for (let i = 0; i < room; i++) {
        this._checkDeadline();
        const v = at(i);
        if (v === undefined) break;
        values.push(v);
      }
      if (values.length === 0) throw new Error('#REF!');
      return values;
    };
    const left = axis(args[2], sheet.rows - row, (i) => value(row + i, col - 1));
    const above = axis(args[3], sheet.cols - col, (i) => value(row - 1, col + i));
    const [rows, cols] = [left.length, above.length];
    if (rows * cols > MAX_SPILL_CELLS) throw new Error('#SPILL!');

    // Read as it is, a formula makes known what it depends on
    if (rowInput && colInput) value(row - 1, col - 1);
    const overlay = this._newOverlay(this._current ?? -1);
    const values: unknown[] = new Array(rows * cols);
    if (rowInput && colInput) {
      const corner = [{ sheet, row: row - 1, col: col - 1 }];
      for (let r = 0; r < rows; r++) {
        const byRow = replacement(colInput, left[r]);
        for (let c = 0; c < cols; c++) {
          this._checkDeadline();
          [values[r * cols + c]] = this._valuesOver(overlay, [replacement(rowInput, above[c]), byRow], corner);
        }
      }
    } else if (colInput) {
      const formulas = above.map((_, c) => ({ sheet, row: row - 1, col: col + c }));
      for (let r = 0; r < rows; r++) {
        this._valuesOver(overlay, [replacement(colInput, left[r])], formulas).forEach((v, c) => (values[r * cols + c] = v));
      }
    } else {
      const formulas = left.map((_, r) => ({ sheet, row: row + r, col: col - 1 }));
      for (let c = 0; c < cols; c++) {
        this._valuesOver(overlay, [replacement(rowInput!, above[c])], formulas).forEach((v, r) => (values[r * cols + c] = v));
      }
    }
    if (overlay.base && this._tracking !== null) {
      this._dataTables.set(this._tracking, { inputs: [...overlay.replaced.keys()], spillers: new Set(this._reachOf(overlay).spillers) });
    }
    return new RangeValue(values, rows, cols);
  }

  // ─── Dependency Tracking ─────────────────────────────

  private _clearDeps(id: number): void {
    this._wholeReaders.delete(id);
    this._filterReaders.delete(id);
    this._tableReaders.delete(id);
    this._dataTables.delete(id);
    const prec = this._precedents.get(id);
    if (!prec) return;
    for (const dep of prec.cells) {
      const set = this._cellDependents.get(dep);
      if (set) {
        set.delete(id);
        if (set.size === 0) {
          this._cellDependents.delete(dep);
          const sid = idSheet(dep);
          const targets = this._sheetCellDepTargets.get(sid);
          if (targets) {
            targets.delete(dep);
            if (targets.size === 0) this._sheetCellDepTargets.delete(sid);
          }
        }
      }
    }
    for (const node of prec.nodes) {
      node.dependents.delete(id);
      if (node.dependents.size === 0) this._rangeNodes.get(node.sheet.id)?.delete(node);
    }
    this._precedents.delete(id);
  }

  private _precedentsOf(id: number): Precedents {
    let prec = this._precedents.get(id);
    if (!prec) this._precedents.set(id, (prec = { cells: new Set(), nodes: new Set() }));
    return prec;
  }

  private _trackCell(id: number): void {
    const tracking = this._tracking;
    if (tracking === null) return;
    const prec = this._precedentsOf(tracking);
    if (prec.cells.has(id)) return;
    prec.cells.add(id);
    let rev = this._cellDependents.get(id);
    if (!rev) {
      this._cellDependents.set(id, (rev = new Set()));
      const sid = idSheet(id);
      let targets = this._sheetCellDepTargets.get(sid);
      if (!targets) this._sheetCellDepTargets.set(sid, (targets = new Set()));
      targets.add(id);
    }
    rev.add(tracking);
  }

  private _trackRange(sheet: EngineSheet, top: number, left: number, bottom: number, right: number): void {
    const tracking = this._tracking;
    if (tracking === null) return;
    if ((bottom - top + 1) * (right - left + 1) <= SMALL_RANGE) {
      for (let r = top; r <= bottom; r++) {
        for (let c = left; c <= right; c++) this._trackCell(cellId(sheet, r, c));
      }
      return;
    }
    const key = `${top}:${left}:${bottom}:${right}`;
    let index = this._rangeNodes.get(sheet.id);
    if (!index) this._rangeNodes.set(sheet.id, (index = new RangeNodeIndex()));
    let node = index.get(key);
    if (!node) {
      node = { key, sheet, top, left, bottom, right, dependents: new Set() };
      index.add(node);
    }
    node.dependents.add(tracking);
    this._precedentsOf(tracking).nodes.add(node);
  }

  /** Visit the formula cells that read cell `id` directly. */
  private _eachDependent(id: number, visit: (dep: number) => void): void {
    const direct = this._cellDependents.get(id);
    if (direct) for (const dep of direct) visit(dep);
    const index = this._rangeNodes.get(idSheet(id));
    if (index && index.size > 0) {
      index.forPoint(idRow(id), idCol(id), visit);
    }
  }

  /** The given cells plus everything that depends on them, directly or not (including through spilled values). */
  private _closure(roots: number[]): Set<number> {
    const seen = new Set<number>(roots);
    const queue = [...roots];
    const visit = (dep: number) => {
      if (!seen.has(dep)) {
        seen.add(dep);
        queue.push(dep);
      }
    };
    // Walk with an index: queue.shift() is O(n), quadratic for large batches
    for (let head = 0; head < queue.length; head++) {
      const id = queue[head];
      this._eachDependent(id, visit);
      // Whatever reads a cell this one spills into depends on it too
      const spill = this._spills.get(id);
      if (spill) {
        const sid = idSheet(id);
        const row = idRow(id);
        const col = idCol(id);
        const base = id - col;
        for (let r = 0; r < spill.rows; r++) {
          for (let c = 0; c < spill.cols; c++) {
            if (r === 0 && c === 0) continue;
            const direct = this._cellDependents.get(base + r * MAX_COLS + col + c);
            if (direct) for (const dep of direct) visit(dep);
          }
        }
        const index = this._rangeNodes.get(sid);
        if (index && index.size > 0) {
          index.forRect(row, col, row + spill.rows - 1, col + spill.cols - 1, visit);
        }
      }
    }
    return seen;
  }

  // ─── Value Coercion ──────────────────────────────────

  private coerceValue(val: string): EvalResult {
    if (ERROR_CODES.has(val)) {
      return { displayValue: val, type: 'error' };
    }

    const upper = val.toUpperCase();
    if (upper === 'TRUE' || upper === 'FALSE') {
      return { displayValue: upper, type: 'boolean' };
    }

    const num = Number(val);
    if (val.trim() !== '' && !isNaN(num)) {
      const clean = Number.isFinite(num) ? parseFloat(num.toPrecision(15)) : num;
      return { displayValue: String(clean), type: 'number' };
    }

    return { displayValue: val, type: 'text' };
  }

  private _resultToDisplay(result: CellResult): EvalResult {
    if (result.error !== undefined) return { displayValue: result.error, type: 'error' };
    return this._toDisplay(result.value);
  }

  /**
   * Convert a value to its display string and type based on its JS type, so
   * text results like "007" or TEXT() output stay text.
   */
  private _toDisplay(value: unknown): EvalResult {
    if (typeof value === 'number') {
      if (isNaN(value)) return { displayValue: '#VALUE!', type: 'error' };
      if (!Number.isFinite(value)) return { displayValue: '#NUM!', type: 'error' };
      return { displayValue: numberToText(value), type: 'number' };
    }
    if (typeof value === 'boolean') {
      return { displayValue: value ? 'TRUE' : 'FALSE', type: 'boolean' };
    }
    if (typeof value === 'string') {
      return isErrorCode(value) ? { displayValue: value, type: 'error' } : { displayValue: value, type: 'text' };
    }
    if (value instanceof RangeValue) {
      this._noteArrays();
      return { displayValue: arrayToText(value), type: 'text', array: toCellArray(value) };
    }
    if (value === undefined || value === null) {
      return { displayValue: '0', type: 'number' };
    }
    if (value instanceof RefValue || value instanceof LambdaValue) {
      return { displayValue: '#VALUE!', type: 'error' };
    }
    return this.coerceValue(String(value));
  }

  // ─── Reading cells ──────────────────────────────────

  /** A cell as formulas read it: the stored one, or what a what-if evaluation has in its place. */
  private _cellAt(sheet: EngineSheet, row: number, col: number): Pick<CellData, 'rawValue'> | undefined {
    const overlay = this._pass?.overlay;
    const replaced = overlay && overlay.replaced.get(cellId(sheet, row, col));
    return replaced ? replaced.cell : sheet.data.get(cellKey(row, col));
  }

  /** The formula cell that spills over a cell. */
  private _spillOwner(id: number): number | undefined {
    const shown = this._ghosts.get(id);
    const overlay = this._pass?.overlay;
    return overlay ? overlay.ownerOf(id, shown) : shown;
  }

  /**
   * The value of one cell: a scalar, an array kept in the cell, or undefined
   * when it is blank. Throws the cell's error.
   */
  private _readCell(sheet: EngineSheet, row: number, col: number): unknown {
    const id = cellId(sheet, row, col);
    this._trackCell(id);
    // Circular reference detection
    if (this._evaluating.has(id)) throw new Error('#CIRC!');

    const raw = this._cellAt(sheet, row, col)?.rawValue ?? '';
    if (raw === '') return this._readGhost(id, row, col);
    if (raw.charCodeAt(0) === 61 /* = */) {
      const result = this._pull(id, sheet, row, col, raw);
      if (result.error !== undefined) throw new Error(result.error);
      return result.value;
    }
    const value = literalValue(raw);
    if (isErrorCode(value)) throw new Error(value);
    return value;
  }

  /** The cell whose formula spills over a cell now, or the cell itself. */
  private _spillAnchor(id: number): number {
    const spill = !this._pass?.overlay?.known && this._pass?.pureSpills.find(
      ({ anchor, rows, cols }) => idSheet(anchor) === idSheet(id) && idRow(id) >= idRow(anchor) && idRow(id) < idRow(anchor) + rows && idCol(id) >= idCol(anchor) && idCol(id) < idCol(anchor) + cols
    );
    return (spill ? spill.anchor : this._spillOwner(id)) ?? id;
  }

  /** The value an empty cell shows because another cell's formula spills into it. */
  private _readGhost(id: number, row: number, col: number, skip = 0): unknown {
    const pass = this._pass;
    // With an overlay that knows its spills, those are in `_spillOwner()`
    if (pass && pass.pureSpills.length > 0 && !pass.overlay?.known) {
      // A spill computed in this pass that the sheet doesn't show (yet)
      for (const spill of pass.pureSpills) {
        if (idSheet(spill.anchor) !== idSheet(id)) continue;
        const r = row - idRow(spill.anchor);
        const c = col - idCol(spill.anchor);
        if (r < 0 || c < 0 || r >= spill.rows || c >= spill.cols || (r === 0 && c === 0)) continue;
        const result = pass.memo.get(spill.anchor);
        if (skip) {
          this._trackCell(spill.anchor);
          if (result && this._isNested(result.raw, skip)) return undefined;
        }
        const value = result?.full?.get(r, c);
        if (isErrorCode(value)) throw new Error(value);
        return value;
      }
    }
    const anchor = this._spillOwner(id);
    if (anchor === undefined) {
      // A formula that reads a cell of its own (earlier) spill range is circular
      const claimedBy = pass?.claimed.get(id);
      if (claimedBy !== undefined && this._evaluating.has(claimedBy)) throw new Error('#CIRC!');
      return undefined;
    }
    const sheet = this._sheetsById.get(idSheet(anchor));
    const anchorRow = idRow(anchor);
    const anchorCol = idCol(anchor);
    const cell = sheet && this._cellAt(sheet, anchorRow, anchorCol);
    if (!sheet || !cell || !cell.rawValue.startsWith('=')) return undefined;
    this._trackCell(anchor);
    // A spill belongs to its formula. Keep the dependency even when skipping
    // this value so replacing the anchor with an ordinary formula counts it.
    if (this._isNested(cell.rawValue, skip)) return undefined;
    const { full, error } = this._pull(anchor, sheet, anchorRow, anchorCol, cell.rawValue);
    // A data table that would have to be computed for another one
    if (!full && error === '#CALC!' && pass?.overlay && pass.overlay.table !== null) throw new Error(error);
    const r = row - anchorRow;
    const c = col - anchorCol;
    if (!full || r >= full.rows || c >= full.cols) return undefined;
    const value = full.get(r, c);
    if (isErrorCode(value)) throw new Error(value);
    return value;
  }

  /** The extent of the cells of a sheet that hold a value of their own (spilled values are counted separately). */
  private _usedRange(sheet: EngineSheet): { rows: number; cols: number } {
    if (!sheet.used) {
      let rows = 0;
      let cols = 0;
      for (const [key, cell] of sheet.data) {
        if (cell.rawValue === '') continue;
        const sep = key.indexOf(':');
        const row = +key.slice(0, sep);
        const col = +key.slice(sep + 1);
        if (row >= rows) rows = row + 1;
        if (col >= cols) cols = col + 1;
      }
      sheet.used = { rows, cols };
    }
    const overlay = this._pass?.overlay;
    return overlay ? this._usedWith(overlay, sheet, sheet.used) : sheet.used;
  }

  /** The extent of a sheet with the replaced cells in it. */
  private _usedWith(overlay: Overlay<Pass>, sheet: EngineSheet, stored: Size): Size {
    const known = overlay.used.get(sheet.id);
    if (known) return known;
    let { rows, cols } = stored;
    let emptied = false;
    for (const [id, { row, col, cell }] of overlay.replaced) {
      if (idSheet(id) !== sheet.id) continue;
      if (cell.rawValue !== '') {
        rows = Math.max(rows, row + 1);
        cols = Math.max(cols, col + 1);
      } else if (row === stored.rows - 1 || col === stored.cols - 1) emptied = true;
    }
    if (emptied) {
      rows = cols = 0;
      const grow = (row: number, col: number) => {
        rows = Math.max(rows, row + 1);
        cols = Math.max(cols, col + 1);
      };
      for (const [key, cell] of sheet.data) {
        const { row, col } = parseKey(key);
        if (cell.rawValue !== '' && !overlay.replaced.has(cellId(sheet, row, col))) grow(row, col);
      }
      for (const [id, { row, col, cell }] of overlay.replaced) if (idSheet(id) === sheet.id && cell.rawValue !== '') grow(row, col);
    }
    const used = { rows, cols };
    overlay.used.set(sheet.id, used);
    return used;
  }

  /** How far the spills on the sheets reach, down and to the right. */
  private _spillReach(): SpillReach {
    const overlay = this._pass?.overlay;
    if (!overlay || overlay.sizes.size === 0) return (this._reach ??= reachOf(this._spills));
    if (!overlay.spillReach) {
      const spills = new Map(this._spills);
      for (const [anchor, size] of overlay.sizes) {
        if (size) spills.set(anchor, size);
        else spills.delete(anchor);
      }
      overlay.spillReach = reachOf(spills);
    }
    return overlay.spillReach;
  }

  /**
   * The values of a reference to several cells. Errors become error-code
   * values. `skip` (`SKIP`) says what is read as blank instead.
   */
  private _readRange(ref: RefValue, skip = 0): RangeValue {
    const { sheet, top, left } = ref;
    let { bottom, right } = ref;
    this._trackRange(sheet, top, left, bottom, right);
    if (skip & (SKIP.filtered | SKIP.hidden) && this._tracking !== null) {
      let sheets = this._filterReaders.get(this._tracking);
      if (!sheets) this._filterReaders.set(this._tracking, (sheets = new Set()));
      sheets.add(sheet.id);
    }
    // A different reader may already have cached this range with our own cell skipped.
    // Reading ourselves is still circular, regardless of which formula ran first.
    if (skip && this._current !== null && idSheet(this._current) === sheet.id) {
      const row = idRow(this._current);
      const col = idCol(this._current);
      if (row >= top && row <= bottom && col >= left && col <= right) throw new Error('#CIRC!');
    }
    const pass = this._pass!;
    if (ref.whole) {
      if (this._tracking !== null && pass.mode === 'commit') {
        this._wholeReaders.set(this._tracking, this._usedExtent(pass, this._current));
      } else if (this._tracking !== null && pass.overlay?.base) {
        // Read for a data table, which is computed again when this extent moves
        const reader = this._tracking;
        this._wholeReaders.set(reader, this._inBase(pass.overlay, (base) => this._usedExtent(base, reader)));
      }
      // Seeing how large the result can get: every row and column there is
      if (pass.untrimmed !== null && pass.untrimmed === this._tracking) {
        return this._held(this._readRect(sheet, top, left, bottom, right, pass, skip));
      }
      // Whole columns/rows end where the sheet's content ends. Outside a
      // recalculation, a formula read on the way can turn out to spill further
      // than the sheet shows: read again until the extent holds still.
      for (let attempt = 0; ; attempt++) {
        const extent = this._usedExtent(pass, this._current);
        const b = ref.whole === 'cols' ? Math.max(top, Math.min(bottom, extent.rows - 1)) : bottom;
        const r = ref.whole === 'rows' ? Math.max(left, Math.min(right, extent.cols - 1)) : right;
        const range = this._readRect(sheet, top, left, b, r, pass, skip);
        const after = this._usedExtent(pass, this._current);
        if (attempt >= 8 || (after.rows === extent.rows && after.cols === extent.cols)) return this._held(range);
      }
    }
    return this._held(this._readRect(sheet, top, left, bottom, right, pass, skip));
  }

  /** A range the formula being computed holds from now on. Its texts are those of the cells. */
  private _held(range: RangeValue): RangeValue {
    if (this._maxBytes < Infinity) {
      this._live += arrayBytes(range, true);
      this._room(0);
    }
    return range;
  }

  /**
   * How far whole-column and whole-row references are read: the used part
   * of the workbook's sheets taken together (values and spills), so `A:A` and
   * `Other!A:A` have the same number of rows and can be paired up (SUMIFS,
   * XLOOKUP, ...). Includes spills computed in this pass that the sheets
   * don't show.
   *
   * @param reader - The formula cell that is reading. Its own spill doesn't
   *   count: otherwise `=A:A*2` below row 1 would lengthen what it reads with
   *   every result, and a spill would never get shorter again.
   */
  private _usedExtent(pass: Pass, reader: number | null = null): { rows: number; cols: number } {
    let rows = 0;
    let cols = 0;
    for (const sheet of this._sheets) {
      const used = this._usedRange(sheet);
      rows = Math.max(rows, used.rows);
      cols = Math.max(cols, used.cols);
    }
    const reach = this._spillReach();
    rows = Math.max(rows, reader !== null && reach.rowsBy === reader ? reach.rowsNext : reach.rows);
    cols = Math.max(cols, reader !== null && reach.colsBy === reader ? reach.colsNext : reach.cols);
    for (const spill of pass.overlay?.known ? [] : pass.pureSpills) {
      if (spill.anchor === reader) continue;
      rows = Math.max(rows, idRow(spill.anchor) + spill.rows);
      cols = Math.max(cols, idCol(spill.anchor) + spill.cols);
    }
    return { rows, cols };
  }

  /** Whether a cell is a total itself, which `skip` leaves out: by the calls in its parsed formula, wrapped ones too, never by quoted text. */
  private _isNested(raw: string, skip: number): boolean {
    // Most formulas do not need parsing here (e.g. after the AST cache has rolled over).
    if (!(skip & (SKIP.subtotals | SKIP.aggregates)) || !raw.startsWith('=') || !/subtotal|aggregate/i.test(raw)) return false;
    try {
      return callsAny(this._parse(raw), skip & SKIP.aggregates ? TOTALS : SUBTOTAL);
    } catch {
      // A malformed formula contributes its usual error.
      return false;
    }
  }

  /** Whether reading a formula cell computes it, rather than taking the result it has. */
  private _isPending(id: number, pass: Pass): boolean {
    if (pass.memo.has(id) || this._evaluating.has(id)) return false;
    return pass.stale?.has(id) === true || !(pass.committed || pass.mode === 'commit') || !this._results.has(id);
  }

  /**
   * Compute the formulas that a large range reads, those in its cells and
   * those that spill into them, before there is an array for its values.
   */
  private _computeBefore(sheet: EngineSheet, top: number, left: number, bottom: number, right: number, pass: Pass, skip: number): void {
    const compute = (id: number) => {
      const [row, col] = [idRow(id), idCol(id)];
      const raw = this._cellAt(sheet, row, col)?.rawValue ?? '';
      if (raw.startsWith('=') && this._isPending(id, pass) && !this._isNested(raw, skip)) this._pull(id, sheet, row, col, raw);
    };
    if (pass.stale && pass.stale.size < (bottom - top + 1) * (right - left + 1)) {
      for (const id of pass.stale) {
        if (idSheet(id) !== sheet.id) continue;
        const [row, col] = [idRow(id), idCol(id)];
        const { rows, cols } = this._spills.get(id) ?? ONE_CELL;
        if (row <= bottom && col <= right && row + rows > top && col + cols > left) compute(id);
      }
      return;
    }
    for (let r = top; r <= bottom && r < this._contentEnd(sheet, pass); r++) {
      this._checkDeadline();
      for (let c = left; c <= right; c++) {
        const id = cellId(sheet, r, c);
        compute(this._spillOwner(id) ?? id);
      }
    }
  }

  /** The row from which on a sheet has nothing that a recalculation could read. */
  private _contentEnd(sheet: EngineSheet, pass: Pass): number {
    // Elsewhere cells may have been set without a word to the engine
    if (pass.mode !== 'commit' || pass.overlay || pass.pureSpills.length > 0) return Infinity;
    return Math.max(this._usedRange(sheet).rows, this._spillReach().rows, pass.spillEnd);
  }

  /** @param ready - The formulas of a large range are computed */
  private _readRect(
    sheet: EngineSheet, top: number, left: number, bottom: number, right: number, pass: Pass, skip: number, ready = false
  ): RangeValue {
    // A subtotal sees excluded cells as blanks. Never share that range with SUM or other ordinary reads.
    const cacheKey = `${skip ? `s${skip}:` : ''}${top}:${left}:${bottom}:${right}`;
    const sheetCache = pass.ranges.get(sheet.id);
    const cached = sheetCache?.get(cacheKey);
    const numRows = bottom - top + 1;
    const numCols = right - left + 1;
    if (cached) return cached.value;
    // The values are read densely: a range larger than any array may be is refused before
    // anything is allocated (the deadline is checked only once reading starts)
    if (!(numRows * numCols <= MAX_ARRAY_CELLS)) throw new RangeTooLargeError();
    const overlay = pass.overlay?.known ? pass.overlay : null;
    const templates = overlay ? this._reachOf(overlay).ranges : null;
    const template = templates?.get(`${sheet.id}!${cacheKey}`);
    if (template) return this._fillTemplate(template, sheet, top, left);
    // What an equally wide range read before has of it from the top
    const headKey = `${sheet.id}!${skip}:${top}:${left}:${right}`;
    const known = overlay || numRows < MIN_HEAD ? undefined : pass.heads.get(headKey);
    const head = known && known.bottom < bottom && sheetCache?.get(known.key) === known ? known : null;
    const from = head ? head.bottom + 1 : top;
    const large = !ready && numRows * numCols >= LARGE_RANGE;
    if (large && pass.stale && pass.stale.size * 8 < (bottom - from + 1) * numCols) {
      this._computeBefore(sheet, from, left, bottom, right, pass, skip);
      return this._readRect(sheet, top, left, bottom, right, pass, skip, true);
    }
    this._count((bottom - from + 1) * numCols + (from - top) / 10);
    this._room(8 * numRows * numCols);
    const held = this._live;
    this._live += 8 * numRows * numCols;
    // Filled, not sparse: array methods skip holes, and a blank cell is a value (undefined)
    let values: unknown[] = head ? head.value.values.concat(new Array((bottom - from + 1) * numCols).fill(undefined)) : new Array(numRows * numCols).fill(undefined);
    // A cell that is being evaluated reads as #CIRC! here, which is only true for this reader
    let cacheable = true;
    const filtered = skip & SKIP.filtered ? this._filteredRows?.(sheet.name) : undefined;
    const hidden = skip & SKIP.hidden ? this._hiddenRows?.(sheet.name) : undefined;
    // Finding the end takes going through the sheet, once
    let end = sheet.used || numRows * numCols > sheet.data.size ? this._contentEnd(sheet, pass) : Infinity;
    // Where a large one came to a formula that has to be computed
    let pending = -1;
    let i = (from - top) * numCols;
    cells: for (let r = from; r <= bottom; r++) {
      this._checkDeadline();
      // Reading a cell may have made a formula spill further
      if (r >= end && r >= (end = this._contentEnd(sheet, pass))) break;
      if (filtered?.has(r) || hidden?.has(r)) {
        // Outside a commit, a hidden formula can be the only way to discover
        // a spill into visible rows. Its own value still stays out of the subtotal.
        if (pass.mode !== 'commit' && !pass.committed) {
          for (let c = left; c <= right; c++) {
            const raw = this._cellAt(sheet, r, c)?.rawValue;
            if (!raw?.startsWith('=') || this._isNested(raw, skip)) continue;
            const id = cellId(sheet, r, c);
            if (!this._evaluating.has(id)) this._pull(id, sheet, r, c, raw);
          }
        }
        i += numCols;
        continue;
      }
      for (let c = left; c <= right; c++, i++) {
        const raw = (pass.overlay ? this._cellAt(sheet, r, c) : sheet.data.get(cellKey(r, c)))?.rawValue ?? '';
        if (raw === '') {
          // A formatted-but-empty cell is still empty, unless a spill shows in it
          // (checked per cell: reading an earlier cell of the range can start a spill)
          if (this._ghosts.size > 0 || pass.claimed.size > 0 || pass.pureSpills.length > 0 || overlay?.sizes.size) {
            if (large) {
              const owner = this._spillOwner(cellId(sheet, r, c));
              if (owner !== undefined && this._isPending(owner, pass)) {
                pending = r;
                break cells;
              }
            }
            try {
              values[i] = this._readGhost(cellId(sheet, r, c), r, c, skip);
            } catch (e) {
              if (isControlError(e)) throw e;
              values[i] = toErrorCode(e);
              if (values[i] === '#CIRC!') cacheable = false;
            }
          }
        } else if (raw.charCodeAt(0) === 61 /* = */) {
          // Errors become error-code values so functions like COUNTIF can
          // skip them while aggregates like SUM propagate them.
          const id = cellId(sheet, r, c);
          if (this._isNested(raw, skip)) continue;
          if (this._evaluating.has(id)) {
            values[i] = '#CIRC!';
            cacheable = false;
          } else {
            if (large && this._isPending(id, pass)) {
              pending = r;
              break cells;
            }
            const result = this._pull(id, sheet, r, c, raw);
            values[i] = result.error !== undefined ? result.error : result.value;
          }
        } else {
          values[i] = literalValue(raw);
        }
      }
    }
    this._live = held;
    if (pending >= 0) {
      values = [];
      this._computeBefore(sheet, pending, left, bottom, right, pass, skip);
      return this._readRect(sheet, top, left, bottom, right, pass, skip, true);
    }
    const range = new RangeValue(values, numRows, numCols);
    if (cacheable) {
      if (head) growsFrom(head.value.values, values);
      // Many large ranges, each a row further down, would take memory without an end
      if (pass.rangeValues + values.length > MAX_RANGE_VALUES) {
        this._dropRanges(pass);
      }
      pass.rangeValues += values.length;
      if (this._maxBytes < Infinity) pass.bytes += arrayBytes(range, true, head?.value);
      let map = pass.ranges.get(sheet.id);
      if (!map) pass.ranges.set(sheet.id, (map = new Map()));
      const entry = { key: cacheKey, top, left, bottom, right, value: range };
      map.set(cacheKey, entry);
      if (!overlay && numRows >= MIN_HEAD) pass.heads.set(headKey, entry);
      // Nor is one with subtotals left out kept: which cells those are can be another matter
      if (overlay && template === undefined && skip === 0) this._keepTemplate(overlay, `${sheet.id}!${cacheKey}`, sheet, top, left, range);
    }
    return range;
  }

  /**
   * Keep a range read in a what-if evaluation for the next ones, which only
   * read the cells in it that the replaced cells can change.
   */
  private _keepTemplate(overlay: Overlay<Pass>, key: string, sheet: EngineSheet, top: number, left: number, value: RangeValue): void {
    const reach = this._reachOf(overlay);
    const { affected, ranges } = reach;
    const { rows, cols } = value;
    const again: number[] = [];
    if (affected.size < rows * cols) {
      for (const id of affected) {
        const [row, col] = [idRow(id) - top, idCol(id) - left];
        if (idSheet(id) === sheet.id && row >= 0 && col >= 0 && row < rows && col < cols) again.push(row * cols + col);
      }
    } else {
      for (let i = 0; i < rows * cols; i++) if (affected.has(cellId(sheet, top + Math.floor(i / cols), left + (i % cols)))) again.push(i);
    }
    const mostly = again.length * 2 > rows * cols;
    ranges.set(key, mostly ? null : { value, again });
    if (!mostly && this._maxBytes < Infinity) reach.bytes += arrayBytes(value, true) + 8 * again.length;
  }

  private _fillTemplate(template: RangeTemplate, sheet: EngineSheet, top: number, left: number): RangeValue {
    const { value, again } = template;
    if (again.length === 0) return value;
    const values = value.values.slice();
    for (const i of again) {
      this._checkDeadline();
      try {
        values[i] = this._readCell(sheet, top + Math.floor(i / value.cols), left + (i % value.cols));
      } catch (e) {
        if (isControlError(e)) throw e;
        values[i] = toErrorCode(e);
      }
    }
    return new RangeValue(values, value.rows, value.cols);
  }

  /** The value(s) a reference points to: one cell's value, or an array for several cells. */
  private _deref(value: unknown): unknown {
    if (!(value instanceof RefValue)) return value;
    if (value.isCell) return this._readCell(value.sheet, value.top, value.left);
    return this._readRange(value);
  }

  private _makeRef(
    sheet: EngineSheet,
    top: number,
    left: number,
    bottom: number,
    right: number,
    whole: RefValue['whole'] = null,
    area = false
  ): RefValue {
    if (top < 0 || left < 0 || bottom >= MAX_ROWS || right >= MAX_COLS || top > bottom || left > right) {
      throw new Error('#REF!');
    }
    return new RefValue(sheet, top, left, bottom, right, whole, area);
  }

  private _refFromInfo(info: RefInfo, ctx: EvalCtx): RefValue {
    let sheet = ctx.sheet;
    if (info.sheet !== undefined) {
      const named = this._sheetsByName.get(foldCase(info.sheet));
      if (!named) throw new Error('#REF!');
      sheet = named;
    } else if (sheet === NO_SHEET) {
      // A defined name whose sheet was removed
      throw new Error('#REF!');
    }
    const { start, end } = info;
    switch (info.kind) {
      case 'cell':
        return this._makeRef(sheet, start.row, start.col, start.row, start.col);
      case 'range':
        return this._makeRef(
          sheet,
          Math.min(start.row, end.row),
          Math.min(start.col, end.col),
          Math.max(start.row, end.row),
          Math.max(start.col, end.col),
          null,
          true
        );
      case 'cols':
        return this._makeRef(sheet, 0, Math.min(start.col, end.col), sheet.rows - 1, Math.max(start.col, end.col), 'cols', true);
      case 'rows':
        return this._makeRef(sheet, Math.min(start.row, end.row), 0, Math.max(start.row, end.row), sheet.cols - 1, 'rows', true);
    }
  }

  // ─── Evaluator ──────────────────────────────────────

  /** Evaluate a node and resolve a reference result to its values. */
  private _value(node: Node, ctx: EvalCtx): unknown {
    return this._deref(this._eval(node, ctx));
  }

  /** Evaluate a node. The result can be a reference or a lambda; errors are thrown. */
  private _eval(node: Node, ctx: EvalCtx): unknown {
    return this._maxBytes === Infinity ? this._evalNode(node, ctx) : this._evalHeld(node, ctx);
  }

  /** The same with an eye on memory: of what was made for it, only the result is left. */
  private _evalHeld(node: Node, ctx: EvalCtx): unknown {
    const held = this._live;
    let value: unknown;
    try {
      value = this._evalNode(node, ctx);
    } catch (e) {
      this._live = held;
      throw e;
    }
    // A name has what is held already; a function may hold anything it was made with
    if (node.t === 'name' || value instanceof LambdaValue) return value;
    this._live = held;
    if (value instanceof RangeValue) {
      this._live += arrayBytes(value);
      this._room(0);
    }
    return value;
  }

  private _evalNode(node: Node, ctx: EvalCtx): unknown {
    this._checkDeadline();
    switch (node.t) {
      case 'num':
      case 'str':
      case 'bool':
        return node.v;
      case 'err':
        throw new Error(node.v);
      case 'ref':
        return this._refFromInfo(node.ref, ctx);
      case 'name':
        return this._lookupName(node.name, ctx);
      case 'struct':
        return this._structRef(node.table, node.ref, ctx);
      case 'unary':
        return this._unary(node, ctx);
      case 'bin': {
        if (node.op === ':') return this._rangeOf(this._eval(node.l, ctx), this._eval(node.r, ctx));
        const left = this._value(node.l, ctx);
        const right = this._value(node.r, ctx);
        return this._binary(node.op, left, right);
      }
      case 'call':
        return this._call(node.name, node.args, ctx);
      case 'invoke': {
        const callee = this._eval(node.callee, ctx);
        if (!(callee instanceof LambdaValue)) throw new Error('#VALUE!');
        return callee.call(node.args.map((a) => (a === null ? undefined : this._bindable(a, ctx))));
      }
      case 'array': {
        const values: unknown[] = [];
        for (const row of node.rows) {
          for (const element of row) values.push(this._elementValue(element, ctx));
        }
        return new RangeValue(values, node.rows.length, node.rows[0].length);
      }
    }
  }

  /** The value of an expression as an element of an array: errors become codes. */
  private _elementValue(node: Node, ctx: EvalCtx): unknown {
    try {
      const value = this._value(node, ctx);
      if (value instanceof LambdaValue) return functionError(value, '#CALC!');
      return value;
    } catch (e) {
      if (isControlError(e)) throw e;
      return toErrorCode(e);
    }
  }

  /** What a LET or a parameter of a LAMBDA gave a name, the innermost of them. */
  private _bound(key: string, scope: Scope | null): Scope | null {
    let from = scope;
    let hops = 0;
    while (from && from.name !== key) {
      from = from.parent;
      hops++;
    }
    this._count(hops);
    return from;
  }

  private _lookupName(name: string, ctx: EvalCtx): unknown {
    const key = foldCase(name);
    const bound = this._bound(key, ctx.scope);
    if (bound) {
      // An error bound to the name surfaces where the name is used, so IFERROR(x, ...) can handle it
      if (bound.value instanceof BoundError) throw new Error(bound.value.code);
      return bound.value;
    }
    const def = this._names.get(key);
    if (!def) {
      if (this._tables.byName(key)) return this._structRef(name, { items: [] }, ctx);
      this._trackTable(key);
      return this._functionValue(name, ctx);
    }
    // The sheet only says where references without a sheet name point: a name
    // whose sheet is gone still works as long as it has no such reference
    const sheet = this._sheetsById.get(def.sheetId) ?? NO_SHEET;
    if (this._nameDepth >= MAX_EVAL_DEPTH) throw new Error('#CIRC!');
    this._nameDepth++;
    try {
      const ast = this._parse(def.formula);
      // A formula is as volatile as the names it uses
      if (this._isVolatile(def.formula, ast)) this._usedVolatile = true;
      return this._eval(ast, { sheet, row: ctx.row, col: ctx.col, scope: null });
    } finally {
      this._nameDepth--;
    }
  }

  /**
   * A function's name without arguments (`SUM` in `BYROW(A1:C3, SUM)`): the
   * function as a value, called like a LAMBDA. Its arguments become names of
   * a scope of their own, so every kind of function gets them as it would
   * get any expression.
   */
  private _functionValue(name: string, ctx: EvalCtx): LambdaValue {
    const upper = name.toUpperCase();
    const entry = this._functions.get(upper);
    if (!entry) throw new Error('#NAME?');
    if (entry.volatile) this._usedVolatile = true;
    // PERCENTOF is the one built-in that is about a part and its whole
    const params = upper === 'PERCENTOF' ? ['a', 'b'] : ['a'];
    const call = (args: unknown[]): unknown => {
      let scope: Scope | null = null;
      const nodes = args.map((value, i): Node | null => {
        if (value === undefined) return null;
        const id = `\u0000${i}`;
        scope = { name: id, value, parent: scope };
        return { t: 'name', name: id };
      });
      return this._call(upper, nodes, { sheet: ctx.sheet, row: ctx.row, col: ctx.col, scope });
    };
    return new LambdaValue(params, { t: 'name', name: upper }, null, call, upper);
  }

  private _rangeOf(left: unknown, right: unknown): RefValue {
    if (!(left instanceof RefValue) || !(right instanceof RefValue)) throw new Error('#VALUE!');
    if (left.sheet !== right.sheet) throw new Error('#VALUE!');
    return this._makeRef(
      left.sheet,
      Math.min(left.top, right.top),
      Math.min(left.left, right.left),
      Math.max(left.bottom, right.bottom),
      Math.max(left.right, right.right),
      left.whole && left.whole === right.whole ? left.whole : null,
      true
    );
  }

  private _unary(node: Extract<Node, { t: 'unary' }>, ctx: EvalCtx): unknown {
    switch (node.op) {
      case '-':
        return mapValue(this._value(node.x, ctx), (v) => -toNumber(v));
      case '+':
        return mapValue(this._value(node.x, ctx), (v) => toNumber(v));
      case '%':
        return mapValue(this._value(node.x, ctx), (v) => toNumber(v) / 100);
      case '@': {
        // Implicit intersection: the cell of the range on the formula's row or column
        let target = this._eval(node.x, ctx);
        // One cell: its value, or the first of the values it holds
        if (target instanceof RefValue && target.isCell) target = this._deref(target);
        if (target instanceof RefValue) {
          if (target.cols === 1 && ctx.row >= target.top && ctx.row <= target.bottom) {
            return this._makeRef(target.sheet, ctx.row, target.left, ctx.row, target.left);
          }
          if (target.rows === 1 && ctx.col >= target.left && ctx.col <= target.right) {
            return this._makeRef(target.sheet, target.top, ctx.col, target.top, ctx.col);
          }
          return this._makeRef(target.sheet, target.top, target.left, target.top, target.left);
        }
        if (target instanceof RangeValue) {
          const first = target.values[0];
          if (isErrorCode(first)) throw new Error(first);
          return first;
        }
        return target;
      }
      case '#': {
        // Spill operator: the whole range the formula in that cell spills over
        const anchor = this._eval(node.x, ctx);
        if (!(anchor instanceof RefValue) || !anchor.isCell) throw new Error('#REF!');
        const { sheet, top, left } = anchor;
        const id = cellId(sheet, top, left);
        this._trackCell(id);
        if (this._evaluating.has(id)) throw new Error('#CIRC!');
        const cell = this._cellAt(sheet, top, left);
        if (!cell || !cell.rawValue.startsWith('=')) throw new Error('#REF!');
        const result = this._pull(id, sheet, top, left, cell.rawValue);
        // An error in the first cell is one element's error, not the whole range's
        if (!result.full) {
          if (result.error !== undefined) throw new Error(result.error);
          return anchor;
        }
        return this._makeRef(sheet, top, left, top + result.full.rows - 1, left + result.full.cols - 1, null, true);
      }
    }
  }

  private _binary(op: string, left: unknown, right: unknown): unknown {
    if (left instanceof LambdaValue || right instanceof LambdaValue) throw new Error(functionError(left instanceof LambdaValue ? left : right));
    if (left instanceof RangeValue || right instanceof RangeValue) {
      return broadcast([left, right], ([a, b]) => {
        // One operation per element, up to the array cap: within the deadline
        this._checkDeadline();
        return this._binary(op, a, b);
      });
    }
    return this._scalarBinary(op, left, right);
  }

  private _scalarBinary(op: string, left: unknown, right: unknown): unknown {
    switch (op) {
      case '+':
        return toNumber(left) + toNumber(right);
      case '-':
        return toNumber(left) - toNumber(right);
      case '*':
        return toNumber(left) * toNumber(right);
      case '/': {
        const dividend = toNumber(left);
        const divisor = toNumber(right);
        if (divisor === 0) throw new Error('#DIV/0!');
        return dividend / divisor;
      }
      case '^':
        return power(toNumber(left), toNumber(right));
      case '&': {
        if (isErrorCode(left)) throw new Error(left);
        if (isErrorCode(right)) throw new Error(right);
        const text = toText(left) + toText(right);
        this._count(text.length / CHARS_PER_STEP);
        return text;
      }
      default:
        if (COMPARISONS.has(op)) return this._compareValues(left, right, op);
        throw new Error('#ERROR!');
    }
  }

  private _compareValues(left: unknown, right: unknown, op: string): boolean {
    if (isErrorCode(left)) throw new Error(left);
    if (isErrorCode(right)) throw new Error(right);
    // A blank cell compares as 0, as "" and as FALSE
    if (left === undefined || left === null) left = typeof right === 'string' ? '' : typeof right === 'boolean' ? false : 0;
    if (right === undefined || right === null) right = typeof left === 'string' ? '' : typeof left === 'boolean' ? false : 0;

    // Determine if both sides can be compared numerically.
    // Booleans are numeric (TRUE=1, FALSE=0). Strings that look like numbers
    // are numeric. Empty strings and non-numeric strings are NOT numeric.
    const isNumeric = (v: unknown): boolean => {
      if (typeof v === 'boolean') return true;
      if (typeof v === 'number') return true;
      const s = String(v).trim();
      return s !== '' && !isNaN(textNumber(s));
    };

    if (isNumeric(left) && isNumeric(right)) {
      const l = looseNumber(left);
      const r = looseNumber(right);
      switch (op) {
        case '=':  return l === r;
        case '<>': return l !== r;
        case '<':  return l < r;
        case '>':  return l > r;
        case '<=': return l <= r;
        case '>=': return l >= r;
        default:   return false;
      }
    }

    // Text sorts before booleans, whatever it says
    if ((typeof left === 'boolean') !== (typeof right === 'boolean')) {
      const less = typeof right === 'boolean';
      switch (op) {
        case '=':  return false;
        case '<>': return true;
        case '<':
        case '<=': return less;
        default:   return !less;
      }
    }

    // String comparison: = and <> are case-insensitive (Excel convention),
    // relational operators (<, >, <=, >=) use locale-unaware ordinal comparison.
    const ls = toText(left);
    const rs = toText(right);
    switch (op) {
      case '=':  return foldText(ls) === foldText(rs);
      case '<>': return foldText(ls) !== foldText(rs);
      case '<':  return ls < rs;
      case '>':  return ls > rs;
      case '<=': return ls <= rs;
      case '>=': return ls >= rs;
      default:   return false;
    }
  }

  // ─── Function calls ─────────────────────────────────

  private _call(name: string, argNodes: Array<Node | null>, ctx: EvalCtx): unknown {
    // A LAMBDA bound by LET or passed as a parameter
    if (ctx.scope) {
      const key = foldCase(name);
      const found = this._bound(key, ctx.scope);
      if (found) return this._invoke(found.value, argNodes, ctx);
    }

    const entry = this._functions.get(name);
    const special = this._special[name];
    if (special && !entry?.custom) return special(argNodes, ctx);

    if (!entry) {
      // A defined name that holds a LAMBDA
      if (this._names.has(foldCase(name))) return this._invoke(this._lookupName(name, ctx), argNodes, ctx);
      throw new Error('#NAME?');
    }
    if (entry.arity && (argNodes.length < entry.arity[0] || argNodes.length > entry.arity[1])) {
      throw new Error('#VALUE!');
    }

    if (entry.agg) return this._aggregate(entry, argNodes, ctx);

    // Evaluate the arguments the way the function wants them
    const args: unknown[] = new Array(argNodes.length);
    const kinds: ArgKind[] = new Array(argNodes.length);
    let lift = false;
    for (let i = 0; i < argNodes.length; i++) {
      const kind =
        i < entry.kinds.length ? entry.kinds[i] : entry.repeat[(i - entry.kinds.length) % entry.repeat.length];
      kinds[i] = kind;
      const node = argNodes[i];
      if (node === null) {
        // An omitted argument is undefined, which functions treat as "use the default"
        args[i] = undefined;
        kinds[i] = 'a';
        continue;
      }
      let value: unknown;
      if (kind === 'r' || kind === 's' || kind === 'y') {
        try {
          value = this._eval(node, ctx);
        } catch (e) {
          if (kind !== 'y' || isControlError(e)) throw e;
          value = new ArgumentError(toErrorCode(e));
        }
        // Even a single referenced cell has row identity, and may hold a blank or an error.
        if (kind !== 'r' && value instanceof RefValue) {
          const ref = value;
          value = new RangeReader((skip) => {
            const range = this._readRange(ref, skip);
            this._count(range.values.length);
            return range;
          });
        }
      } else if (kind === 'v' || kind === 'x') {
        try {
          value = this._value(node, ctx);
        } catch (e) {
          if (isControlError(e)) throw e;
          value = kind === 'x' ? new ArgumentError(toErrorCode(e)) : toErrorCode(e);
        }
      } else {
        value = this._value(node, ctx);
      }
      if (value instanceof LambdaValue && kind !== 'a') throw new Error(functionError(value));
      if (value === undefined) {
        // An empty cell reads as 0 (or "" for text)
        if (kind === 'n' || kind === 'a' || kind === 'x') value = 0;
        else if (kind === 't') value = '';
      } else if (value instanceof RangeValue && (kind === 'n' || kind === 't' || kind === 'v')) {
        lift = true;
      }
      args[i] = value;
    }

    const fn = entry.fn!;
    const fctx = this._functionContext(ctx);
    if (!lift) {
      if (this._counts) {
        this._count(callSteps(name, args));
        this._room(callBytes(name, args));
      }
      // An empty cell returned by e.g. VLOOKUP reads as 0, matching how it displays
      return fromJsArray(fn(fctx, ...args) ?? 0);
    }

    // Call once per element of the array arguments. Elements that are arrays
    // themselves (nested arrays) are gone into the same way.
    const single = (i: number) => kinds[i] === 'n' || kinds[i] === 't' || kinds[i] === 'v';
    const liftCall = (values: unknown[]): unknown => {
      if (!values.some((v, i) => single(i) && v instanceof RangeValue)) {
        // One call per element of an array up to the array cap: within the deadline
        this._checkDeadline();
        const callArgs = values.map((v, i) =>
          v === undefined && single(i) ? (kinds[i] === 'n' ? 0 : kinds[i] === 't' ? '' : undefined) : v
        );
        if (this._counts) {
          this._count(callSteps(name, callArgs));
          this._room(callBytes(name, callArgs));
        }
        const result = fromJsArray(fn(fctx, ...callArgs) ?? 0);
        return result instanceof RefValue ? this._deref(result) : result;
      }
      const wrapped = values.map((v, i) => (!single(i) ? new Scalar(v) : kinds[i] === 'v' ? new Tolerant(v) : v));
      return broadcast(wrapped, (elements) => liftCall(elements.map((e) => (e instanceof Scalar ? e.value : e))));
    };
    return liftCall(args);
  }

  private _aggregate(entry: FunctionEntry, argNodes: Array<Node | null>, ctx: EvalCtx): unknown {
    const flat: unknown[] = [];
    // What a reference or an array holds counts only when it is a number (Excel, in every
    // calcLocale): coercing it would read number text such as "1,5" in a tr workbook. Errors
    // are kept for `propagate` and for the function to see.
    const counts = (v: unknown) => entry.allValues || typeof v === 'number' || isErrorCode(v);
    for (const node of argNodes) {
      if (node === null) continue;
      const evaluated = this._eval(node, ctx);
      const value = this._deref(evaluated);
      if (value instanceof RangeValue) {
        // `SUM(A$1:A9)` below `SUM(A$1:A8)`
        const totals = entry.total && argNodes.length === 1 ? totalsOf(value.values) : null;
        if (totals) {
          if (entry.propagate && totals.error !== null) throw new Error(totals.error);
          return entry.total!(totals);
        }
        this._count(value.values.length);
        // Half as many places again as there are, when it grows, and then the old and the new ones
        const taken = 24 * value.values.length;
        this._room(taken);
        this._live += taken;
        // Empty cells are skipped
        const add = (values: readonly unknown[]): void => {
          for (const v of values) {
            if (v instanceof RangeValue) add(v.values);
            else if (v !== undefined && counts(v)) flat.push(v);
          }
        };
        add(value.values);
      } else if (value instanceof LambdaValue) {
        throw new Error(functionError(value));
      } else if (value !== undefined && (!(evaluated instanceof RefValue) || counts(value))) {
        flat.push(value);
      }
    }
    if (entry.propagate) {
      for (const v of flat) {
        if (isErrorCode(v)) throw new Error(v);
      }
    }
    return entry.agg!(flat) ?? 0;
  }

  private _invoke(callee: unknown, argNodes: Array<Node | null>, ctx: EvalCtx): unknown {
    if (!(callee instanceof LambdaValue)) throw new Error('#VALUE!');
    return callee.call(argNodes.map((a) => (a === null ? undefined : this._bindable(a, ctx))));
  }

  /** The value an expression gives a LET name or LAMBDA parameter: an error is kept until the name is used. */
  private _bindable(node: Node, ctx: EvalCtx): unknown {
    try {
      return this._eval(node, ctx);
    } catch (e) {
      if (isControlError(e)) throw e;
      return new BoundError(toErrorCode(e));
    }
  }

  private _makeLambda(argNodes: Array<Node | null>, ctx: EvalCtx): LambdaValue {
    if (argNodes.length === 0) throw new Error('#VALUE!');
    const body = argNodes[argNodes.length - 1];
    if (body === null) throw new Error('#VALUE!');
    const params = argNodes.slice(0, -1).map((p) => {
      if (!p || p.t !== 'name') throw new Error('#VALUE!');
      return foldCase(p.name);
    });
    const lambda: LambdaValue = new LambdaValue(params, body, ctx.scope, (args) => {
      if (args.length > params.length) throw new Error('#VALUE!');
      if (this._lambdaDepth >= MAX_LAMBDA_DEPTH) throw new Error('#NUM!');
      let scope = ctx.scope;
      params.forEach((name, i) => {
        scope = { name, value: args[i], parent: scope };
      });
      this._lambdaDepth++;
      try {
        return this._eval(body, { sheet: ctx.sheet, row: ctx.row, col: ctx.col, scope });
      } finally {
        this._lambdaDepth--;
      }
    });
    return lambda;
  }

  /** One-argument function that reads a reference range as its first cell and maps a computed array element by element. */
  private _firstCellFunction(args: Array<Node | null>, ctx: EvalCtx, fn: (v: unknown) => unknown): unknown {
    if (args.length !== 1 || args[0] === null) throw new Error('#VALUE!');
    const v = this._eval(args[0], ctx);
    if (v instanceof RefValue) {
      // Only the first cell is read (and depended on): the rest of the range may depend on this formula
      const first = this._deref(new RefValue(v.sheet, v.top, v.left, v.top, v.left));
      return fn(first instanceof RangeValue ? first.get(0, 0) : first);
    }
    // A computed array (an array constant, A1:A5>2) goes element by element
    if (v instanceof RangeValue) {
      this._count(v.values.length);
      return new RangeValue(
        v.values.map((x) => {
          try {
            return fn(x);
          } catch (e) {
            return toErrorCode(e);
          }
        }),
        v.rows,
        v.cols
      );
    }
    return fn(v);
  }

  /** Calls a registered value function with arguments that are already values (nodes are evaluated, an error in one is captured). */
  private _pureCall(name: string, parts: Array<unknown>, ctx: EvalCtx): unknown {
    const entry = this._functions.get(name)!;
    const values = parts.map((part) => {
      if (part instanceof Evaluated) return part.value ?? 0;
      if (part instanceof RangeValue) return part;
      if (part === null) return undefined;
      try {
        return this._value(part as Node, ctx) ?? 0; // a blank reads as 0
      } catch (e) {
        if (isControlError(e)) throw e;
        return new ArgumentError(toErrorCode(e));
      }
    });
    if (this._counts) this._count(callSteps(name, values));
    return fromJsArray(entry.fn!(this._functionContext(ctx), ...values) ?? 0);
  }

  private _functionContext(ctx: EvalCtx): FormulaContext {
    if (ctx.fctx) return ctx.fctx;
    const sheet = ctx.sheet;
    const rawOf = (cell: Pick<CellData, 'rawValue'> | undefined): unknown => {
      if (!cell) return undefined;
      const num = Number(cell.rawValue);
      return !isNaN(num) && cell.rawValue.trim() !== '' ? num : cell.rawValue;
    };
    ctx.fctx = {
      getCellValue: (ref: string) => {
        if (ref.includes(':') && !/[A-Z]/i.test(ref.charAt(0))) {
          // It's a key like "0:0"
          const { row, col } = parseKey(ref);
          return rawOf(this._cellAt(sheet, row, col)) ?? 0;
        }
        const coord = refToCoord(ref.replace(/\$/g, ''));
        return this._inPass('pure', () => this._readCell(sheet, coord.row, coord.col)) ?? 0;
      },
      getRangeValues: (startRef: string, endRef: string) => {
        const start = refToCoord(startRef);
        const end = refToCoord(endRef);
        const values: unknown[] = [];
        for (let r = Math.min(start.row, end.row); r <= Math.max(start.row, end.row); r++) {
          for (let c = Math.min(start.col, end.col); c <= Math.max(start.col, end.col); c++) {
            const cell = this._cellAt(sheet, r, c);
            if (cell) values.push(rawOf(cell));
          }
        }
        return values;
      },
      cell: { row: ctx.row, col: ctx.col },
      sheet: sheet.name,
    };
    return ctx.fctx;
  }

  // ─── Special forms and reference functions ──────────

  /** Functions that evaluate their arguments themselves: lazily, as references, or as lambdas. */
  private _special: Record<string, (args: Array<Node | null>, ctx: EvalCtx) => unknown> = {
    // COUNTBLANK counts empty cells and "" results; a whole column or row is counted at the size of
    // the grid, not just up to the content, and an error is not a blank
    COUNTBLANK: (args, ctx) => {
      if (args.length !== 1 || args[0] === null) throw new Error('#VALUE!');
      const v = this._eval(args[0], ctx);
      const blank = (x: unknown) => x === undefined || x === '';
      if (!(v instanceof RefValue)) {
        if (v instanceof RangeValue) this._count(v.values.length);
        return v instanceof RangeValue ? v.values.filter(blank).length : blank(v) ? 1 : 0;
      }
      let values: unknown;
      try {
        values = this._deref(v);
      } catch (e) {
        if (isControlError(e) || e instanceof RangeTooLargeError) throw e;
        return 0; // a cell holding an error is not blank
      }
      if (!(values instanceof RangeValue)) return blank(values) ? 1 : 0;
      let count = 0;
      for (const x of flattenDeep(values)) if (blank(x)) count++;
      return count + Math.max(0, v.rows * v.cols - values.rows * values.cols);
    },

    // CHOOSE and SWITCH return the chosen argument as it is, so a reference stays a reference
    // (OFFSET(CHOOSE(1, A1:A2, B1:B2), 0, 0)); an array index or expression goes element by element
    CHOOSE: (args, ctx) => {
      if (args.length < 2 || args[0] === null) throw new Error('#VALUE!');
      const index = this._value(args[0], ctx);
      if (index instanceof RangeValue) return this._pureCall('CHOOSE', [index, ...args.slice(1)], ctx);
      const i = Math.trunc(toNumber(index === undefined ? 0 : index));
      if (i < 1 || i >= args.length) throw new Error('#VALUE!');
      const chosen = args[i];
      return chosen === null ? 0 : this._eval(chosen, ctx);
    },
    SWITCH: (args, ctx) => {
      if (args.length < 3 || args[0] === null) throw new Error('#VALUE!');
      const value = this._value(args[0], ctx);
      if (value instanceof RangeValue) return this._pureCall('SWITCH', [new Evaluated(value), ...args.slice(1)], ctx);
      const hasDefault = (args.length - 1) % 2 === 1;
      const pairsEnd = args.length - (hasDefault ? 1 : 0);
      for (let i = 1; i < pairsEnd; i += 2) {
        const caseNode = args[i];
        const candidate = caseNode === null ? 0 : this._value(caseNode, ctx); // an omitted match is blank, i.e. 0
        if (candidate instanceof RangeValue) return this._pureCall('SWITCH', [new Evaluated(value), ...args.slice(1)], ctx);
        if (sameValue(value === undefined ? 0 : value, candidate === undefined ? 0 : candidate)) {
          const result = args[i + 1];
          return result === null ? 0 : this._eval(result, ctx);
        }
      }
      if (hasDefault) {
        const fallback = args[args.length - 1];
        return fallback === null ? 0 : this._eval(fallback, ctx);
      }
      throw new Error('#N/A');
    },

    // T(value) is the text itself or "" ; N(value) the number (TRUE is 1, anything else 0). Given a
    // reference range they read its first cell (not each cell); a computed array goes element by element
    T: (args, ctx) => this._firstCellFunction(args, ctx, (v) => {
      if (isErrorCode(v)) throw new Error(v);
      return typeof v === 'string' ? v : '';
    }),
    N: (args, ctx) => this._firstCellFunction(args, ctx, (v) => {
      if (isErrorCode(v)) throw new Error(v);
      if (typeof v === 'number') return v;
      return typeof v === 'boolean' ? (v ? 1 : 0) : 0;
    }),

    // ISREF sees the argument as a reference, and an invalid one (INDIRECT of a missing sheet,
    // 1/0) is just not a reference: FALSE, not an error
    ISREF: (args, ctx) => {
      if (args.length !== 1 || args[0] === null) throw new Error('#VALUE!');
      try {
        return this._eval(args[0], ctx) instanceof RefValue;
      } catch (e) {
        if (isControlError(e)) throw e;
        return false;
      }
    },

    // IF only evaluates the branch it returns, so guards like
    // =IF(A1=0, 0, 1/A1) don't raise errors from the untaken branch.
    IF: (args, ctx) => {
      if (args.length === 0 || args[0] === null) throw new Error('#VALUE!');
      const condition = this._value(args[0], ctx);
      if (isErrorCode(condition)) throw new Error(condition);
      // Excel defaults: omitted true branch → 0, omitted false branch → FALSE
      if (!(condition instanceof RangeValue)) {
        if (condition) return args[1] ? this._eval(args[1], ctx) : 0;
        return args[2] ? this._eval(args[2], ctx) : false;
      }
      // An array condition picks element by element; both branches are evaluated
      const branch = (node: Node | null | undefined, fallback: unknown) =>
        node ? this._elementValue(node, ctx) : fallback;
      const whenTrue = branch(args[1], 0);
      const whenFalse = branch(args[2], false);
      return broadcast([condition, new Tolerant(whenTrue), new Tolerant(whenFalse)], ([c, t, f]) => {
        const picked = toBoolean(c) ? t : f;
        return picked === undefined ? 0 : picked;
      });
    },

    // IFS evaluates conditions in order until one is true; only that
    // condition's value is evaluated. No true condition → #N/A.
    IFS: (args, ctx) => {
      if (args.length === 0 || args.length % 2 !== 0) throw new Error('#VALUE!');
      for (let i = 0; i < args.length; i += 2) {
        const condNode = args[i];
        const valueNode = args[i + 1];
        if (!condNode) throw new Error('#VALUE!');
        const condition = this._value(condNode, ctx);
        if (condition instanceof RangeValue) {
          // An array condition: from here on, every element takes the value of its first true condition
          const rest: unknown[] = [new Tolerant(condition), new Tolerant(valueNode ? this._elementValue(valueNode, ctx) : 0)];
          for (let j = i + 2; j < args.length; j += 2) {
            const c = args[j];
            const v = args[j + 1];
            if (!c) throw new Error('#VALUE!');
            rest.push(new Tolerant(this._elementValue(c, ctx)), new Tolerant(v ? this._elementValue(v, ctx) : 0));
          }
          return broadcast(
            rest,
            (elements) => {
              for (let k = 0; k < elements.length; k += 2) {
                const c = elements[k];
                if (isErrorCode(c)) throw new Error(c);
                if (toBoolean(c)) {
                  const v = elements[k + 1];
                  if (isErrorCode(v)) throw new Error(v);
                  return v ?? 0;
                }
              }
              throw new Error('#N/A');
            },
            false
          );
        }
        if (isErrorCode(condition)) throw new Error(condition);
        // An omitted value is 0
        if (condition) return valueNode ? this._eval(valueNode, ctx) : 0;
      }
      throw new Error('#N/A');
    },

    // IFERROR traps errors thrown by its first argument. The fallback is
    // evaluated only when it is used, so an error inside an unused fallback
    // (e.g. a #REF! left by a deleted row) can't surface.
    IFERROR: (args, ctx) => this._ifError(args, ctx, (code) => isErrorCode(code)),
    IFNA: (args, ctx) => this._ifError(args, ctx, (code) => code === '#N/A'),

    LET: (args, ctx) => {
      if (args.length < 3 || args.length % 2 === 0) throw new Error('#VALUE!');
      let scope = ctx.scope;
      for (let i = 0; i < args.length - 1; i += 2) {
        const nameNode = args[i];
        const valueNode = args[i + 1];
        if (!nameNode || nameNode.t !== 'name' || !valueNode) throw new Error('#VALUE!');
        const value = this._bindable(valueNode, { ...ctx, scope, fctx: undefined });
        scope = { name: foldCase(nameNode.name), value, parent: scope };
      }
      const body = args[args.length - 1];
      if (!body) throw new Error('#VALUE!');
      return this._eval(body, { ...ctx, scope, fctx: undefined });
    },

    LAMBDA: (args, ctx) => this._makeLambda(args, ctx),

    ROW: (args, ctx) => this._rowOrColumn(args, ctx, true),
    COLUMN: (args, ctx) => this._rowOrColumn(args, ctx, false),

    ROWS: (args, ctx) => this._shapeOf(args, ctx).rows,
    COLUMNS: (args, ctx) => this._shapeOf(args, ctx).cols,

    // INDEX(array, row, [column]): given a reference it returns a reference,
    // so A1:INDEX(A:A, 5) is a range.
    INDEX: (args, ctx) => {
      if (args.length < 2 || args.length > 3 || !args[0]) throw new Error('#VALUE!');
      let source = this._eval(args[0], ctx);
      const num = (node: Node | null | undefined): number | undefined => {
        if (!node) return undefined;
        const v = this._value(node, ctx);
        if (v instanceof RangeValue) throw new Error('#VALUE!');
        return Math.trunc(toNumber(v));
      };
      let rowNum = num(args[1]);
      let colNum = num(args[2]);
      // A cell that holds several values is indexed into
      if (source instanceof RefValue && source.isCell) {
        try {
          const held = this._deref(source);
          if (held instanceof RangeValue) source = held;
        } catch (e) {
          // The cell's error only matters if its value is used; as a reference it is fine
          if (isControlError(e)) throw e;
        }
      }
      const array = source instanceof RefValue ? source : asArray(source);
      // A single index into a row (or column) picks along it
      if (args.length === 2 && array.rows === 1 && array.cols > 1) {
        colNum = rowNum;
        rowNum = 1;
      }
      const r = rowNum ?? 0;
      const c = colNum ?? (array.cols === 1 ? 1 : args.length === 2 ? 1 : 0);
      if (r < 0 || c < 0 || r > array.rows || c > array.cols) throw new Error('#REF!');
      if (source instanceof RefValue) {
        const top = r === 0 ? source.top : source.top + r - 1;
        const bottom = r === 0 ? source.bottom : top;
        const left = c === 0 ? source.left : source.left + c - 1;
        const right = c === 0 ? source.right : left;
        // All rows of a whole column are still a whole column (and are read like one)
        const whole =
          (r === 0 && source.whole === 'cols') || (c === 0 && source.whole === 'rows') ? source.whole : null;
        return this._makeRef(source.sheet, top, left, bottom, right, whole, whole !== null);
      }
      const arr = array as RangeValue;
      if (r === 0 && c === 0) return arr;
      if (r === 0) return RangeValue.column(arr.getCol(c - 1));
      if (c === 0) return RangeValue.row(arr.getRow(r - 1));
      const value = arr.get(r - 1, c - 1);
      if (isErrorCode(value)) throw new Error(value);
      return value;
    },

    // OFFSET(reference, rows, cols, [height], [width])
    OFFSET: (args, ctx) => {
      if (args.length < 3 || args.length > 5 || !args[0]) throw new Error('#VALUE!');
      const base = this._eval(args[0], ctx);
      if (!(base instanceof RefValue)) throw new Error('#VALUE!');
      const num = (node: Node | null | undefined, fallback: number): number => {
        if (!node) return fallback;
        const v = this._value(node, ctx);
        if (v instanceof RangeValue) throw new Error('#VALUE!');
        return Math.trunc(toNumber(v));
      };
      const top = base.top + num(args[1], 0);
      const left = base.left + num(args[2], 0);
      const height = num(args[3], base.rows);
      const width = num(args[4], base.cols);
      if (height === 0 || width === 0) throw new Error('#REF!');
      const bottom = top + height + (height > 0 ? -1 : 1);
      const right = left + width + (width > 0 ? -1 : 1);
      // A whole column moved sideways (or a whole row moved up or down) is still whole
      const whole =
        (base.whole === 'cols' && top === base.top && height === base.rows) ||
        (base.whole === 'rows' && left === base.left && width === base.cols)
          ? base.whole
          : null;
      return this._makeRef(
        base.sheet,
        Math.min(top, bottom),
        Math.min(left, right),
        Math.max(top, bottom),
        Math.max(left, right),
        whole,
        whole !== null
      );
    },

    // INDIRECT(text): the reference the text spells out
    INDIRECT: (args, ctx) => {
      if (args.length < 1 || args.length > 2 || !args[0]) throw new Error('#VALUE!');
      const text = this._value(args[0], ctx);
      if (text instanceof RangeValue || text === undefined) throw new Error('#REF!');
      let ast: Node;
      try {
        ast = this._parse('=' + toText(text));
      } catch {
        throw new Error('#REF!');
      }
      if (ast.t !== 'ref' && ast.t !== 'name' && ast.t !== 'struct' && !(ast.t === 'bin' && ast.op === ':')) throw new Error('#REF!');
      let ref: unknown;
      try {
        ref = this._eval(ast, { sheet: ctx.sheet, row: ctx.row, col: ctx.col, scope: null });
      } catch (e) {
        if (isControlError(e)) throw e;
        throw new Error('#REF!');
      }
      if (!(ref instanceof RefValue)) throw new Error('#REF!');
      return ref;
    },

    // MAP(array1, [array2, ...], lambda)
    MAP: (args, ctx) => {
      if (args.length < 2) throw new Error('#VALUE!');
      const lambda = this._lambdaArg(args[args.length - 1], ctx);
      const arrays = args.slice(0, -1).map((a) => (a ? this._value(a, ctx) : undefined));
      return broadcast(arrays.map((a) => new Tolerant(a)), (elements) => this._deref(lambda.call(elements)), false);
    },

    // REDUCE(initial, array, lambda(accumulator, value))
    REDUCE: (args, ctx) => {
      if (args.length !== 3) throw new Error('#VALUE!');
      const lambda = this._lambdaArg(args[2], ctx);
      let acc = args[0] ? this._value(args[0], ctx) : undefined;
      const array = args[1] ? this._value(args[1], ctx) : undefined;
      const held = this._live;
      for (const v of asArray(array).values) {
        this._checkDeadline();
        acc = this._deref(lambda.call([acc, v]));
        // The one before it is gone
        this._live = held + (acc instanceof RangeValue && this._maxBytes < Infinity ? arrayBytes(acc) : 0);
      }
      return acc;
    },

    GROUPBY: (args, ctx) => this._groupBy(args, ctx, false),
    PIVOTBY: (args, ctx) => this._groupBy(args, ctx, true),
    GETPIVOTDATA: (args, ctx) => this._getPivotData(args, ctx),

    TABLE: (args, ctx) => this._dataTable(args, ctx),

    BYROW: (args, ctx) => this._byVector(args, ctx, true),
    BYCOL: (args, ctx) => this._byVector(args, ctx, false),
  };

  private _lambdaArg(node: Node | null, ctx: EvalCtx): LambdaValue {
    const value = node ? this._eval(node, ctx) : undefined;
    if (!(value instanceof LambdaValue)) throw new Error('#VALUE!');
    return value;
  }

  /**
   * GROUPBY(row_fields, values, function, [field_headers], [total_depth], [sort_order], [filter_array], [field_relationship])
   * PIVOTBY(row_fields, col_fields, values, function, [field_headers], [row_total_depth], [row_sort_order],
   *   [col_total_depth], [col_sort_order], [filter_array], [relative_to])
   */
  private _groupBy(args: Array<Node | null>, ctx: EvalCtx, pivot: boolean): unknown {
    const required = pivot ? 4 : 3;
    if (args.length < required || args.length > (pivot ? 11 : 8)) throw new Error('#VALUE!');
    if (args.slice(0, required).includes(null)) throw new Error('#VALUE!');
    const value = (i: number): unknown => (args[i] ? this._value(args[i]!, ctx) : undefined);
    const array = (i: number): RangeValue => asArray(value(i));
    const whole = (i: number): number | undefined => numberList(value(i))?.[0];
    const at = pivot ? 1 : 0;
    const rowFields = array(0);
    const colFields = pivot ? array(1) : null;
    const values = array(1 + at);
    const filter = value(pivot ? 9 : 6);
    const relationship = pivot ? 0 : (whole(7) ?? 0);
    if (relationship !== 0 && relationship !== 1) throw new Error('#VALUE!');
    return computeGroups({
      rowFields,
      colFields,
      values,
      ...this._aggregateFunctions(value(2 + at)),
      headers: whole(3 + at),
      rowTotals: whole(4 + at),
      rowSort: numberList(value(5 + at)),
      colTotals: pivot ? whole(7) : undefined,
      colSort: pivot ? numberList(value(8)) : undefined,
      filter: filter === undefined ? undefined : asArray(filter),
      flat: relationship === 1,
      relativeTo: pivot ? (whole(10) ?? 0) : 2,
      words: this._conventions.locale.totals ?? { total: 'Total', grandTotal: 'Grand Total' },
      check: () => this._checkDeadline(),
    });
  }

  /** The functions of GROUPBY / PIVOTBY: one, or a row or column of them, with or without names for them beside. */
  private _aggregateFunctions(given: unknown): Pick<GroupRequest, 'functions' | 'stacked' | 'labelled'> {
    const array = asArray(given);
    // Which way the functions go shows in the second element: a function, or the first one's name
    const stacked = array.cols === 1 ? array.rows > 1 && array.get(1, 0) instanceof LambdaValue : !(array.get(0, 1) instanceof LambdaValue);
    const count = stacked ? array.rows : array.cols;
    const breadth = stacked ? array.cols : array.rows;
    if (breadth > 2) throw new Error('#VALUE!');
    const cell = (i: number, j: number) => (stacked ? array.get(i, j) : array.get(j, i));
    const functions = Array.from({ length: count }, (_, i): AggregateFunction => {
      const fn = cell(i, 0);
      if (!(fn instanceof LambdaValue)) throw new Error(isErrorCode(fn) ? fn : '#VALUE!');
      return {
        label: breadth === 2 ? toText(cell(i, 1)) : (fn.builtin ?? 'CUSTOM'),
        wantsTotal: fn.params.length > 1,
        call: (values, total) => {
          try {
            const result = this._deref(fn.call(total ? [values, total] : [values]));
            return result instanceof LambdaValue ? functionError(result, '#CALC!') : result;
          } catch (e) {
            if (isControlError(e)) throw e;
            return toErrorCode(e);
          }
        },
      };
    });
    return { functions, stacked, labelled: breadth === 2 };
  }

  /** GETPIVOTDATA(data_field, pivot_table, [field, item]...) over what a GROUPBY or PIVOTBY formula shows. */
  private _getPivotData(args: Array<Node | null>, ctx: EvalCtx): unknown {
    if (args.length < 2 || args.length % 2 !== 0 || !args[0] || !args[1]) throw new Error('#VALUE!');
    const field = toText(this._value(args[0], ctx));
    const ref = this._eval(args[1], ctx);
    if (!(ref instanceof RefValue)) throw new Error('#REF!');
    // Any cell of the pivot table will do: the formula is where the cell spilled from. It may not have
    // been computed yet; this cell is then computed again once it has spilled, as a reader of the cell.
    const at = cellId(ref.sheet, ref.top, ref.left);
    const id = this._spillAnchor(at);
    const [row, col] = [idRow(id), idCol(id)];
    this._trackCell(at);
    this._trackCell(id);
    const raw = this._cellAt(ref.sheet, row, col)?.rawValue ?? '';
    if (!raw.startsWith('=')) throw new Error('#REF!');
    const { full } = this._pull(id, ref.sheet, row, col, raw);
    if (!full?.layout) throw new Error('#REF!');
    const wanted: Array<{ field: string; item: unknown }> = [];
    for (let i = 2; i < args.length; i += 2) {
      if (!args[i] || !args[i + 1]) throw new Error('#VALUE!');
      wanted.push({ field: toText(this._value(args[i]!, ctx)), item: this._value(args[i + 1]!, ctx) });
    }
    const found = pivotCell(full.layout, field, wanted);
    if (!found) throw new Error('#REF!');
    const result = full.get(found.row, found.col);
    if (isErrorCode(result)) throw new Error(result);
    return result;
  }

  /**
   * The array a formula gives, computed without writing anything (a preview,
   * a chart's values); an error as its code. Formula cells are read as they
   * were last computed. With `blanks`, empty cells are `undefined` in it and
   * not 0, which they are in a cell that shows them. `at` is the cell the
   * formula is in, for ROW() and COLUMN().
   */
  evaluateArray(rawValue: string, sheet?: string, { blanks = false, at = { row: 0, col: 0 } } = {}): RangeValue | string {
    const s = this._sheet(sheet);
    const result = this._inPass('pure', () => this._deferring(null, () => this._computeExpression(rawValue, s, at.row, at.col, blanks)), true);
    return result.full ?? result.error ?? asArray(result.value);
  }

  /** The number formats of the pivot tables of a sheet, by the key of their formula's cell. Only `display.ts` reads them. */
  setSpillFormats(formats: ReadonlyMap<string, SpillFormats>, sheet?: string): void {
    const s = this._sheet(sheet);
    if (formats.size > 0) this._spillFormats.set(s.id, formats);
    else this._spillFormats.delete(s.id);
  }

  /** The number format a pivot table gives one of its cells. */
  spillFormat(key: string, sheet?: string): NumberFormatOptions | undefined {
    if (this._spillFormats.size === 0) return undefined;
    const s = this._sheet(sheet);
    const formats = this._spillFormats.get(s.id);
    const anchor = formats && (s.data.get(key)?.spilledFrom ?? key);
    const own = anchor === undefined ? undefined : formats!.get(anchor);
    const found = own && this.arrayLayout(anchor!, sheet);
    if (!found) return undefined;
    const from = parseKey(anchor!);
    const cell = parseKey(key);
    return layoutFormat(found.layout, own, cell.row - from.row, cell.col - from.col) ?? undefined;
  }

  /**
   * What the rows and columns of the GROUPBY or PIVOTBY result around a cell
   * are, with the key of the formula's cell. Null when the cell shows none.
   */
  arrayLayout(key: string, sheet?: string): { anchor: string; layout: ArrayLayout } | null {
    const s = this._sheet(sheet);
    const anchor = s.data.get(key)?.spilledFrom ?? key;
    const { row, col } = parseKey(anchor);
    const layout = this._results.get(cellId(s, row, col))?.full?.layout;
    return layout ? { anchor, layout } : null;
  }

  private _byVector(args: Array<Node | null>, ctx: EvalCtx, byRow: boolean): unknown {
    if (args.length !== 2 || !args[0]) throw new Error('#VALUE!');
    const lambda = this._lambdaArg(args[1], ctx);
    // Over a reference every row/column handed to the lambda is itself a reference (so N(row) reads
    // its first cell and ISREF(row) is TRUE, as in Excel). The source is not read up front: the
    // whole range is registered as a dependency, and only what the lambda reads is evaluated.
    const first = this._eval(args[0], ctx);
    const ref = first instanceof RefValue && !first.whole ? first : undefined;
    let array: RangeValue | undefined;
    let count: number;
    if (ref) {
      this._trackRange(ref.sheet, ref.top, ref.left, ref.bottom, ref.right);
      count = byRow ? ref.rows : ref.cols;
    } else {
      array = asArray(this._deref(first));
      count = byRow ? array.rows : array.cols;
    }
    const source = array && (byRow ? array : transpose(array));
    if (source) this._live += 24 * source.values.length;
    const results: unknown[] = [];
    for (let r = 0; r < count; r++) {
      const vector: unknown = ref
        ? byRow
          ? new RefValue(ref.sheet, ref.top + r, ref.left, ref.top + r, ref.right, null, true)
          : new RefValue(ref.sheet, ref.top, ref.left + r, ref.bottom, ref.left + r, null, true)
        : byRow
          ? RangeValue.row(source!.getRow(r))
          : RangeValue.column(source!.getRow(r));
      try {
        let value = this._deref(lambda.call([vector]));
        // One value per row: a 1×1 array is that value
        if (value instanceof RangeValue && value.values.length === 1) value = value.values[0];
        results.push(value instanceof LambdaValue ? functionError(value, '#CALC!') : value);
      } catch (e) {
        if (isControlError(e)) throw e;
        results.push(toErrorCode(e));
      }
    }
    return byRow ? RangeValue.column(results) : RangeValue.row(results);
  }

  private _ifError(args: Array<Node | null>, ctx: EvalCtx, handles: (code: string) => boolean): unknown {
    if (args.length < 1 || args.length > 2) throw new Error('#VALUE!');
    // An omitted value is 0
    if (!args[0]) return 0;
    const fallback = () => (args[1] ? this._eval(args[1], ctx) : '');
    let value: unknown;
    try {
      value = this._eval(args[0], ctx);
      // A reference to one cell: reading it is what can fail
      if (value instanceof RefValue && value.isCell) value = this._deref(value);
    } catch (e) {
      if (isControlError(e)) throw e;
      if (!handles(toErrorCode(e))) throw e;
      return fallback();
    }
    if (value instanceof RefValue) value = this._deref(value);
    if (isErrorCode(value)) return handles(value) ? fallback() : value;
    if (value instanceof RangeValue) this._count(value.values.length);
    if (value instanceof RangeValue && value.values.some((v) => isErrorCode(v) && handles(v))) {
      // A fallback that fails only fails the elements that needed it
      let replacement: unknown;
      try {
        replacement = this._deref(fallback());
      } catch (e) {
        if (isControlError(e)) throw e;
        replacement = toErrorCode(e);
      }
      return broadcast([value, new Tolerant(replacement)], ([v, f]) => (isErrorCode(v) && handles(v) ? f : v), false);
    }
    return value;
  }

  private _rowOrColumn(args: Array<Node | null>, ctx: EvalCtx, row: boolean): unknown {
    if (args.length > 1) throw new Error('#VALUE!');
    if (args.length === 0 || !args[0]) return (row ? ctx.row : ctx.col) + 1;
    const ref = this._eval(args[0], ctx);
    if (!(ref instanceof RefValue)) throw new Error('#VALUE!');
    if (ref.isCell) return (row ? ref.top : ref.left) + 1;
    this._count(row ? ref.rows : ref.cols);
    if (row) return RangeValue.column(Array.from({ length: ref.rows }, (_, i) => ref.top + i + 1));
    return RangeValue.row(Array.from({ length: ref.cols }, (_, i) => ref.left + i + 1));
  }

  private _shapeOf(args: Array<Node | null>, ctx: EvalCtx): { rows: number; cols: number } {
    if (args.length !== 1 || !args[0]) throw new Error('#VALUE!');
    const value = this._eval(args[0], ctx);
    if (value instanceof RefValue) {
      if (!value.isCell) return value;
      // One cell: an array kept in it counts with its own size
      const inner = this._deref(value);
      return inner instanceof RangeValue ? inner : { rows: 1, cols: 1 };
    }
    if (value instanceof RangeValue) return value;
    return { rows: 1, cols: 1 };
  }

  private _registerBuiltins(now: (() => number) | undefined): void {
    const registrar: Registrar = {
      def: (name, spec, fn, opts) => {
        this._functions.set(name, { fn, ...parseKinds(spec), arity: opts?.arity, volatile: opts?.volatile });
        if (opts?.volatile) this._volatileNames.add(name);
      },
      agg: (name, fn, opts) => {
        this._functions.set(name, { agg: fn, kinds: [], repeat: ['a'], propagate: opts?.propagate, allValues: opts?.allValues, total: opts?.total });
      },
    };
    registerPureBuiltins(registrar, now);

    // ADDRESS(row, column, [abs], [a1], [sheet]): the text of a cell reference
    registrar.def('ADDRESS', 'nnnnt', (_ctx, row, col, abs?, _a1?, sheet?) => {
      const r = Math.trunc(toNumber(row));
      const c = Math.trunc(toNumber(col));
      if (r < 1 || c < 1 || r > MAX_ROWS || c > MAX_COLS) throw new Error('#VALUE!');
      const mode = abs === undefined ? 1 : Math.trunc(toNumber(abs));
      if (mode < 1 || mode > 4) throw new Error('#VALUE!');
      const rowAbs = mode === 1 || mode === 2 ? '$' : '';
      const colAbs = mode === 1 || mode === 3 ? '$' : '';
      const prefix = sheet === undefined || sheet === '' ? '' : sheetPrefix(toText(sheet));
      return `${prefix}${colAbs}${colToLetter(c - 1)}${rowAbs}${r}`;
    });

    // The engine's own IF / IFERROR handle laziness; these keep the names registered
    for (const name of Object.keys(this._special)) {
      if (!this._functions.has(name)) this._functions.set(name, { kinds: [], repeat: ['a'], fn: () => 0 });
    }
  }
}

function reachOf(spills: ReadonlyMap<number, Size>): SpillReach {
  const reach = { rows: 0, rowsBy: -1, rowsNext: 0, cols: 0, colsBy: -1, colsNext: 0 };
  for (const [anchor, spill] of spills) {
    const rows = idRow(anchor) + spill.rows;
    const cols = idCol(anchor) + spill.cols;
    if (rows > reach.rows) {
      reach.rowsNext = reach.rows;
      reach.rows = rows;
      reach.rowsBy = anchor;
    } else if (rows > reach.rowsNext) {
      reach.rowsNext = rows;
    }
    if (cols > reach.cols) {
      reach.colsNext = reach.cols;
      reach.cols = cols;
      reach.colsBy = anchor;
    } else if (cols > reach.colsNext) {
      reach.colsNext = cols;
    }
  }
  return reach;
}

/** A cell read as if it held `value`: written as text where that reads back as the same value. */
function replacement(at: { sheet: EngineSheet; row: number; col: number }, value: unknown): Replacement {
  if (value === undefined) return { ...at, cell: { rawValue: '' } };
  const text = typeof value === 'boolean' ? String(value).toUpperCase() : String(value);
  const plain = !(value instanceof RangeValue) && text[0] !== '=' && Object.is(literalValue(text), value);
  return plain ? { ...at, cell: { rawValue: text } } : { ...at, cell: { rawValue: '=' }, value };
}

/** A value as `cellValue()` reports it: errors as `{ error }`, arrays as `CellArray`, blank as null. */
function toCellValue(value: unknown): CellValue {
  if (value === undefined || value === null) return null;
  if (typeof value === 'number') {
    if (Number.isNaN(value)) return { error: '#VALUE!' };
    return Number.isFinite(value) ? value : { error: '#NUM!' };
  }
  if (typeof value === 'boolean') return value;
  if (typeof value === 'string') return isErrorCode(value) ? { error: value } : value;
  if (value instanceof RangeValue) return toCellArray(value);
  return { error: '#VALUE!' };
}

/** An array a host function returned, copied: the host may go on changing its own, and what is known of the values here is kept with them. */
function ownArray(value: unknown): unknown {
  if (Array.isArray(value)) return value.slice();
  if (!(value instanceof RangeValue)) return value;
  const copy = new RangeValue(value.values.slice(), value.rows, value.cols);
  copy.layout = value.layout;
  return copy;
}

/**
 * A plain JS array returned by a (custom) function as an array value: an
 * array of arrays is a table of rows, a flat array a column.
 */
function fromJsArray(value: unknown): unknown {
  if (!Array.isArray(value) || value.length === 0) return value;
  if (value.every((row) => Array.isArray(row))) {
    const rows = value as unknown[][];
    const cols = Math.max(1, ...rows.map((row) => row.length));
    const values: unknown[] = [];
    for (const row of rows) {
      for (let c = 0; c < cols; c++) values.push(c < row.length ? row[c] : undefined);
    }
    return new RangeValue(values, rows.length, cols);
  }
  return RangeValue.column(value);
}

/** An error bound to a LET name or LAMBDA parameter, thrown when the name is used. */
class BoundError {
  constructor(readonly code: string) {}
}

/** Marks a broadcast argument that is passed whole to every call instead of element by element. */
class Scalar {
  constructor(readonly value: unknown) {}
}

/** Marks a broadcast argument whose elements may be errors without failing the element. */
class Tolerant {
  constructor(readonly value: unknown) {}
}

/** Bytes a new text takes beside its characters */
const TEXT_IN_ARRAY = 40;

/** Forget the ranges kept for a what-if evaluation. */
function dropTemplates(reach: Reach): void {
  reach.ranges.clear();
  reach.bytes = 0;
}

/** Apply a function of one scalar to a value, element by element for arrays. */
function mapValue(value: unknown, fn: (v: unknown) => unknown): unknown {
  if (value instanceof LambdaValue) throw new Error(functionError(value));
  if (!(value instanceof RangeValue)) return fn(value);
  return broadcast([value], ([v]) => mapValue(v, fn));
}

/**
 * Call `fn` for every element position of the array arguments and collect
 * the results into an array. Arguments with one row (or column) repeat along
 * that axis; where an argument has no element, the result is #N/A. An error
 * element makes that result the error (unless the argument is `Tolerant`),
 * and an error thrown by `fn` becomes that element's value.
 */
/** A value already computed, passed where an argument node is expected. */
class Evaluated {
  constructor(readonly value: unknown) {}
}

function broadcast(args: unknown[], fn: (elements: unknown[]) => unknown, propagateErrors = true): RangeValue {
  let rows = 1;
  let cols = 1;
  const sources = args.map((a) => {
    const tolerant = a instanceof Tolerant;
    const value = tolerant ? (a as Tolerant).value : a;
    if (value instanceof RangeValue) {
      rows = Math.max(rows, value.rows);
      cols = Math.max(cols, value.cols);
    }
    return { value, tolerant };
  });
  // Two arrays that fit can make one that does not (a column plus a row)
  checkArraySize(rows, cols);
  const values: unknown[] = new Array(rows * cols);
  const elements: unknown[] = new Array(args.length);
  let nestedCells = 0;
  // Bytes of the texts made so far, and up to where there was room for them
  let texts = 0;
  let checked = 1e6;
  for (let r = 0; r < rows; r++) {
    for (let c = 0; c < cols; c++) {
      tick(1 + sources.length);
      let error: string | undefined;
      for (let i = 0; i < sources.length; i++) {
        const { value, tolerant } = sources[i];
        let element: unknown = value;
        if (value instanceof RangeValue) {
          const rr = value.rows === 1 ? 0 : r;
          const cc = value.cols === 1 ? 0 : c;
          element = rr < value.rows && cc < value.cols ? value.get(rr, cc) : '#N/A';
        }
        if (propagateErrors && !tolerant && error === undefined && isErrorCode(element)) error = element;
        elements[i] = element;
      }
      if (error !== undefined) {
        values[r * cols + c] = error;
        continue;
      }
      try {
        const result = fn(elements.slice());
        values[r * cols + c] = result instanceof LambdaValue ? functionError(result, '#CALC!') : result;
        // A call per element may each return an array: bound what all of them hold together
        if (result instanceof RangeValue) nestedCells += result.rows * result.cols;
        else if (typeof result === 'string' && (texts += TEXT_IN_ARRAY + 2 * result.length) > checked) {
          room(8 * rows * cols + texts);
          checked = texts + 1e6;
        }
      } catch (e) {
        if (isControlError(e)) throw e;
        // An error takes many times longer than a value
        tick(30);
        values[r * cols + c] = toErrorCode(e);
      }
      if (nestedCells > MAX_ARRAY_CELLS) throw new Error('#NUM!');
    }
  }
  return new RangeValue(values, rows, cols);
}
