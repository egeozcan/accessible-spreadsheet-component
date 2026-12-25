/**
 * Internal state types for `<y11n-spreadsheet>` shared between the component
 * and its extracted grid helpers (`workbook-codec`, `presence`, `collab-history`).
 */
import type {
  CellCoord,
  CellData,
  CellFormat,
  ConditionalFormatRule,
  DataChangeOperation,
  GridData,
  SelectionRange,
  SheetProtection,
  SortDetail,
} from '../types.js';
import type { OperationsBatch } from '../collab/batch.js';
import { NO_OBJECTS, type SheetObjects } from '../sheet-objects.js';
import type { LineRange } from '../utils/line-ranges.js';
import type { StructureChange } from '../utils/references.js';

export interface CellDelta {
  id: string;
  before: string;
  after: string;
  formatBefore?: CellFormat;
  formatAfter?: CellFormat;
}

/**
 * A cell write for `_buildCellBatch`. `format: undefined` leaves the cell's
 * format alone, `null` clears it, and an object replaces it.
 */
export interface CellUpdate {
  id: string;
  value: string;
  format?: CellFormat | null;
}

export interface SelectionSnapshot {
  anchor: CellCoord;
  head: CellCoord;
  /** Active-cell override (whole-row/column selections); null when it follows the head */
  active: CellCoord | null;
}

/** Whole-cell before/after state for a row/column insertion or deletion. */
export interface StructureCellDelta {
  id: string;
  before?: CellData;
  after?: CellData;
}

export interface StructureBatch {
  change: StructureChange;
  cells: StructureCellDelta[];
  /** Formulas on other sheets that refer to the changed sheet, rewritten with it */
  others?: Array<{ sheetId: number; id: string; before: string; after: string }>;
  /** Conditional-format rules of other sheets whose formulas refer to the changed sheet */
  otherRules?: Array<{
    sheetId: number;
    before: readonly ConditionalFormatRule[];
    after: readonly ConditionalFormatRule[];
  }>;
  /**
   * Defined names whose formula the change rewrites, with the formula before
   * and after and the sheet the name was based on. Undo and redo only touch a
   * name that still has that formula and that sheet.
   */
  names?: Array<{ name: string; sheet: string; before: string; after: string }>;
  /** Objects of this sheet that move, and of other sheets whose formulas refer to it */
  objects?: Array<{ sheetId: number; before: SheetObjects; after: SheetObjects }>;
  rowsBefore: number;
  colsBefore: number;
  rowsAfter: number;
  colsAfter: number;
  /** Custom column widths before/after, when columns with custom widths move */
  colWidths?: { before: Map<number, number>; after: Map<number, number> };
  /** Row heights set by hand and hidden lines before/after, when they move */
  rowHeights?: { before: ReadonlyMap<number, number>; after: ReadonlyMap<number, number> };
  hidden?: { axis: 'row' | 'col'; before: readonly LineRange[]; after: readonly LineRange[] };
}

/** A column width change; `null` is the default width (`--ls-cell-width`). */
export interface WidthDelta {
  col: number;
  before: number | null;
  after: number | null;
}

/** Whole-cell before/after state for a sort, plus what was sorted. */
export interface SortBatch {
  detail: Omit<SortDetail, 'source'>;
  cells: StructureCellDelta[];
  /** The rows sorted, ascending, and for each the row its content came from (`SortOperation`) */
  targets: number[];
  order: number[];
}

/**
 * A filter: its range (the first row is the header), the displayed values
 * each filtered column keeps, and the rows it hides. Treated as immutable:
 * every change builds a new one, so undo can hold on to old states.
 */
export interface FilterState {
  /** Id of the table it filters, or null for the one on a plain range */
  table: string | null;
  range: SelectionRange;
  /** Column -> displayed values to keep (`''` keeps blank cells) */
  criteria: Map<number, Set<string>>;
  /**
   * Rows hidden as of when the filter was last applied. Editing a cell
   * doesn't re-filter (as in Excel): rows only hide or reappear when the
   * filter is changed or reapplied.
   */
  hidden: ReadonlySet<number>;
}

/**
 * One sheet of the workbook. For the sheet being shown the cells, size,
 * frozen panes, column widths, conditional formats and view live in the
 * component's own fields (`_internalData`, `rows`, `_cfRules`, ...) and are
 * stored here when another sheet is shown. Everything else (`protection`,
 * `filters`, `objects`, row heights, hidden lines, default sizes) is always
 * current here.
 */
export interface SheetState {
  /** Internal per-instance number (batches, tabs); `uid` is the public, stable id. */
  id: number;
  uid: string;
  name: string;
  /** Sheet protection (`setSheetProtection()`); null when the sheet is not protected */
  protection: SheetProtection | null;
  data: GridData;
  rows: number;
  cols: number;
  frozenRows: number;
  frozenCols: number;
  colWidths: Map<number, number>;
  /** Row heights set by hand, in px; immutable, replaced on every change */
  rowHeights: ReadonlyMap<number, number>;
  /** Rows and columns hidden by hand; immutable like the heights */
  hiddenRows: readonly LineRange[];
  hiddenCols: readonly LineRange[];
  /** Sizes in px of the rows and columns without their own; null for the grid's (`--ls-cell-height`, `--ls-cell-width`) */
  defaultRowHeight: number | null;
  defaultColWidth: number | null;
  /** Its filters (`grid/filters.ts`); immutable, replaced on every change */
  filters: readonly FilterState[];
  cfRules: readonly ConditionalFormatRule[];
  /** Tables, charts, merges and the other kinds; immutable, replaced on every change (`_setSheetObjects()`) */
  objects: SheetObjects;
  selection: SelectionSnapshot;
  scrollTop: number;
  scrollLeft: number;
  /** A local sheet's cells are never stored in the workbook (`AddSheetOptions.local`) */
  local: boolean;
  /** Host data saved with the sheet */
  meta?: Record<string, unknown>;
}

export function newSheetState(id: number, uid: string, name: string, data: GridData, rows: number, cols: number): SheetState {
  const origin = { row: 0, col: 0 };
  return {
    id,
    uid,
    name,
    protection: null,
    data,
    rows,
    cols,
    frozenRows: 0,
    frozenCols: 0,
    colWidths: new Map(),
    rowHeights: new Map(),
    hiddenRows: [],
    hiddenCols: [],
    defaultRowHeight: null,
    defaultColWidth: null,
    filters: [],
    cfRules: [],
    objects: NO_OBJECTS,
    selection: { anchor: origin, head: origin, active: null },
    scrollTop: 0,
    scrollLeft: 0,
    local: false,
  };
}

export interface CommandBatch {
  /** The sheet the batch changes (set when it is recorded) */
  sheetId?: number;
  /** The sheet that was shown when a change of another one was made (a slicer there): undo shows it, not the one changed */
  shows?: number;
  /** Its number in the order batches were recorded in */
  n?: number;
  /** The transaction emitted when it was last applied (`rejectTransaction()` finds it by this) */
  txId?: string;
  deltas: CellDelta[];
  selectionBefore: SelectionSnapshot;
  selectionAfter: SelectionSnapshot;
  operation: DataChangeOperation;
  /** Set for row/column insertions and deletions, which replace whole cells */
  structure?: StructureBatch;
  /** Set for commands on tables, pivots, charts and sparklines; the batch then has no deltas */
  commands?: OperationsBatch;
  /** Set for sorts, which move whole cells */
  sort?: SortBatch;
  /** Set for column width changes, which touch no cells */
  widths?: WidthDelta[];
  /**
   * The sheet's filters before/after. On its own (no deltas, structure or
   * sort), the batch is a change of a filter; structure batches carry it when
   * they move filters, and those of commands when a table took its filter
   * with it.
   */
  filter?: { before: readonly FilterState[]; after: readonly FilterState[] };
  /**
   * Conditional-format rules before/after. On its own, the batch is a rule
   * change; structure batches carry it when they move or drop rules.
   */
  conditional?: { before: readonly ConditionalFormatRule[]; after: readonly ConditionalFormatRule[] };
}
