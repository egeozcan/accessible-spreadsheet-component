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
import type { StructureChange } from '../utils/references.js';

export interface CellDelta {
  id: string;
  before: string;
  after: string;
  formatBefore?: CellFormat;
  formatAfter?: CellFormat;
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
  range: SelectionRange;
  /** Column -> displayed values to keep (`''` keeps blank cells) */
  criteria: Map<number, Set<string>>;
  /**
   * Rows hidden as of when the filter was last applied. Editing a cell
   * doesn't re-filter (as in Excel): rows only hide or reappear when the
   * filter is changed or reapplied.
   */
  hidden: Set<number>;
}

/** State of the open filter menu. */
export interface FilterMenuState {
  col: number;
  /** The column's distinct displayed values, in ascending sort order; `''` is (Blanks) */
  values: string[];
  /** Values that are checked */
  checked: Set<string>;
  search: string;
  /** Index of the list item with the roving tab stop (0 = Select all) */
  focus: number;
  /** What each value shows the reader, where that differs from the value (a locale's numbers) */
  labels?: Map<string, string>;
}

/**
 * One sheet of the workbook. For the sheet being shown only `id`, `uid`,
 * `name`, `protection` and `objects` are current: its data and view live in the
 * component's own fields (`_internalData`, `rows`, `_filter`, ...) and are
 * stored here when another sheet is shown.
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
  filter: FilterState | null;
  cfRules: readonly ConditionalFormatRule[];
  /** Tables, pivots, charts and sparklines; immutable, replaced on every change (`_setSheetObjects()`) */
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
    filter: null,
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
   * Filter before/after. On its own (no deltas, structure or sort), the
   * batch is a filter change; structure batches carry it when they move the filter.
   */
  filter?: { before: FilterState | null; after: FilterState | null };
  /**
   * Conditional-format rules before/after. On its own, the batch is a rule
   * change; structure batches carry it when they move or drop rules.
   */
  conditional?: { before: readonly ConditionalFormatRule[]; after: readonly ConditionalFormatRule[] };
}
