import type { Operation, Transaction } from './collab/operation-types.js';

export { formatGeneral, formatNumber } from './formats/number.js';
export { dateSerialToDate, dateToSerial } from './utils/date-serial.js';

/**
 * A zero-indexed cell coordinate.
 * (0, 0) corresponds to cell A1.
 */
export interface CellCoord {
  /** 0-indexed row number (0 = row 1) */
  row: number;
  /** 0-indexed column number (0 = column A) */
  col: number;
}

/**
 * Cell-level formatting options.
 * All properties are optional; only set properties are applied.
 */
export interface CellFormat {
  /** Whether the cell text is bold */
  bold?: boolean;
  /** Whether the cell text is italic */
  italic?: boolean;
  /** Whether the cell text is underlined */
  underline?: boolean;
  /** Whether the cell text has a strikethrough */
  strikethrough?: boolean;
  /** CSS color string for text (e.g. "#ff0000", "red") */
  textColor?: string;
  /** CSS color string for cell background */
  backgroundColor?: string;
  /** Horizontal text alignment */
  textAlign?: 'left' | 'center' | 'right';
  /** Vertical text alignment within the cell (default: middle) */
  verticalAlign?: 'top' | 'middle' | 'bottom';
  /**
   * Wrap long text onto multiple lines instead of truncating it with an
   * ellipsis. A row without a height of its own grows to show all of them,
   * unless the grid's `autoFitRows` is off.
   */
  wrap?: boolean;
  /** Font size in pixels */
  fontSize?: number;
  /** Font family names, as in CSS: letters, digits, spaces, `-`, `,` and quotes only (`"Times New Roman", serif`) */
  fontFamily?: string;
  /** Indent from the edge the text is aligned to, in steps from 0 to 15 */
  indent?: number;
  /** Lines around the cell. A line between two cells may be set on either of them */
  borders?: CellBorders;
  /** Numeric display format (e.g. currency, percent) */
  numberFormat?: NumberFormatOptions;
}

/**
 * A number too wide for its column: `fit` rounds it, or shows `####` where
 * that could be misread, as Excel does; `clip` cuts its text off.
 */
export type OverflowNumbers = 'fit' | 'clip';

/** How a border line is drawn, from the lightest to the heaviest: `hair`, `dotted`, `dashed`, `thin`, `medium`, `double`, `thick`. */
export type BorderStyle = 'thin' | 'medium' | 'thick' | 'dashed' | 'dotted' | 'double' | 'hair';

/** The four sides of a cell. */
export type BorderSide = 'top' | 'right' | 'bottom' | 'left';

/** The lines of a range: around it, and between its rows and columns. */
export type RangeEdge = BorderSide | 'insideHorizontal' | 'insideVertical';

/** What a command does to the lines of a range: one that is left out stays, `null` removes it. */
export type RangeBorderChange = Partial<Record<RangeEdge, BorderEdge | null>>;

/** One line of a cell's borders. */
export interface BorderEdge {
  style: BorderStyle;
  /** CSS color. Default: the grid's text color */
  color?: string;
}

/** The lines around a cell; a side that is left out has none. */
export type CellBorders = Partial<Record<BorderSide, BorderEdge>>;

/**
 * Available number format types. `date` renders a date serial number
 * (days since 1899-12-30, as returned by `DATE()`, `TODAY()` and `NOW()`)
 * using `datePattern`; `custom` renders with a number format code in `code`,
 * as Excel writes them (`#,##0.00;[Red]-#,##0.00`).
 */
export type NumberFormatType = 'number' | 'currency' | 'percent' | 'scientific' | 'date' | 'custom';

/** Options for number formatting */
export interface NumberFormatOptions {
  type: NumberFormatType;
  /** Number of decimal places (default: 2) */
  decimals?: number;
  /** Currency symbol (default: '$'), only used when type is 'currency' */
  currencySymbol?: string;
  /** Whether to use thousands separators (default: true for 'number' and 'currency') */
  thousandsSep?: boolean;
  /**
   * Pattern for the 'date' type (default: `'YYYY-MM-DD'`). Tokens: `YYYY`, `YY`,
   * `MM`, `M`, `DD`, `D`, `HH`, `H`, `mm`, `ss`. Other characters are literal,
   * e.g. `'DD/MM/YYYY'` or `'YYYY-MM-DD HH:mm'`.
   */
  datePattern?: string;
  /**
   * The number format code of the 'custom' type, at most 255 characters,
   * always in its en-US form (`0.00`, `yyyy-mm-dd`) whatever the reader's
   * locale. A code that can't be read shows the plain number.
   */
  code?: string;
}

/**
 * Data for a single cell in the grid.
 */
export interface CellData {
  /** The raw user-entered value (may be a formula starting with "=") */
  rawValue: string;
  /** The computed display string shown in the cell */
  displayValue: string;
  /** The resolved data type after evaluation */
  type: 'text' | 'number' | 'boolean' | 'error';
  /** Optional visual formatting applied to the cell */
  format?: CellFormat;
  /**
   * When true, the user cannot edit, clear, paste into, fill or format this
   * cell, and it is exposed with `aria-readonly="true"`. Programmatic API
   * calls (`setCellFormat`, `fromCSV`, `setData`, ...) are not restricted.
   * The flag moves with the cell when rows or columns are inserted or deleted.
   */
  readOnly?: boolean;
  /**
   * Leaves the cell editable while its sheet is protected
   * (`setSheetProtection()`), where every other cell is locked. Ignored on a
   * sheet that is not protected; `readOnly` wins over it. Set it with
   * `setCellsUnlocked()` or in the data. Like `readOnly`, it stays with the
   * cell's position when its value is cleared or replaced, and moves with the
   * cell when rows or columns are inserted or deleted, or the cells are sorted.
   */
  unlocked?: true;
  /**
   * Computed, like `displayValue`: set on a formula cell whose array result
   * spills into neighbouring cells, giving the size of the spilled range
   * (the cell itself is its top-left corner).
   */
  spill?: { rows: number; cols: number };
  /**
   * Computed: set on a cell that shows a value spilled by another cell's
   * formula, giving that cell's key. Such a cell has an empty `rawValue`;
   * writing a value into it blocks the spill (`#SPILL!`).
   */
  spilledFrom?: string;
  /**
   * Computed: set when the cell holds several values (a list, or an array
   * kept in one cell with `={...}`). `displayValue` is their text form.
   */
  array?: CellArray;
}

/** One value of a `CellArray`: a scalar (`null` for blank, error codes as text) or a nested array. */
export type CellArrayItem = string | number | boolean | null | CellArray;

/**
 * Several values held by one cell, row-major. A list is a single column
 * (`cols: 1`). Items can themselves be arrays.
 */
export interface CellArray {
  rows: number;
  cols: number;
  values: CellArrayItem[];
}

/**
 * A cell's value as the engine computed it (`FormulaEngine.cellValue()`),
 * with full precision: a number, text, a boolean, several values kept in
 * the cell, an error (`{ error: '#DIV/0!' }`), or `null` for a blank cell.
 */
export type CellValue = number | string | boolean | null | CellArray | { error: string };

/**
 * Sparse data map for the entire grid.
 * Keys use the format `"${row}:${col}"` (e.g. `"0:0"` for A1, `"2:3"` for D3).
 * Only cells with content are stored; absent keys represent empty cells.
 */
export type GridData = Map<string, CellData>;

/** A stored cell: what was typed or set, never what it computes. */
export interface WorkbookCell {
  rawValue: string;
  format?: CellFormat;
  readOnly?: true;
  unlocked?: true;
}

/**
 * A normalized rectangular selection range.
 * `start` is always the top-left corner; `end` is always the bottom-right.
 */
export interface SelectionRange {
  /** Top-left corner of the selection (minimum row and column) */
  start: CellCoord;
  /** Bottom-right corner of the selection (maximum row and column) */
  end: CellCoord;
}

/**
 * Context object passed to custom formula functions, providing access to grid data.
 */
export interface FormulaContext {
  /** Retrieve the evaluated value of a single cell by reference (e.g. "A1"). */
  getCellValue: (ref: string) => unknown;
  /** Retrieve a flat array of values for a rectangular range (e.g. "A1", "B5"). */
  getRangeValues: (start: string, end: string) => unknown[];
  /** The cell whose formula is being evaluated (0-based), when there is one */
  cell?: CellCoord;
  /** Name of the sheet the formula is on */
  sheet?: string;
}

/**
 * How a formula function wants one argument. Arguments beyond the listed
 * kinds use the last one.
 *
 * - `'number'` / `'text'` / `'value'`: a single value. Given an array or a
 *   multi-cell range, the function is called once per element and the
 *   results form an array (which spills). A blank cell arrives as `0`,
 *   `''` or `undefined` respectively; `'value'` also receives an error in
 *   the argument as its code (`'#N/A'`) instead of failing the call.
 * - `'array'`: passed as is, a `RangeValue` for ranges and arrays (default).
 * - `'reference'`: the reference itself (`RefValue`), not its values.
 */
export type FormulaArgumentKind = 'number' | 'text' | 'value' | 'array' | 'reference';

/** Options for `registerFunction()`. */
export interface FormulaFunctionOptions {
  /** How each argument is passed. Default: every argument is `'array'` */
  args?: FormulaArgumentKind[];
  /** The result changes without its inputs changing (like NOW), so it is never cached */
  volatile?: boolean;
}

/**
 * Signature for user-defined formula functions.
 *
 * @param ctx - Provides access to cell/range values from the grid.
 * @param args - Variadic evaluated arguments passed to the function in the formula.
 * @returns The computed result (number, string, boolean, or error string).
 */
export type FormulaFunction = (ctx: FormulaContext, ...args: unknown[]) => unknown;

/**
 * Detail for the `cell-change` event, fired when a single cell is edited.
 */
export interface CellChangeDetail {
  /** Cell key in `"row:col"` format */
  cellId: string;
  /** New raw value of the cell */
  value: string;
  /** Previous raw value of the cell */
  oldValue: string;
}

/**
 * Detail for the `selection-change` event, fired when the selected range changes.
 */
export interface SelectionChangeDetail {
  /** The current normalized selection range */
  range: SelectionRange;
}

/** The selection as `getSelection()` returns it. */
export interface SelectionInfo {
  /** The selected range, normalized (start is its top-left cell) */
  range: SelectionRange;
  /** The active cell: the one that has the focus and that typing goes into */
  activeCell: CellCoord;
}

/**
 * Detail for the `history-change` event, fired when undo or redo becomes
 * available or stops being available.
 */
export interface HistoryChangeDetail {
  /** Whether there is a change to undo */
  canUndo: boolean;
  /** Whether there is an undone change to redo */
  canRedo: boolean;
}

/**
 * Detail for the `data-change` event, fired on bulk updates (paste, cut, clear, undo/redo).
 */
export interface DataChangeDetail {
  /** Array of cell updates, each with a cell key and new raw value */
  updates: Array<{ id: string; value: string }>;
  /** What triggered the change */
  source?: 'user' | 'undo' | 'redo' | 'programmatic' | 'remote';
  /** The type of operation that caused the change */
  operation?: DataChangeOperation;
}

/** Operations reported in `data-change` and `before-change` events. */
export type DataChangeOperation =
  | 'edit'
  | 'cut'
  | 'paste'
  | 'clear'
  | 'format'
  | 'fill'
  | 'import'
  | 'insert-rows'
  | 'delete-rows'
  | 'insert-columns'
  | 'delete-columns'
  | 'sort';

/**
 * Detail for the cancelable `cell-edit-start` event, fired before the inline
 * editor or a choice picker opens. Call `preventDefault()` to keep the cell from being edited.
 */
export interface CellEditStartDetail {
  /** Cell key in `"row:col"` format */
  cellId: string;
  /** The cell's current raw value */
  value: string;
}

/** One proposed cell write in a `before-change` event. */
export interface ProposedChange {
  /** Cell key in `"row:col"` format */
  cellId: string;
  /** The value about to be written. Assign to it to write something else. */
  value: string;
  /** The cell's current raw value */
  oldValue: string;
}

/**
 * Detail for the cancelable `before-change` event, fired before a user edit,
 * paste, cut, clear or fill is applied (not for undo/redo or API calls).
 *
 * - `preventDefault()` cancels the whole change.
 * - Assigning `changes[i].value` writes a different value to that cell.
 * - Removing an entry from `changes` (e.g. with `splice`) skips that cell.
 */
export interface BeforeChangeDetail {
  changes: ProposedChange[];
  operation: DataChangeOperation;
}

/**
 * Validator for user-entered values. Return an error message to reject the
 * value, or `null`/`undefined` to accept it. Empty values (clearing a cell)
 * are not validated.
 */
export type CellValidator = (cellId: string, value: string) => string | null | undefined;

/** A host's input constraint on fixed, zero-based addresses. The first matching rule wins. */
export type ValidationRule = {
  /** Stable sheet id, as returned by getSheetId(). */
  sheet: string;
  range: SelectionRange;
} & (
  /** Choose one text value, matched exactly. */
  | { type: 'list'; values: readonly string[] }
  /** Inclusive limits on the stored number, before display formatting. */
  | { type: 'number'; min?: number; max?: number }
);

/**
 * Detail for the `validation-error` event, fired when a rule or `validateCell` rejects
 * one or more values.
 */
export interface ValidationErrorDetail {
  errors: Array<{ cellId: string; value: string; message: string }>;
  operation: DataChangeOperation;
}

/**
 * Detail for `structure-change` (after rows/columns were inserted or deleted)
 * and the cancelable `before-structure-change` (before a user-initiated one).
 */
export interface StructureChangeDetail {
  /** `'row'` or `'col'` */
  axis: 'row' | 'col';
  /** `'insert'` or `'delete'` */
  kind: 'insert' | 'delete';
  /** 0-based index of the first inserted/deleted row or column */
  index: number;
  /** Number of rows/columns inserted or deleted */
  count: number;
  /** What triggered the change */
  source: 'user' | 'undo' | 'redo' | 'programmatic' | 'remote';
}

/** Sort order: `'ascending'` (A to Z, smallest first) or `'descending'`. */
export type SortDirection = 'ascending' | 'descending';

/** One sort key: the column to sort by and its direction. */
export interface SortKey {
  /** 0-based column index; must be inside the sorted range */
  col: number;
  /** Default: `'ascending'` */
  direction?: SortDirection;
}

/** Options for `sort()`. */
export interface SortOptions {
  /** Keep the range's first row in place as a header row. Default: false */
  hasHeader?: boolean;
}

/**
 * Detail for `sort-change` (after a range was sorted, and on undo/redo of a
 * sort) and the cancelable `before-sort` (before a user-initiated sort).
 * On undo, it describes the sort that was undone.
 */
export interface SortDetail {
  /** The range that was sorted, including the header row when `hasHeader` */
  range: SelectionRange;
  /** Sort keys in priority order */
  keys: Array<{ col: number; direction: SortDirection }>;
  /** Whether the range's first row was kept in place as a header */
  hasHeader: boolean;
  /** What triggered the sort */
  source: 'user' | 'undo' | 'redo' | 'programmatic' | 'remote';
}

/**
 * Detail for `column-resize` (after column widths changed, also on undo/redo)
 * and the cancelable `before-column-resize` (before a user resize: a drag
 * of a header border, Alt+Shift+Left/Right, or auto-fit).
 */
export interface ColumnResizeDetail {
  /** The columns whose width changes, with their new width in px */
  columns: Array<{ col: number; width: number }>;
  /** The new width of the columns that have none of their own, when that is what changes */
  defaultWidth?: number;
  /** What triggered the resize */
  source: 'user' | 'undo' | 'redo' | 'programmatic' | 'remote';
}

/**
 * Detail for `row-resize` (after row heights changed, also on undo/redo) and
 * the cancelable `before-row-resize` (before a user's resize). Rows that only
 * became as tall as their text needs are not reported: that is each reader's own.
 */
export interface RowResizeDetail {
  /** The rows whose height changes, with the height set in px, or null for one that fits its content again */
  rows: Array<{ row: number; height: number | null }>;
  /** The new height of the rows that have none of their own, when that is what changes */
  defaultHeight?: number;
  /** What triggered the resize */
  source: 'user' | 'undo' | 'redo' | 'programmatic' | 'remote';
}

/**
 * Detail for `visibility-change` (after rows or columns were hidden or shown
 * by hand, also on undo/redo) and the cancelable `before-visibility-change`
 * (before the user does). Filters fire `filter-change` instead.
 */
export interface VisibilityChangeDetail {
  axis: 'row' | 'col';
  /** All rows (or columns) hidden by hand after the change, as `[from, to]` pairs, both ends included */
  hidden: Array<[from: number, to: number]>;
  /** What triggered the change */
  source: 'user' | 'undo' | 'redo' | 'programmatic' | 'remote';
}

/**
 * Detail for the `freeze-change` event, fired when the frozen rows/columns
 * change through `freezePanes()`, Alt+Shift+F, or rows/columns inserted or
 * deleted inside the frozen area (not when the properties are set directly).
 */
export interface FreezeChangeDetail {
  /** Number of frozen rows at the top */
  rows: number;
  /** Number of frozen columns at the left */
  cols: number;
  /** What triggered the change */
  source: 'user' | 'undo' | 'redo' | 'programmatic' | 'remote';
}

/** One column's filter: the displayed values whose rows stay visible. */
export interface FilterColumn {
  /** 0-based column index, inside the filter range */
  col: number;
  /** Displayed values (as shown, number formats included) to keep; `''` keeps blank cells */
  values: string[];
}

/** The current filter, as returned by `getFilter()`. */
export interface FilterInfo {
  /** The filtered range; its first row is the header row, which is never hidden */
  range: SelectionRange;
  /** Columns with criteria, in column order */
  columns: FilterColumn[];
  /** Rows the filter hides, ascending */
  hiddenRows: number[];
  /** Id of the table it filters; left out for a filter on a plain range */
  table?: string;
}

/** Which filter of a sheet with several is meant (`getFilter()`, `removeFilter()`, ...). */
export interface FilterTarget {
  /**
   * Name or id of a table: its filter. `null`: the one on a plain range.
   * Left out: the filter the active cell is in, else the only one on the sheet.
   */
  table?: string | null;
}

/** A table as `getTables()` gives it. */
export interface TableInfo extends SheetTable {
  /** Column names, from the header cells */
  columns: string[];
}

/** Options for `addTable()`. */
export interface AddTableOptions {
  /** Default: the first free `Table1`, `Table2`, ... */
  name?: string;
  /** Default: the sheet shown */
  sheet?: string;
  style?: Partial<TableStyle>;
}

/** Changes for `updateTable()`; what is left out stays as it is. */
export interface TableChanges {
  /** Formulas that use the table are rewritten */
  name?: string;
  /** With the same header row */
  range?: SelectionRange;
  totalsRow?: boolean;
  /** Totals by column name: `{ Amount: 'sum' }`. Needs the totals row */
  totals?: Record<string, 'none' | 'sum' | 'average' | 'count' | 'countNumbers' | 'max' | 'min' | 'stdDev' | 'var'>;
  style?: Partial<TableStyle>;
}

/** Detail for the cancelable `before-table-change`: what the user (or their typing next to a table) is about to do. */
export interface BeforeTableChangeDetail {
  action: 'create' | 'grow' | 'resize' | 'fill' | 'totals' | 'rename' | 'rename-column' | 'style' | 'convert';
  /** Name of the sheet */
  sheet: string;
  /** Name of the table */
  table: string;
}

/** Where `insertPivotTable()` puts a pivot table, and what is beside its formula. */
export interface PivotTarget {
  /** Its first cell. Default: A1 of a new sheet */
  cell?: CellCoord;
  /** Name of the sheet of `cell`. Default: the sheet shown */
  sheet?: string;
  /** Default: the first free `PivotTable1`, ... */
  name?: string;
  /** Headings and totals stand out (`pivot`, the default) or not */
  style?: 'pivot' | 'none';
  /** Number format per value field. Default: the format of the column it is of */
  valueFormats?: Array<NumberFormatOptions | null>;
}

/** What `addChart()` takes: how the chart is drawn, its data and where it stands. */
export interface AddChartOptions extends Partial<Omit<SheetChart, 'id' | 'anchor' | 'source'>> {
  /** A range, table, name or formula: `A1:C9`, `Sales`, `Pivot!A1#`. Default: the data around the selection */
  source?: string;
  /** The cell its top left corner is in. Default: beside its data */
  cell?: CellCoord;
  /** Size in px */
  width?: number;
  height?: number;
  /** Name of the sheet it is on. Default: the one shown */
  sheet?: string;
}

/** What `updateChart()` takes. A property that is `undefined` is removed. */
export type ChartChanges = Omit<AddChartOptions, 'sheet'>;

/** What `addSlicer()` takes: what it filters, and how it is shown. */
export interface AddSlicerOptions {
  /** Name or id of the table it filters, on any sheet; or `pivot` */
  table?: string;
  /** Name or id of the pivot table it filters */
  pivot?: string;
  /** Name of the column */
  field: string;
  /** Default: the name of the column */
  title?: string;
  /** The cell its top left corner is in. Default: beside what it filters, or below the slicers there */
  cell?: CellCoord;
  /** Size in px */
  width?: number;
  height?: number;
  /** How many values are side by side (1) */
  columns?: number;
  sort?: SortDirection;
  /** Name of the sheet it is on. Default: the one shown */
  sheet?: string;
}

/** What `updateSlicer()` takes; `title: undefined` gives it the name of its column again. */
export type SlicerChanges = Partial<Pick<AddSlicerOptions, 'title' | 'cell' | 'width' | 'height' | 'columns' | 'sort'>>;

/** Detail for the cancelable `before-slicer-change`: what the user is about to do to slicers. Choosing values fires `before-filter` or `before-pivot-change`. */
export interface BeforeSlicerChangeDetail {
  action: 'create' | 'change' | 'move' | 'remove';
  /** Name of the sheet */
  sheet: string;
  /** Id of the slicer; the first one of several that are created */
  id: string;
}

/** What `addSparklines()` takes. */
export interface AddSparklinesOptions extends Partial<Omit<SheetSparkline, 'id' | 'range' | 'source'>> {
  /** The cells to draw in */
  range: SelectionRange;
  /** The data of the first of them, relative as in a formula: `B2:M2` */
  source: string;
  /** Name of the sheet. Default: the one shown */
  sheet?: string;
}

/** Detail for the cancelable `before-chart-change`: what the user is about to do. */
export interface BeforeChartChangeDetail {
  action: 'create' | 'change' | 'move' | 'remove';
  list: 'charts' | 'sparklines';
  /** Name of the sheet */
  sheet: string;
  /** Id of the chart or sparklines */
  id: string;
}

/** Detail for the cancelable `before-pivot-change`: what the user is about to do. */
export interface BeforePivotChangeDetail {
  action: 'create' | 'change' | 'remove' | 'details';
  /** Name of the sheet the pivot table is on or will be; empty for a new one */
  sheet: string;
  /** Name of the pivot table */
  pivot: string;
}

/** Detail for the cancelable `before-scenario-change`: what the user is about to do. */
export interface BeforeScenarioChangeDetail {
  action: 'create' | 'change' | 'remove';
  /** Name of the sheet */
  sheet: string;
  /** Id of the scenario; undefined for a new one */
  id?: string;
  /** Its name, or what a new one is to be called */
  name: string;
}

/** Detail for the cancelable `before-validation-change`: what the user is about to do to the rules of cells. */
export interface BeforeValidationChangeDetail {
  /** `paste`: cells get the rules of the copied ones, or lose theirs */
  action: 'set' | 'remove' | 'paste';
  /** Name of the sheet */
  sheet: string;
  /** The cells it is about */
  ranges: SelectionRange[];
  /** The rule as it will be; undefined when it is removed */
  validation?: SheetValidation;
  /** For `paste`: the pasted rules as they will be; none when the cells only lose theirs */
  validations?: SheetValidation[];
}

/** Detail for the cancelable `before-comment-change`: what the user is about to do to comments. */
export interface BeforeCommentChangeDetail {
  action: 'add' | 'edit' | 'remove' | 'resolve' | 'reopen' | 'paste';
  /** Name of the sheet */
  sheet: string;
  /**
   * The comments it is about, as they are; the new one for `add` (its `parent`
   * says when it is a reply). Without the replies that go with a removed thread.
   * For `paste`, the first comments of the pasted threads as they will be
   */
  comments: SheetComment[];
  /** For `paste`: the first comments of the user's own threads that these replace */
  removed?: SheetComment[];
  /** What the text will be, for `edit` */
  text?: string;
}

/** Detail for the cancelable `before-merge-change`: the user is about to merge cells or to take merged ones apart. */
export interface BeforeMergeChangeDetail {
  /** `paste`: cells pasted or filled into `range` bring their merges, in place of those there */
  action: 'merge' | 'unmerge' | 'paste';
  /** Name of the sheet */
  sheet: string;
  range: SelectionRange;
  /** For `paste`: the ranges that will be merged; none when merged cells are only taken apart */
  merges?: SelectionRange[];
  /** How many values merging clears; the user was asked when there are any, but not for a paste */
  cleared: number;
}

/** Merged cells around a cell, from `mergeAt()`. */
export interface MergedRange {
  range: SelectionRange;
  /** The top left cell, which has the value */
  anchor: CellCoord;
  /** The first visible cell, which is shown in place of them all; null when they are all hidden */
  display: CellCoord | null;
  /** How many visible rows and columns they cover */
  rows: number;
  cols: number;
}

/**
 * Detail for `table-change`, `pivot-change`, `chart-change` (charts and
 * sparklines), `validation-change`, `comment-change` and `scenario-change`: fired when a sheet's list of them
 * changed, whoever changed it. Read them with `getTables()`,
 * `getPivotTables()`, `getCharts()`, `getSparklines()`, `getValidations()`,
 * `getComments()` and `getScenarios()`.
 */
export interface ObjectsChangeDetail {
  list: 'tables' | SharedObjectKind;
  /** Name of the sheet they are on */
  sheet: string;
  source: 'user' | 'undo' | 'redo' | 'programmatic' | 'remote';
}

/**
 * Detail for `filter-change` (after a filter was added, changed, reapplied
 * or removed, also on undo/redo and when rows/columns move it) and the
 * cancelable `before-filter` (before a user change, describing the result).
 */
export interface FilterChangeDetail {
  /** The filtered range, or `null` when the filter was removed */
  range: SelectionRange | null;
  /** Columns with criteria, in column order */
  columns: FilterColumn[];
  /** Rows this filter hides, ascending. Another filter of the sheet, or the user, may hide more */
  hiddenRows: number[];
  /** Name of the sheet, when it is not the one shown (a slicer filters it from another) */
  sheet?: string;
  /** Id of the table it filters; left out for a filter on a plain range */
  table?: string;
  /** What triggered the change */
  source: 'user' | 'undo' | 'redo' | 'programmatic' | 'remote';
}

/**
 * The style a conditional-format rule applies to matching cells: the visual
 * part of `CellFormat`. It is merged over the cell's own format when the cell
 * is drawn and never written into the cell.
 */
export type ConditionalFormatStyle = Pick<
  CellFormat,
  'bold' | 'italic' | 'underline' | 'strikethrough' | 'textColor' | 'backgroundColor'
>;

/**
 * A value a `cellValue` rule compares against. A string starting with `=` is
 * a formula written for the top-left cell of the rule's range and shifted for
 * every other cell, like a filled formula (`'=$B1'`).
 */
export type ConditionalOperand = number | string;

/** Comparisons of a `cellValue` rule. */
export type ConditionalComparison =
  | 'greaterThan'
  | 'greaterThanOrEqual'
  | 'lessThan'
  | 'lessThanOrEqual'
  | 'equal'
  | 'notEqual'
  | 'between'
  | 'notBetween';

/** Text tests of a `text` rule (case-insensitive). */
export type ConditionalTextOperator = 'contains' | 'notContains' | 'beginsWith' | 'endsWith';

/** Periods of a `date` rule, relative to today. Weeks start on Sunday. */
export type ConditionalDatePeriod =
  | 'yesterday'
  | 'today'
  | 'tomorrow'
  | 'last7Days'
  | 'lastWeek'
  | 'thisWeek'
  | 'nextWeek'
  | 'lastMonth'
  | 'thisMonth'
  | 'nextMonth';

/**
 * A point on the scale of a color scale, data bar or icon set, worked out
 * from the numbers in the rule's range: the lowest (`min`) or highest (`max`)
 * number, a fixed `number`, a `percent` of the way from lowest to highest, or
 * a `percentile` of the numbers.
 */
export interface ConditionalThreshold {
  type: 'min' | 'max' | 'number' | 'percent' | 'percentile';
  /** Required for `number`, `percent` (0-100) and `percentile` (0-100) */
  value?: number;
}

/** A threshold of a color scale and the color at that point (`#rgb` or `#rrggbb`). */
export interface ConditionalColorStop extends ConditionalThreshold {
  color: string;
}

/**
 * Built-in icon sets. Every set tells its icons apart by shape, not only by
 * color, and every icon has a text alternative.
 */
export type ConditionalIconSetName = 'arrows3' | 'arrows5' | 'shapes3' | 'symbols3' | 'bars5';

/**
 * What a conditional-format rule tests (highlight rules) or draws (`colorScale`,
 * `dataBar`, `iconSet`). Empty cells only match `blanks` and `formula` rules.
 */
export type ConditionalFormatCondition =
  | { type: 'cellValue'; operator: ConditionalComparison; value: ConditionalOperand; value2?: ConditionalOperand }
  | { type: 'text'; operator: ConditionalTextOperator; text: string }
  | { type: 'date'; period: ConditionalDatePeriod }
  | { type: 'blanks' | 'notBlanks' | 'errors' | 'notErrors' | 'duplicates' | 'unique' }
  | { type: 'top' | 'bottom'; rank: number; percent?: boolean }
  | { type: 'aboveAverage' | 'belowAverage'; orEqual?: boolean }
  | { type: 'formula'; formula: string }
  | { type: 'colorScale'; min: ConditionalColorStop; mid?: ConditionalColorStop; max: ConditionalColorStop }
  | {
      type: 'dataBar';
      /** Bar color (any CSS color). Default: `--ls-data-bar-color` */
      color?: string;
      /** Color of bars for negative numbers. Default: `--ls-data-bar-negative-color` */
      negativeColor?: string;
      /** Default: the lowest number, or 0 if that is lower */
      min?: ConditionalThreshold;
      /** Default: the highest number, or 0 if that is higher */
      max?: ConditionalThreshold;
      /** Show the cell's value beside the bar. Default: true */
      showValue?: boolean;
    }
  | {
      type: 'iconSet';
      icons: ConditionalIconSetName;
      /**
       * Where each icon after the first starts, lowest first (one fewer than
       * the set has icons). Default: equal percent steps (33/67, 20/40/60/80).
       */
      thresholds?: ConditionalThreshold[];
      /** Give the highest numbers the first icon instead of the last */
      reverse?: boolean;
      /** Show the cell's value beside the icon. Default: true */
      showValue?: boolean;
      /** Text alternatives for the icons, lowest first, replacing the built-in ones */
      labels?: string[];
    };

/**
 * A conditional-format rule: a range, a condition and a format. Rules live
 * beside the grid data in priority order (first wins).
 */
export interface ConditionalFormatRule {
  /** Unique id, generated when not given */
  id: string;
  /** The cells the rule applies to */
  range: SelectionRange;
  condition: ConditionalFormatCondition;
  /** Style for cells that match a highlight rule. Not used by color scales, data bars and icon sets. */
  format?: ConditionalFormatStyle;
  /** When a cell matches this rule, skip the rules after it for that cell */
  stopIfTrue?: boolean;
  /**
   * Short text exposed with matching cells and announced ("above average"),
   * so the meaning doesn't depend on color. Default: generated from the condition.
   */
  label?: string;
}

/** A rule as passed to `addConditionalFormat()`: the id is optional. */
export type ConditionalFormatRuleInput = Omit<ConditionalFormatRule, 'id'> & { id?: string };

// ─── Sheet objects ──────────────────────────────────────

export type TableStyleName = 'plain' | 'blue' | 'green' | 'orange' | 'purple' | 'grey';

/** How a table looks. None of it is information the cells don't also carry in text. */
export interface TableStyle {
  name: TableStyleName;
  bandedRows: boolean;
  bandedColumns: boolean;
  /** The first column stands out (row headings) */
  firstColumn: boolean;
  lastColumn: boolean;
}

/**
 * A table: a named range whose first row is its header. Column names are the
 * header cells' text, calculated columns and totals the formulas in the
 * cells, so none of them is repeated here. Formulas refer to it by name
 * (`Sales[Amount]`, `Sales[@Amount]`).
 */
export interface SheetTable {
  /** Unique in the workbook: letters, digits, `_` and `-`, at most 64 */
  id: string;
  /** Unique among tables and defined names, ignoring case */
  name: string;
  /** Header row, data rows (at least one) and totals row */
  range: SelectionRange;
  /** The last row of `range` holds totals */
  totalsRow: boolean;
  style: TableStyle;
}

/**
 * How a pivot table (a `GROUPBY` or `PIVOTBY` formula) is presented. The
 * formula in `cell` is the pivot table; without this it works, unstyled.
 */
export interface SheetPivot {
  id: string;
  name: string;
  /** The cell with the formula */
  cell: CellCoord;
  /** Number format per value field, in order; null for none */
  valueFormats: Array<NumberFormatOptions | null>;
  /** Number format per row field and then per column field, for labels such as dates; null for none */
  labelFormats: Array<NumberFormatOptions | null>;
  style: 'pivot' | 'none';
}

export type ChartType = 'column' | 'bar' | 'line' | 'area' | 'pie' | 'doughnut' | 'scatter' | 'combo';

export interface ChartAxis {
  title?: string;
  /** Lowest and highest value shown; worked out from the values when left out */
  min?: number;
  max?: number;
}

/** What is set for one series; the rest comes from the source. */
export interface ChartSeriesOptions {
  /** In place of the name in the source */
  name?: string;
  /** In a combo chart: how this series is drawn */
  type?: 'column' | 'line' | 'area';
  axis?: 'primary' | 'secondary';
  /** A CSS color */
  color?: string;
  /** Draw a straight trendline (least squares) */
  trendline?: boolean;
}

/** Where a chart is: the cell its top left corner is in, how far into it, and its size, in px. */
export interface ChartAnchor {
  row: number;
  col: number;
  dx: number;
  dy: number;
  width: number;
  height: number;
}

export interface SheetChart {
  id: string;
  type: ChartType;
  /** Columns, bars and areas on top of each other, as they are or as shares of 100% */
  stacking?: 'stacked' | 'percent';
  /** Formula for the values: `=Data!$A$1:$C$9`, `=Sales`, `=Pivot!$A$1#` */
  source: string;
  /** Whether each series is a column or a row of the source */
  seriesIn: 'auto' | 'columns' | 'rows';
  /** Whether the source starts with a row of names and a column of names */
  headers: 'auto' | { row: boolean; col: boolean };
  title?: string;
  /** Alternative text, read before the generated description */
  alt?: string;
  axes?: { category?: ChartAxis; value?: ChartAxis; secondary?: ChartAxis };
  legend: 'auto' | 'none' | 'top' | 'right' | 'bottom';
  dataLabels: boolean;
  /** By position of the series in the source; null for one with nothing set */
  series?: Array<ChartSeriesOptions | null>;
  anchor: ChartAnchor;
}

/** Small charts in cells: one per cell of `range`. */
export interface SheetSparkline {
  id: string;
  range: SelectionRange;
  /** Formula for the values, relative to the first cell of `range`, as a conditional format's */
  source: string;
  type: 'line' | 'column' | 'winLoss';
  /** Mark every point of a line */
  markers: boolean;
  color?: string;
  /** Each cell its own scale, or one for the whole range */
  axis: 'own' | 'group';
}

/** Cells merged into one: the top left one (the anchor) has the value, the format and the comment. */
export interface SheetMerge {
  id: string;
  /** Two cells at least. Of merges that overlap (two people merged at once), the one with the lowest id is in effect */
  range: SelectionRange;
}

export type SheetValidationType = 'any' | 'list' | 'whole' | 'decimal' | 'date' | 'time' | 'textLength' | 'custom';

/** How a value is compared with `formula1` (and `formula2`, for the two that take a range). */
export type SheetValidationOperator =
  | 'between'
  | 'notBetween'
  | 'equal'
  | 'notEqual'
  | 'greaterThan'
  | 'lessThan'
  | 'greaterThanOrEqual'
  | 'lessThanOrEqual';

/**
 * What may be entered in cells, stored in the workbook (`ValidationRule` is
 * a host's own rule, which is not). Formulas are relative to the first cell
 * of the first range, as a conditional format's are.
 */
export interface SheetValidation {
  id: string;
  /** Where it applies. Of rules that overlap (two people set them at once), the one with the lowest id counts */
  ranges: SelectionRange[];
  type: SheetValidationType;
  /** For `whole`, `decimal`, `date`, `time` and `textLength`: `between` when left out */
  operator?: SheetValidationOperator;
  /** With its `=`: the limit, the condition of `custom`, or where a list has its values */
  formula1?: string;
  /** The upper limit of `between` and `notBetween` */
  formula2?: string;
  /** The values of a list, when it isn't given by `formula1` */
  values?: string[];
  /** Whether a blank cell, and a rule whose source is blank, is let through. Default: true */
  ignoreBlank?: boolean;
  /** Whether a list is offered in the cell. Default: true */
  dropdown?: boolean;
  /** Shown while the cell is active */
  prompt?: { title?: string; text: string };
  /** What happens to a value that breaks the rule. Default: `stop` */
  error?: { style: 'stop' | 'warning' | 'information'; title?: string; text?: string };
}

/** One comment. A thread is a comment without `parent` and those that name it. */
export interface SheetComment {
  id: string;
  cell: CellCoord;
  /** `id` is the host's for the person, when it has one */
  author: { id?: string; name: string };
  /** Plain text */
  text: string;
  /** When it was written: ISO 8601, in UTC */
  at: string;
  /** When it was last changed */
  edited?: string;
  /** For a reply: the id of the thread's first comment */
  parent?: string;
  /** On a thread's first comment */
  resolved?: true;
}

/** Buttons that filter a table or a pivot table by one of its fields. */
export interface SheetSlicer {
  id: string;
  /** What it filters. Kept when that is deleted, since undoing the deletion brings it back */
  source: { table: string } | { pivot: string; sheet: string };
  /** The field, as a formula: `=Sales[Region]`, or its header cell for a pivot table over plain cells (`=Data!$B$1`) */
  field: string;
  /** In place of the field's name */
  title?: string;
  anchor: ChartAnchor;
  /** Columns the values are shown in */
  columns: number;
  sort: SortDirection;
}

/** A cell a scenario fills in. */
export interface ScenarioCell {
  cell: CellCoord;
  /** What is written into it: a literal or a formula, as `CellData.rawValue` */
  value: string;
}

/** A named set of input values for a sheet, to be shown in its cells or compared with others. */
export interface SheetScenario {
  id: string;
  name: string;
  comment?: string;
  /** At most 32, each cell once */
  cells: ScenarioCell[];
}

/** The sheet objects one writer replaces as a whole, last writer wins (`setObject`). */
export type SharedObjectKind = 'pivots' | 'charts' | 'sparklines' | 'merges' | 'validations' | 'comments' | 'slicers' | 'scenarios';

/** What the conditional-format rules give one cell, from `getConditionalFormatResult()`. */
export interface ConditionalFormatResult {
  /** Styles of the matching rules, merged in priority order; includes a color scale's fill */
  format: ConditionalFormatStyle;
  /** Labels of everything that applies, in priority order */
  labels: string[];
  /** Ids of the rules that apply, in priority order */
  ruleIds: string[];
  /** Data bar: where it starts and how long it is, as fractions (0-1) of the cell's width */
  dataBar?: { start: number; size: number; negative: boolean; color?: string; showValue: boolean };
  /** Icon: the set, the icon's index in it (0 = the icon for the lowest numbers) and its text alternative */
  icon?: { set: ConditionalIconSetName; index: number; label: string; showValue: boolean };
  /** Color scale: the cell's position on it, 0 (lowest) to 1 (highest) */
  scale?: number;
}

/** One-step rules for the selection, as offered by the toolbar. */
export type ConditionalFormatPreset =
  | 'duplicates'
  | 'unique'
  | 'aboveAverage'
  | 'belowAverage'
  | 'top10'
  | 'bottom10'
  | 'colorScale'
  | 'dataBar'
  | 'iconSet';

/**
 * Detail for `conditional-format-change` (after the rules changed, also on
 * undo/redo and when rows/columns move them) and the cancelable
 * `before-conditional-format-change` (before a user change, describing the result).
 */
export interface ConditionalFormatChangeDetail {
  /** All rules in priority order */
  rules: ConditionalFormatRule[];
  /** What triggered the change */
  source: 'user' | 'undo' | 'redo' | 'programmatic' | 'remote';
}

/** Options for `addSheet()`. */
export interface AddSheetOptions {
  /** The sheet's cells. Default: empty */
  data?: GridData;
  /** Grid size. Default: the size of the sheet being shown */
  rows?: number;
  cols?: number;
  /** Position among the sheets (0 = first). Default: last */
  index?: number;
  /** Show the new sheet. Default: false */
  activate?: boolean;
  /**
   * The sheet's id (`getSheetId()`): stays the same through renames and moves,
   * for hosts that store or share the workbook. Must be unique among the
   * sheets. Default: a random UUID
   */
  id?: string;
  /**
   * A local sheet holds data the host fills for each viewer: `getWorkbook()`
   * never stores its cells. Default: false
   */
  local?: boolean;
  /** Host data kept with the sheet and saved in the workbook (`WorkbookSheet.meta`) */
  meta?: Record<string, unknown>;
}

/**
 * The size to give a local sheet whose cells are replaced (`replaceSheetData()`,
 * `HeadlessWorkbook.setSheetCells()`). Whole-column and whole-row references
 * (`Data!B:B`) end at a sheet's size. A dimension not given keeps the sheet's
 * size there; either way the sheet grows to hold every cell it is given.
 */
export interface SheetSizeOptions {
  rows?: number;
  cols?: number;
}

/** A sheet's id and name, as `getSheetInfo()` lists them. */
export interface SheetInfo {
  /** Stays the same through renames and moves (`AddSheetOptions.id`) */
  id: string;
  name: string;
  /** Set for a local sheet (`AddSheetOptions.local`) */
  local?: true;
}

/** Detail for the `workbook-load` event, fired after `loadWorkbook()` replaced the workbook. */
export interface WorkbookLoadDetail {
  /** The sheets now in the workbook, in tab order */
  sheets: SheetInfo[];
  /** The sheet now shown */
  activeSheet: string;
}

/** Where a defined name or cell reference points, with the sheet's stable id (`resolveName()`). */
export interface ResolvedName {
  /** Stable id of the sheet (`SheetInfo.id`) */
  sheetId: string;
  /** Current name of the sheet */
  sheet: string;
  start: CellCoord;
  end: CellCoord;
}

/** Detail for the `recalculate` event, fired after a formula recalculation finishes. */
export interface RecalculateDetail {
  /** Changed cell keys (`"row:col"`) per sheet id (`SheetInfo.id`) */
  changes: Record<string, string[]>;
}

/** The unbuffered visible cell range in the grid's viewport (`getViewport()`). */
export interface ViewportRange {
  /** Stable id of the sheet currently shown */
  sheetId: string;
  /** Name of the sheet currently shown */
  sheet: string;
  /** First visible row (0-based, inclusive) */
  startRow: number;
  /** Last visible row (0-based, inclusive) */
  endRow: number;
  /** First visible column (0-based, inclusive) */
  startCol: number;
  /** Last visible column (0-based, inclusive) */
  endCol: number;
}

/** Detail for the `sheet-change` event, fired after another sheet is shown. */
export interface SheetChangeDetail {
  /** Name of the sheet now shown */
  sheet: string;
  /** Name of the sheet shown before */
  previous: string;
  /** What triggered the change (undo/redo show the sheet they change) */
  source: 'user' | 'undo' | 'redo' | 'programmatic' | 'remote';
}

/**
 * Detail for `sheets-change` (after a sheet was added, removed, renamed or
 * moved) and the cancelable `before-sheets-change` (before a user does so,
 * describing the result).
 */
export interface SheetsChangeDetail {
  /** Names of all sheets in tab order (for `before-sheets-change`: as they will be) */
  sheets: string[];
  kind: 'add' | 'remove' | 'rename' | 'move';
  /** The sheet that was added, removed, renamed (its new name) or moved */
  sheet: string;
  /** For `rename`: the old name */
  previous?: string;
  /** What triggered the change */
  source: 'user' | 'programmatic' | 'remote';
}

/**
 * How a sheet is protected (`setSheetProtection()`). On a protected sheet
 * every cell is locked except those marked `unlocked`, and users cannot
 * insert or delete rows or columns or change conditional formats.
 * Protection is a matter of the user interface, not security: there is no
 * password, and programmatic calls are not restricted.
 */
export interface SheetProtection {
  /** Whether users can still filter (and sort, where every moved cell is unlocked). Default: true */
  allowFilter?: boolean;
  /** Whether users can still write comments. Default: false */
  allowComments?: boolean;
}

/** Detail for the `protection-change` event, fired after protection changed (never by a user). */
export interface ProtectionChangeDetail {
  /**
   * What changed: a sheet's protection (`setSheetProtection()`), which of its
   * cells are unlocked (`setCellsUnlocked()`), or the workbook's structure
   * protection (`structureProtected`)
   */
  kind: 'sheet' | 'cells' | 'structure';
  /** The sheet, for `sheet` and `cells`; null for `structure` */
  sheet: string | null;
  /** The sheet's protection after the change (null when not protected); null for `structure` */
  protection: SheetProtection | null;
  /** Whether the workbook's structure is protected, after the change */
  structureProtected: boolean;
  /** For `cells`: the cells that were unlocked or locked */
  range?: SelectionRange;
  /** For `cells`: whether they were unlocked (true) or locked (false) */
  unlocked?: boolean;
}

/** A defined name: a name formulas can use for a range, a constant or a LAMBDA. */
export interface DefinedName {
  name: string;
  /** What the name stands for, as a formula (`=A1:A10`, `=0.19`, `=LAMBDA(x, x * 2)`) */
  refersTo: string;
  /** Sheet that references without a sheet name in `refersTo` point to */
  sheet: string;
}

/** Detail for the `names-change` event, fired after the defined names change. */
export interface NamesChangeDetail {
  /** All defined names */
  names: DefinedName[];
  /** What triggered the change */
  source: 'user' | 'undo' | 'redo' | 'programmatic' | 'remote';
}

/** Detail for the `list-change` event, fired when cells are turned into lists or lists into text. */
export interface ListConversionDetail {
  /** Cell keys that were converted */
  cellIds: string[];
  /** True when text became lists, false when lists became text */
  toList: boolean;
  /** What triggered the conversion */
  source: 'user' | 'programmatic';
}

/**
 * Detail for the `operation` event: what one change did to the stored
 * workbook, as operations another grid (`applyRemote()`) or a server
 * (`applyOperations()`) can replay. Fired for every change by the user, undo,
 * redo or a programmatic call, never for `applyRemote()`, loads (`setData()`,
 * `setSheetData()`, `replaceSheetData()`, `loadWorkbook()`), protection, the
 * filter, or the content of a local sheet.
 */
export interface OperationDetail {
  transaction: Transaction;
  /**
   * Operations that undo it, for a transaction of last-writer-wins operations
   * only (cells, widths, frozen panes, conditional formats, sheet meta): what
   * a host sends to roll it back when its server refuses it
   */
  inverse?: Operation[];
}

/** Options for `applyRemote()`. */
export interface ApplyRemoteOptions {
  /** Who made the change, for what is announced to screen readers ("B3 changed by Ana") */
  author?: string;
  /** Called for each operation that does not fit the workbook and is skipped, as `applyOperations()` skips it */
  onSkip?: (op: Operation, reason: string) => void;
}

/** Options for `rejectTransaction()`. */
export interface RejectTransactionOptions {
  /**
   * Why: `'stale'`, made on a workbook that changed since (a proposal is made
   * again on the workbook as it is now); `'denied'`, not allowed (the
   * default); `'gave-up'`, the host stopped retrying it.
   */
  reason?: 'stale' | 'denied' | 'gave-up';
  /** For applied transactions: what puts back what they changed (default: their `inverse`, newest first) */
  restore?: Operation[];
}

/**
 * A co-editor and where they are, for the grid's `collaborators` property
 * (what your app relays from the other grids' `presence-change` events).
 */
export interface Collaborator {
  /** Stable id of the person or session, for `goToCollaborator()` */
  id: string;
  /** The name shown on their cell and read to screen readers */
  name: string;
  /** Their colour (any CSS colour that white text reads on); one is picked from the id when left out */
  color?: string;
  /** The sheet they are on: its id (`getSheetId()`, the workbook's sheet id) */
  sheet: string;
  /** Their active cell, `"row:col"` */
  activeCell: string;
  /** Their selection */
  range?: SelectionRange;
  /** Whether they are editing their active cell */
  editing?: boolean;
}

/** Detail for the `presence-change` event: where this grid's user is now. */
export interface PresenceChangeDetail {
  /** The sheet shown (or the sheet of the cell being edited): its id */
  sheet: string;
  /** The active cell (or the cell being edited), `"row:col"` */
  activeCell: string;
  /** The selection */
  range: SelectionRange;
  /** Whether a cell is being edited */
  editing: boolean;
}

/**
 * Detail for the `format-change` event, fired when cell formatting is
 * modified, and the cancelable `before-format-change` before a user modifies it.
 */
export interface FormatChangeDetail {
  /** Cell keys that were affected */
  cellIds: string[];
  /** The format properties that were applied (empty object for clear) */
  format: CellFormat;
  /** The lines drawn around and inside the selection; `cellIds` has the cells beside it too */
  borders?: RangeBorderChange;
  /** Whether the cells were unlocked (true) or locked for when the sheet is protected */
  unlocked?: boolean;
  /** What triggered the format change */
  source: 'user' | 'undo' | 'redo' | 'programmatic' | 'remote';
}

/**
 * Whether a cell without a value must still be stored, for what else it
 * holds: its format, its read-only flag or its `unlocked` flag. Everything
 * that empties or drops cells (the engine when a spill moves away, clearing,
 * removing a format, leaving spilled values out of stored data) asks this, so a new per-cell flag is
 * added here and in `keptCellFlags()`, not at every one of those places.
 */
export function keepsEmptyCell(
  cell: CellData | Pick<CellData, 'rawValue' | 'format' | 'readOnly' | 'unlocked'> | undefined
): boolean {
  return !!cell && (!!cell.format || !!cell.readOnly || cell.unlocked === true);
}

/** What of a cell outlives its value (see `keepsEmptyCell()`), to copy onto the cell that replaces it. */
export function keptCellFlags(cell: CellData): Pick<CellData, 'format' | 'readOnly' | 'unlocked'> {
  const kept: Pick<CellData, 'format' | 'readOnly' | 'unlocked'> = {};
  if (cell.format) kept.format = cell.format;
  if (cell.readOnly) kept.readOnly = true;
  if (cell.unlocked === true) kept.unlocked = true;
  return kept;
}

/**
 * Compare two CellFormat objects for deep equality (key-order independent).
 * Deep-compares the `numberFormat` and `borders` sub-objects.
 *
 * @param a - First format (or undefined)
 * @param b - Second format (or undefined)
 * @returns `true` if both formats are structurally equal
 */
export function formatsEqual(a: CellFormat | undefined, b: CellFormat | undefined): boolean {
  if (a === b) return true;
  if (!a || !b) return false;
  const keysA = Object.keys(a) as (keyof CellFormat)[];
  const keysB = Object.keys(b) as (keyof CellFormat)[];
  if (keysA.length !== keysB.length) return false;
  return keysA.every((k) => {
    if (k === 'numberFormat') {
      return numberFormatEqual(a.numberFormat, b.numberFormat);
    }
    if (k === 'borders') return bordersEqual(a.borders, b.borders);
    return a[k] === b[k];
  });
}

function numberFormatEqual(a: NumberFormatOptions | undefined, b: NumberFormatOptions | undefined): boolean {
  if (a === b) return true;
  if (!a || !b) return false;
  return a.type === b.type
    && a.decimals === b.decimals
    && a.currencySymbol === b.currencySymbol
    && a.thousandsSep === b.thousandsSep
    && a.datePattern === b.datePattern
    && a.code === b.code;
}

function bordersEqual(a: CellBorders | undefined, b: CellBorders | undefined): boolean {
  return (['top', 'right', 'bottom', 'left'] as const).every(
    (side) => a?.[side]?.style === b?.[side]?.style && a?.[side]?.color === b?.[side]?.color
  );
}

/**
 * Creates a cell key string from row and column indices.
 *
 * @param row - 0-indexed row number
 * @param col - 0-indexed column number
 * @returns A key in `"row:col"` format (e.g. `"0:0"`)
 */
export function cellKey(row: number, col: number): string {
  return `${row}:${col}`;
}

/**
 * Parse a cell key string back to row/col coordinates.
 *
 * @param key - A key in `"row:col"` format (e.g. `"0:0"`)
 * @returns The parsed coordinate
 */
export function parseKey(key: string): CellCoord {
  const [row, col] = key.split(':').map(Number);
  return { row, col };
}

/**
 * Convert a 0-based column index to a column letter (A, B, ... Z, AA, AB...).
 *
 * @param col - 0-indexed column number
 * @returns The column letter(s) (e.g. 0 -> "A", 25 -> "Z", 26 -> "AA")
 */
export function colToLetter(col: number): string {
  let letter = '';
  let c = col;
  while (c >= 0) {
    letter = String.fromCharCode((c % 26) + 65) + letter;
    c = Math.floor(c / 26) - 1;
  }
  return letter;
}

/**
 * Convert a column letter (A, B, ... Z, AA, AB...) to a 0-based index.
 *
 * @param letter - Column letter(s) (e.g. "A", "Z", "AA")
 * @returns 0-indexed column number (e.g. "A" -> 0, "Z" -> 25, "AA" -> 26)
 */
export function letterToCol(letter: string): number {
  let col = 0;
  for (let i = 0; i < letter.length; i++) {
    col = col * 26 + (letter.charCodeAt(i) - 64);
  }
  return col - 1;
}

/**
 * Convert a cell reference string to a CellCoord.
 * Supports absolute/mixed references: `$A$1`, `$A1`, `A$1`.
 *
 * @param ref - Cell reference (e.g. "A1", "$B$3")
 * @returns The 0-indexed coordinate
 * @throws {Error} If the reference format is invalid
 */
export function refToCoord(ref: string): CellCoord {
  const stripped = ref.replace(/\$/g, '');
  const match = stripped.match(/^([A-Z]+)(\d+)$/i);
  if (!match) throw new Error(`Invalid cell reference: ${ref}`);
  const col = letterToCol(match[1].toUpperCase());
  const row = parseInt(match[2], 10) - 1; // 1-indexed to 0-indexed
  return { row, col };
}

/**
 * Convert a CellCoord to a cell reference string like "A1".
 *
 * @param coord - The 0-indexed coordinate
 * @returns Cell reference string (e.g. `{row: 0, col: 0}` -> "A1")
 */
export function coordToRef(coord: CellCoord): string {
  return `${colToLetter(coord.col)}${coord.row + 1}`;
}
