import { LitElement, html, css, nothing, svg } from 'lit';
import { customElement, property, state, query } from 'lit/decorators.js';
import { keyed } from 'lit/directives/keyed.js';
import { repeat } from 'lit/directives/repeat.js';
import { inlineStyle } from './directives/inline-style.js';
import {
  type CellCoord,
  type CellData,
  type CellFormat,
  type CellValue,
  type GridData,
  type SelectionRange,
  type FormulaFunction,
  type CellChangeDetail,
  type SelectionChangeDetail,
  type SelectionInfo,
  type HistoryChangeDetail,
  type DataChangeDetail,
  type FormatChangeDetail,
  type DataChangeOperation,
  type CellEditStartDetail,
  type ProposedChange,
  type BeforeChangeDetail,
  type CellValidator,
  type ValidationRule,
  type ValidationErrorDetail,
  type StructureChangeDetail,
  type SortDirection,
  type SortKey,
  type SortOptions,
  type SortDetail,
  type ColumnResizeDetail,
  type FreezeChangeDetail,
  type FilterColumn,
  type FilterInfo,
  type FilterChangeDetail,
  type NumberFormatOptions,
  type ConditionalFormatChangeDetail,
  type ConditionalFormatPreset,
  type ConditionalFormatResult,
  type ConditionalFormatRule,
  type ConditionalFormatRuleInput,
  type ConditionalFormatStyle,
  type CellArray,
  type CellArrayItem,
  type ListConversionDetail,
  type AddSheetOptions,
  type SheetInfo,
  type SheetSizeOptions,
  type WorkbookLoadDetail,
  type ResolvedName,
  type RecalculateDetail,
  type ViewportRange,
  type SheetChangeDetail,
  type SheetsChangeDetail,
  type SheetProtection,
  type ProtectionChangeDetail,
  type DefinedName,
  type NamesChangeDetail,
  type FormulaFunctionOptions,
  type OperationDetail,
  type ApplyRemoteOptions,
  type RejectTransactionOptions,
  type Collaborator,
  type PresenceChangeDetail,
  type ObjectsChangeDetail,
  type AddChartOptions,
  type AddSparklinesOptions,
  type AddTableOptions,
  type ChartChanges,
  type SheetChart,
  type SheetSparkline,
  type TableChanges,
  type TableInfo,
  type PivotTarget,
  cellKey,
  colToLetter,
  coordToRef,
  dateToSerial,
  formatNumber,
  formatsEqual,
  keepsEmptyCell,
  keptCellFlags,
  parseKey,
  refToCoord,
} from './types.js';
import { SelectionManager, findDataEdge } from './controllers/selection-manager.js';
import { parseDelimited, serializeDelimited } from './utils/delimited.js';
import { literalFor } from './utils/literal.js';
import {
  adjustFormulaForStructureChange,
  renameIsCaptured,
  renameNameInFormula,
  shiftIndex,
  type StructureChange,
} from './utils/references.js';
import { currentRegion } from './utils/current-region.js';
import { compareSortValues, sortValueOf, type SortValue } from './utils/sort.js';
import { canonicalLiteral, parseInput, parseLocalInput } from './utils/input-parse.js';
import { canonicalizeFormula, localizeFormula } from './utils/formula-locale.js';
import { type LocaleDefinition, resolveLocale } from './locale/locale.js';
import { type Localization, type MessageParams, resolveLocalization } from './i18n/messages.js';
import type { CollabStrings, GridStrings, SpreadsheetStringsOverride } from './i18n/strings.js';
import { arrayToFormula, listItemsOf, listToFormula, listToText, looksLikeList, parseListText } from './utils/list.js';
import { formatSeriesNumber, seriesFor } from './utils/series.js';
import { EvalTimeoutError, FormulaEngine, isValidName, renameSheetInFormula } from './engine/formula-engine.js';
import { arrayScalars, filterCellMatches, filteredRows } from './engine/filter.js';
import { applyDisplay, displayText, hasTextFormat, localArrayItemText, localArrayText, numberFormatOf, plainNumber, prepareCells, setPivotFormats } from './engine/display.js';
import { changeCodeDecimals } from './formats/decimals.js';
import { editingFormat, numberFormatKind } from './formats/options.js';
import {
  type Workbook,
  type WorkbookCell,
  type WorkbookLimits,
  type WorkbookName,
  type WorkbookSheet,
  DEFAULT_WORKBOOK_LIMITS,
  requiredVersion,
  cellEntries,
  parseWorkbook,
} from './engine/workbook.js';
import { hasOwn } from './utils/json.js';
import { sheetPrefix } from './engine/parser.js';
import { engineChartCells } from './engine/chart-cells.js';
import { foldCase } from './engine/values.js';
import { freeSheetName, nextSheetName, validateSheetName } from './utils/sheet-names.js';
import { randomUuid } from './utils/ids.js';
import { cloneCell, hasContent, sheetSizeFor, storedCell } from './utils/cells.js';
import { ClipboardManager, computedLiteral } from './controllers/clipboard-manager.js';
import {
  ConditionalFormatEvaluator,
  adjustRulesForStructureChange,
  clearRulesInRange,
  cloneConditionalRule,
  conditionalFormatPreset,
  conditionalRulesEqual,
  describeCondition,
  mapRuleFormulas,
  normalizeConditionalRule,
  rangeToA1,
} from './utils/conditional-format.js';
import { filterAfterStructureChange, frozenAfterStructureChange, widthsAfterStructureChange } from './utils/structure.js';
import {
  type AddSheetOperation,
  type CellWrite,
  type MoveSheetOperation,
  type RemoveSheetOperation,
  type RenameSheetOperation,
  type SortOperation,
  type Operation,
  type RemoveNameOperation,
  type RenameNameOperation,
  type SetCellsOperation,
  type SetNameOperation,
  type Transaction,
  type TransactionSource,
  isSequenced,
  parseOperations,
} from './collab/operations.js';
import { applyOperations } from './collab/apply.js';
import { diffNames, diffObjects, diffWorkbooks } from './collab/diff.js';
import { jsonClone } from './utils/json.js';
import {
  type CellDelta,
  type CommandBatch,
  type FilterMenuState,
  type FilterState,
  type SelectionSnapshot,
  type SheetState,
  type SortBatch,
  type StructureBatch,
  type StructureCellDelta,
  type WidthDelta,
  newSheetState,
} from './grid/state-types.js';
import { serializeWorkbookNames, serializeWorkbookSheet } from './grid/workbook-codec.js';
import { type ChoiceRule, type InputRule, choiceInput, numberInstruction, prepareRules, ruleError } from './grid/validation.js';
import {
  type PresenceCache,
  buildPresenceCache,
  formatPresenceAnnouncement,
  parsePresenceKey,
  renderPresenceBadge,
} from './grid/presence.js';
import {
  type CommandRun,
  type CommandSource,
  followRun,
  historyCommand,
  needsServer,
  restoreObjects,
  withVettedCells,
  withoutNewer,
  writtenCells,
} from './grid/commands.js';
import { type HostDialog, type HostViewport, type MenuEntry, type ObjectsHost, type Step, type UserEdit, combineExtensions } from './grid/objects-host.js';
import type { SheetView } from './objects/command.js';
import type { PivotModel } from './pivot/model.js';
import { ChartsExtension, chartStyles } from './grid/extensions/charts.js';
import { PivotsExtension, type PivotInfo, pivotStyles } from './grid/extensions/pivots.js';
import { TablesExtension, tableStyles } from './grid/extensions/tables.js';
import { createWorkbookView } from './grid/workbook-view.js';
import type { WorkbookView } from './objects/command.js';
import {
  type OperationsBatch,
  followBatch,
  invertOperations,
  isTableOperation,
  rewriteBatch,
  writtenFields,
} from './collab/batch.js';
import type { RemoveObjectOperation, SetObjectOperation, TableOperation } from './collab/operation-types.js';
import { findObject, withObject, withoutObject } from './objects/collection.js';
import {
  NO_OBJECTS,
  type ObjectKey,
  type SheetObject,
  type SheetObjects,
  OBJECT_KEYS,
  adjustSheetObjects,
  fitSheetObjects,
  mapSheetObjectFormulas,
  objectKind,
  objectsOf,
  withList,
} from './sheet-objects.js';
import { type FormulaRewrite, applyTableOperation, filterOnTable, formulaRewrite, insertedHeaders, tableSheet, usesNamesOf } from './tables/operations.js';
import type { FormulaCell } from './tables/rewrite.js';
import {
  type StaleSummary,
  formatStaleMessage,
  restoreOverCells,
  rewriteBatchFormulas,
  staleCheckedBatch,
  transformBatchOverRemote,
} from './grid/collab-history.js';
import './components/y11n-formula-bar.js';
import type { FormulaBarMode, NameBoxCommitDetail, Y11nFormulaBar } from './components/y11n-formula-bar.js';
import './components/y11n-conditional-format-dialog.js';
import type {
  ConditionalFormatMoveDetail,
  ConditionalFormatSaveDetail,
  Y11nConditionalFormatDialog,
} from './components/y11n-conditional-format-dialog.js';
import { conditionalIcon, conditionalIconStyles } from './components/conditional-icons.js';
import './components/y11n-sheet-tabs.js';
import type { Y11nSheetTabs } from './components/y11n-sheet-tabs.js';
import './components/y11n-name-manager.js';
import type { NameGoDetail, NameRemoveDetail, NameSaveDetail, Y11nNameManager } from './components/y11n-name-manager.js';
import type { ToolbarAction, ToolbarItem } from './components/y11n-toolbar.js';

type ChangeSource = NonNullable<DataChangeDetail['source']>;

/**
 * Lay out a sorted list of rendered indices across `total` slots, emitting
 * a spacer for every run of unrendered slots so the CSS grid keeps its geometry.
 */
function layoutWithGaps<T>(
  indices: number[],
  total: number,
  item: (index: number) => T,
  gap: (start: number, size: number) => T
): T[] {
  const out: T[] = [];
  let next = 0;
  for (const i of indices) {
    if (i > next) out.push(gap(next, i - next));
    out.push(item(i));
    next = i + 1;
  }
  if (total > next) out.push(gap(next, total - next));
  return out;
}

/** Index of the first element of a sorted array that is >= `value` (its length if none). */
function lowerBound(sorted: ArrayLike<number>, value: number): number {
  let lo = 0;
  let hi = sorted.length;
  while (lo < hi) {
    const mid = (lo + hi) >> 1;
    if (sorted[mid] < value) lo = mid + 1;
    else hi = mid;
  }
  return lo;
}

/** Contiguous `[start, end)` indices plus any `extras` outside that window, sorted. */
function windowWithExtras(start: number, end: number, extras: number[]): number[] {
  const out: number[] = [];
  for (let i = start; i < end; i++) out.push(i);
  for (const e of extras) {
    if ((e < start || e >= end) && !out.includes(e)) out.push(e);
  }
  return out.sort((a, b) => a - b);
}

/** The text of one value of a cell that holds several, as shown in the values popup and the filter menu. */
function arrayItemText(item: CellArrayItem): string {
  if (item === null) return '';
  if (typeof item === 'object') return `{${arrayText(item)}}`;
  return typeof item === 'boolean' ? (item ? 'TRUE' : 'FALSE') : String(item);
}

function arrayText(array: CellArray): string {
  const rows: string[] = [];
  for (let r = 0; r < array.rows; r++) {
    rows.push(array.values.slice(r * array.cols, (r + 1) * array.cols).map(arrayItemText).join(', '));
  }
  return array.cols === 1 ? rows.join(', ') : rows.join('; ');
}

/** "list of 3 items" / "array of 2 rows and 3 columns", for announcements. */
function describeArray(array: CellArray, l10n: Localization): string {
  const strings = l10n.strings.grid;
  if (array.cols === 1 || array.rows === 1) {
    return l10n.t(strings.arrayList, { count: array.rows * array.cols });
  }
  return l10n.t(strings.arrayTable, { rows: array.rows, cols: array.cols });
}

/** The refusal message for inserting or deleting rows or columns. */
function structureRefusal(kind: 'insert' | 'delete', axis: 'row' | 'col'): keyof GridStrings {
  if (kind === 'insert') return axis === 'row' ? 'cannotInsertRows' : 'cannotInsertColumns';
  return axis === 'row' ? 'cannotDeleteRows' : 'cannotDeleteColumns';
}

/** Icons of a cell that holds several values: a list, and a grid for a 2D array. */
const LIST_ICON = svg`<svg viewBox="0 0 12 12" width="12" height="12" aria-hidden="true"><path d="M1 2.5h1.5M4.5 2.5H11M1 6h1.5M4.5 6H11M1 9.5h1.5M4.5 9.5H11" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linecap="round"/></svg>`;
const ARRAY_ICON = svg`<svg viewBox="0 0 12 12" width="12" height="12" aria-hidden="true"><path d="M1.5 1.5h9v9h-9zM1.5 6h9M6 1.5v9" fill="none" stroke="currentColor" stroke-width="1.2"/></svg>`;

/** Filter button icons: a dropdown chevron, and a funnel for a filtered column. */
const CHEVRON_ICON = svg`<svg viewBox="0 0 10 10" width="10" height="10" aria-hidden="true"><path d="M1.5 3.5 5 7l3.5-3.5" fill="none" stroke="currentColor" stroke-width="1.5"/></svg>`;
const FUNNEL_ICON = svg`<svg viewBox="0 0 10 10" width="10" height="10" aria-hidden="true"><path d="M1 1.5h8L6 5.2V9L4 8V5.2z" fill="currentColor"/></svg>`;

const ARROW_DELTAS: Record<string, [number, number]> = {
  ArrowUp: [-1, 0],
  ArrowDown: [1, 0],
  ArrowLeft: [0, -1],
  ArrowRight: [0, 1],
};

/**
 * A cell write for `_buildCellBatch`. `format: undefined` leaves the cell's
 * format alone, `null` clears it, and an object replaces it.
 */
/** What a paste brings over: everything, only values (no formulas or formats), or only formats. */
export type PasteMode = 'all' | 'values' | 'formats';

/** Options for `paste()`. */
export interface PasteSpecialOptions {
  /** Default: 'all' */
  mode?: PasteMode;
  /** Swap rows and columns. Default: false */
  transpose?: boolean;
}

/** What the status bar shows for the selection (`_selectionSummary()`). */
interface SelectionSummary {
  count: number;
  /** Formatted sum of the number cells; undefined when there are none */
  sum?: string;
  average?: string;
}

/** Order cell keys in reading order (row, then column). */
function compareKeys(a: string, b: string): number {
  const pa = parseKey(a);
  const pb = parseKey(b);
  return pa.row - pb.row || pa.col - pb.col;
}

/** Two sets of custom column widths are the same. */
function sameWidths(a: ReadonlyMap<number, number>, b: ReadonlyMap<number, number>): boolean {
  if (a.size !== b.size) return false;
  for (const [col, width] of a) if (b.get(col) !== width) return false;
  return true;
}

/** What applying one remote transaction carries along (`applyRemote()`). */
interface RemoteContext {
  /** Who made the change: a co-editor, or a command of this grid (`_runOperations()`) */
  source: ChangeSource;
  author?: string;
  skip(op: Operation, reason: string): void;
  /** Say nothing (a rollback of the user's own change, which is announced as a whole) */
  quiet?: boolean;
}

/**
 * A sequenced user action in collaborative mode: what it means to do, so it
 * can be proposed again on the workbook as it is when the server refused it.
 * `stale` marks one that can no longer be made.
 */
type Intent = { stale?: boolean } & (
  | { kind: 'structure'; sheet: number; change: StructureChange; done?: () => void }
  | { kind: 'sort'; sheet: number; spec: Omit<SortDetail, 'source'>; targets: number[]; order: number[]; recompute?: boolean }
  | { kind: 'history'; step: 'undo' | 'redo'; batch: CommandBatch }
  | { kind: 'sheet'; op: AddSheetOperation | RemoveSheetOperation | RenameSheetOperation | MoveSheetOperation; done?(): void }
  | { kind: 'names'; ops: Operation[] }
  | { kind: 'command'; run: CommandRun }
);

/** What an intent is called in announcements about it. */
function intentAction(intent: Intent): keyof CollabStrings {
  switch (intent.kind) {
    case 'structure':
      return 'actionStructure';
    case 'sort':
      return 'actionSort';
    case 'history':
      return intent.step === 'undo' ? 'actionUndo' : 'actionRedo';
    case 'sheet':
      return 'actionSheet';
    case 'names':
      return 'actionNames';
    case 'command':
      return intent.run.source === 'undo' ? 'actionUndo' : intent.run.source === 'redo' ? 'actionRedo' : 'actionObject';
  }
}

/**
 * A row/column change the user asked for, moved over one a co-editor made
 * first, as the user meant it: an insertion stays above the same content, a
 * deletion deletes the rows that are left of those it named. Null when it no
 * longer can be made (the rows are gone, or rows were inserted among them).
 */
export function transformStructureChange(mine: StructureChange, over: StructureChange): StructureChange | null {
  if (mine.axis !== over.axis) return { ...mine };
  const overEnd = over.index + over.count;
  if (mine.kind === 'insert') {
    if (over.kind === 'insert') return over.index <= mine.index ? { ...mine, index: mine.index + over.count } : { ...mine };
    if (mine.index >= overEnd) return { ...mine, index: mine.index - over.count };
    if (mine.index > over.index) return { ...mine, index: over.index };
    return { ...mine };
  }
  const end = mine.index + mine.count;
  if (over.kind === 'insert') {
    if (over.index <= mine.index) return { ...mine, index: mine.index + over.count };
    if (over.index >= end) return { ...mine };
    return null;
  }
  const overlap = Math.max(0, Math.min(end, overEnd) - Math.max(mine.index, over.index));
  const count = mine.count - overlap;
  if (count <= 0) return null;
  const index = mine.index < over.index ? mine.index : mine.index >= overEnd ? mine.index - over.count : over.index;
  return { ...mine, index, count };
}

interface CellUpdate {
  id: string;
  value: string;
  format?: CellFormat | null;
}

/** Options for `toCSV()`. */
/** Options for `loadWorkbook()`. */
export interface LoadWorkbookOptions {
  /** Cells by sheet id that replace the stored ones: a local sheet's cells, which are never stored. A sheet grows to hold them */
  sheetCells?: Record<string, GridData | Record<string, WorkbookCell>>;
  /** Keep the shown sheet, and each sheet's selection and scroll position, where the sheet still exists */
  preserveView?: boolean;
  /** Keep the undo history of sheets that still exist (for a host reloading the same workbook) */
  preserveHistory?: boolean;
  /** Bounds for the check (`parseWorkbook()`) */
  limits?: Partial<WorkbookLimits>;
}

/** Options for `getWorkbook()`. */
export interface GetWorkbookOptions {
  /** Ids of sheets whose cells are left out (local sheets' cells always are) */
  omitCells?: string[];
}

export interface CSVExportOptions {
  /** Range to export. Default: from A1 to the last row/column that has content. */
  range?: SelectionRange;
  /** Field separator. Default: `,` */
  delimiter?: string;
  /** Export computed display values (default) or raw values (formulas). */
  values?: 'display' | 'raw';
}

/** Detail for `locale-change`: the grid's `locale` (null when unset). */
export interface LocaleChangeDetail {
  locale: string | null;
}

/** Options for `findCells()`. */
export interface FindOptions {
  /** Match upper/lower case exactly. Default: false */
  matchCase?: boolean;
  /** Search raw values (formula text) instead of displayed values. Default: false */
  formulas?: boolean;
}

/** Options for `fromCSV()`. */
export interface CSVImportOptions {
  /** Field separator. Default: `,` */
  delimiter?: string;
  /** Top-left cell to write to. Default: A1 */
  start?: CellCoord;
  /** Reject the entire import with a CSVOverflowError if any field would be clipped. */
  strict?: boolean;
  /** Import fields as literal text using the same conversion as literalCell(). */
  literal?: boolean;
}

/** The grid size a strict import needs, including its start offset. */
export class CSVOverflowError extends RangeError {
  constructor(
    readonly requiredRows: number,
    readonly requiredCols: number,
    readonly droppedFields: number
  ) {
    super(`fromCSV requires ${requiredRows} rows and ${requiredCols} columns (${droppedFields} fields outside the grid)`);
    this.name = 'CSVOverflowError';
  }
}

const STRUCTURE_OPERATIONS: Record<string, DataChangeOperation> = {
  'insert:row': 'insert-rows',
  'delete:row': 'delete-rows',
  'insert:col': 'insert-columns',
  'delete:col': 'delete-columns',
};

/** What canonical raw text reads as a plain number (`1.5`, `-.5`, `1e3`). */
const CANONICAL_NUMBER_TEXT = /^[+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?$/i;

/**
 * Today's date as `YYYY-MM-DD` (or a locale's typed pattern, tr
 * `DD.MM.YYYY`), which typed input reads back as a date (Ctrl+;).
 */
function todayText(locale?: LocaleDefinition | null): string {
  const d = new Date();
  if (locale) return formatNumber(todaySerial(), { type: 'date', datePattern: locale.date.pattern });
  const pad = (n: number) => String(n).padStart(2, '0');
  return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
}

/** Today's date as a date serial number, for conditional-format date rules. */
function todaySerial(): number {
  const d = new Date();
  return dateToSerial(d.getFullYear(), d.getMonth(), d.getDate());
}

/** The current time as `HH:mm`, which typed input reads back as a time (Ctrl+Shift+;). */
function currentTimeText(): string {
  const d = new Date();
  const pad = (n: number) => String(n).padStart(2, '0');
  return `${pad(d.getHours())}:${pad(d.getMinutes())}`;
}

/**
 * `<y11n-spreadsheet>` -- An accessible spreadsheet web component.
 *
 * Implements the WAI-ARIA Grid pattern with:
 * - Roving tabindex and full keyboard navigation (arrows, Tab, Home/End, Ctrl+arrows)
 * - Recursive-descent formula engine (`=SUM(A1:B5)`, `=IF(...)`, etc.)
 * - Copy/cut/paste via the Clipboard API (HTML table + TSV formats)
 * - Undo/redo command history (up to 100 entries)
 * - Virtual rendering for large grids (only visible cells + buffer are in the DOM)
 * - Cell formatting (bold, italic, colors, number formats, etc.)
 *
 * @fires cell-change - When a single cell value is edited
 * @fires selection-change - When the selected range changes
 * @fires history-change - When undo or redo becomes available or stops being available
 * @fires data-change - On bulk updates (paste, cut, clear, undo/redo)
 * @fires format-change - When cell formatting is modified
 * @fires cell-edit-start - Before the inline editor or a validation picker opens (cancelable)
 * @fires before-change - Before a user edit, paste, cut, clear or fill is applied (cancelable)
 * @fires validation-error - When a validation rule or `validateCell` rejects one or more values
 * @fires before-structure-change - Before a user inserts or deletes rows/columns (cancelable)
 * @fires structure-change - After rows/columns are inserted or deleted
 * @fires before-sort - Before a user sorts a range (cancelable)
 * @fires sort-change - After a range is sorted (also on undo/redo)
 * @fires before-column-resize - Before a user resizes columns (cancelable)
 * @fires column-resize - After column widths change (also on undo/redo)
 * @fires freeze-change - After the frozen rows/columns change (not when the properties are set directly)
 * @fires before-conditional-format-change - Before a user changes the conditional-format rules (cancelable)
 * @fires conditional-format-change - After the conditional-format rules change (also on undo/redo)
 * @fires locale-change - After the `locale` or `strings` property changed
 * @fires presence-change - When the sheet shown, the active cell, the selection or whether a cell is edited changes
 *
 * @csspart editor - The inline cell editor input element
 * @csspart validation-message - The message shown under the editor when a value is rejected
 */
@customElement('y11n-spreadsheet')
export class Y11nSpreadsheet extends LitElement {
  // ─── Public Properties ──────────────────────────────

  /** Number of rows in the grid. Default: 100 */
  @property({ type: Number }) rows = 100;
  /** Number of columns in the grid. Default: 26 */
  @property({ type: Number }) cols = 26;
  /** The sparse grid data map. Set externally or via `setData()`. */
  @property({ attribute: false }) data: GridData = new Map();
  /** When true, all editing is disabled. Default: false */
  @property({ type: Boolean, attribute: 'read-only', reflect: true }) readOnly = false;
  /**
   * Milliseconds a recalculation (loading a workbook included) may take.
   * When it runs out, the formulas it had not finished show `#BUSY!`, keep
   * their text and are tried again with the next change; the stop is
   * announced. Unset (the default): no limit. For workbooks from people
   * other than the reader, so a costly one cannot freeze the page.
   */
  @property({ type: Number, attribute: 'calc-budget' }) calcBudget: number | null = null;
  /**
   * Protects the workbook's structure: users cannot add, delete, rename or
   * move sheets, or change defined names. Programmatic calls are not
   * restricted. Setting it fires `protection-change`. Default: false
   */
  @property({ type: Boolean, attribute: 'structure-protected', reflect: true })
  get structureProtected(): boolean {
    return this._structureProtected;
  }
  set structureProtected(value: boolean) {
    const next = !!value;
    if (next === this._structureProtected) return;
    this._structureProtected = next;
    this._dispatchProtectionChange({ kind: 'structure', sheet: null, protection: null });
  }
  private _structureProtected = false;
  /** Accessible label for the grid. Default: 'Spreadsheet' */
  @property({ type: String, attribute: 'grid-label' }) gridLabel = 'Spreadsheet';
  /** Zero-based row containing column headings for Alt+Shift+H. */
  @property({ type: Number, attribute: 'header-row' }) headerRow: number | null = null;
  /** Zero-based column containing row labels for Alt+Shift+H. */
  @property({ type: Number, attribute: 'label-column' }) labelColumn: number | null = null;
  /** Record of custom formula functions to register, keyed by name. */
  @property({ attribute: false }) functions: Record<string, FormulaFunction> = {};
  /**
   * Optional validator for values the user enters (typing, formula bar,
   * paste, fill). Return an error message to reject a value, or null/undefined
   * to accept it. Clearing a cell is never validated.
   */
  @property({ attribute: false }) validateCell?: CellValidator;
  /**
   * Fixed-address user input rules. Set a new array when a rule changes.
   * The first matching rule runs before validateCell. Clearing is always allowed.
   */
  @property({ attribute: false })
  get validationRules(): readonly ValidationRule[] {
    return this._validationRules;
  }
  set validationRules(rules: readonly ValidationRule[]) {
    this._inputRules = prepareRules(rules);
    this._validationRules = rules;
    this._clipboardManager.readLabel = this._inputRules.some(rule => rule.type === 'list')
      ? (key, text) => {
          const rule = this._ruleFor(key);
          return rule?.type === 'list' ? choiceInput(rule, text) : undefined;
        }
      : null;
  }
  private _validationRules: readonly ValidationRule[] = [];
  private _inputRules: readonly InputRule[] = [];
  /**
   * Number of rows at the top that stay in view while scrolling. At least
   * one row always scrolls. Default: 0
   */
  @property({ type: Number, attribute: 'frozen-rows', reflect: true }) frozenRows = 0;
  /**
   * Number of columns at the left that stay in view while scrolling. At
   * least one column always scrolls. Default: 0
   */
  @property({ type: Number, attribute: 'frozen-cols', reflect: true }) frozenCols = 0;
  /**
   * When true, typed values are stored exactly as entered. By default, as in
   * Excel, input like `15%`, `$1,200`, `1,234.5`, `2026-01-05` or `14:30` is
   * stored as a number and the cell gets the matching number format.
   */
  @property({ type: Boolean, attribute: 'raw-input' }) rawInput = false;
  /**
   * When true, the sheet tabs are shown even with a single sheet, so users
   * can add sheets. With more than one sheet the tabs always show.
   */
  @property({ type: Boolean, attribute: 'sheet-tabs' }) sheetTabs = false;
  /** When true, the status bar under the grid (Sum, Average, Count of the selection) is hidden. */
  @property({ type: Boolean, attribute: 'hide-status-bar' }) hideStatusBar = false;
  /**
   * The reader's locale (BCP-47, e.g. `tr-TR`): how numbers, dates, lists and
   * formulas are shown and typed, and the language of the grid's text. Stored
   * values stay canonical (en-US). Unset: exactly the behaviour without
   * localisation (English text, canonical numbers, the browser's collator).
   */
  @property({ type: String, attribute: 'locale' }) locale: string | undefined;
  /** Messages to replace, by part (`{ grid: { … } }`), over the locale's own table. */
  @property({ attribute: false }) strings: SpreadsheetStringsOverride | undefined;
  /**
   * The workbook's calculation locale (BCP-47): how formulas read numbers
   * and dates in text and write numbers as text (`VALUE("1,5")`,
   * `"Toplam: "&A1`, Turkish casing in UPPER). Workbook data, saved by
   * `getWorkbook()` and set by `loadWorkbook()`, the same for every reader
   * and the server; never the reader's `locale`. Default: `en-US`
   */
  @property({ type: String, attribute: 'calc-locale' }) calcLocale = 'en-US';
  /**
   * Co-editing through a server that orders changes (`CollabSession`): the
   * user's sequenced actions (inserting or deleting rows or columns, sorting,
   * their undo and redo, sheet and name changes) are proposed, emitted with
   * `applied: false`, and made only when `confirmTransaction()` says the
   * server accepted them; another sequenced action waits behind one that is
   * proposed. Cell edits, formats, widths, frozen panes and rules still apply
   * at once. Programmatic calls always apply at once (`applied: true`).
   */
  @property({ type: Boolean, reflect: true }) collaborative = false;
  /**
   * Where co-editors are: each gets an outline and a name tag on their
   * active cell when their sheet is shown, read to screen readers on landing
   * there (Alt+Shift+P reads everyone's position). Set a new array when
   * anything changes; the grid never changes it. Your app fills it from the
   * other grids' `presence-change` events. Default: none
   */
  @property({ attribute: false }) collaborators: Collaborator[] = [];

  /**
   * Whether a table grows when the user types or pastes right below or beside
   * it, and a formula typed into an empty column of a table fills the column.
   * Set `.autoExpandTables=${false}` to turn both off.
   */
  @property({ attribute: false }) autoExpandTables = true;

  // ─── Internal State ─────────────────────────────────

  @state() private _isEditing = false;
  @state() private _editValue = '';
  @state() private _formulaBarMode: FormulaBarMode = 'raw';
  /** When true, the next render should reposition the editor cursor (set on edit start / ref mode) */
  private _editorNeedsCursorReset = false;

  /** Whether arrow keys are currently selecting a cell reference in a formula */
  @state() private _refMode = false;

  /** Screen reader announcement text for mode changes */
  @state() private _modeAnnouncement = '';
  @state() private _contextRequest = 0;

  /** Validation message for the value in the editor, shown below it */
  @state() private _validationMessage = '';
  @state() private _choicePicker: { key: string; rule: ChoiceRule; revision: number } | null = null;

  /** Find bar state */
  @state() private _findOpen = false;
  @state() private _findQuery = '';
  @state() private _findStatus = '';

  /** Cells a fill-handle drag would fill, for the drag preview */
  @state() private _fillPreview: SelectionRange | null = null;

  /** The open filter menu, if any */
  @state() private _filterMenu: FilterMenuState | null = null;
  /** The open Paste Special dialog's choices, or null when it is closed */
  @state() private _pasteSpecial: Required<PasteSpecialOptions> | null = null;
  /** Whether the name manager is open */
  @state() private _nameManagerOpen = false;
  /** Outcome of the last change made in the name manager, announced inside it */
  @state() private _nameManagerStatus = '';
  private _nameManagerCleanup: (() => void) | null = null;
  /** Whether the conditional-format rule manager is open */
  @state() private _cfManagerOpen = false;
  /** Outcome of the last change made in the rule manager, announced inside it */
  @state() private _cfManagerStatus = '';

  /** The open values popup of a cell that holds several values: its cell, and the path into nested arrays */
  @state() private _arrayCard: { key: string; path: number[] } | null = null;
  private _arrayCardCleanup: (() => void) | null = null;
  /** Whether the text in the editor is a list's items (so committing it writes a list) */
  private _editListMode = false;
  /**
   * The sheet of the cell being edited. While a formula is edited, another
   * sheet can be shown to pick a reference on it; committing or cancelling
   * shows this sheet again.
   */
  private _editSheetId = 1;
  /** Set while a reference is being picked with the pointer, so the editor losing focus doesn't commit */
  private _refPickPointer = false;
  /** The ranges of the defined names that refer to cells, for the Name Box; null until needed */
  private _nameRanges: Array<{ name: string; sheet: string; start: CellCoord; end: CellCoord }> | null = null;
  /** The spill range the active cell is part of, outlined while it is active */
  private _activeSpill: SelectionRange | null = null;

  /** Track scroll position for virtual rendering */
  @state() private _scrollTop = 0;
  @state() private _scrollLeft = 0;

  // ─── DOM Refs ───────────────────────────────────────

  @query('#editor') private _editor!: HTMLInputElement;
  @query('#find-input') private _findInput?: HTMLInputElement;
  @query('.ls-grid') private _grid!: HTMLDivElement;

  // ─── Controllers / Managers ─────────────────────────

  private _selection = new SelectionManager(this, this.rows, this.cols, (row) => this._isRowHidden(row));
  private _formulaEngine = new FormulaEngine({
    filteredRows: (name) => this._hiddenRowsOf(name),
  });
  private _clipboardManager = new ClipboardManager();
  /** Only formulas actually cleared by the last cut can move on the next paste. */
  private _pendingCut: { formulas: Set<string>; mutations: number; claimed: boolean } | null = null;

  /** Internal data store - we keep a separate mutable copy */
  private _internalData: GridData = new Map();
  private _lastSyncedDataRef: GridData | null = null;

  /** The sheets, in tab order (see `SheetState`) */
  private _sheets: SheetState[] = [newSheetState(1, randomUuid(), 'Sheet1', new Map(), 100, 26)];
  private _activeSheetId = 1;
  private _nextSheetId = 2;
  /** The workbook's `meta`, kept as loaded and saved with it */
  private _workbookMeta: Record<string, unknown> | undefined;

  /** This grid's id in the transactions it emits (`Transaction.id` is `clientId:n`) */
  private readonly _clientId = randomUuid();
  private _transactionCount = 0;
  /** Remote transactions that arrived during a progressive paste, applied after it */
  private _remoteQueue: Array<{ tx: Transaction; options: ApplyRemoteOptions }> = [];
  /** What the polite region for remote changes says (see `_announceRemote()`) */
  @state() private _remoteAnnouncement = '';
  private _remotePending: string[] = [];
  private _remoteTimer: ReturnType<typeof setTimeout> | null = null;
  /** Who last wrote a cell remotely, by sheet id and key: named when an undo finds it changed */
  private _remoteWriters = new Map<number, Map<string, string>>();
  /** The proposal waiting for the server (collaborative mode), and the sequenced actions queued behind it */
  private _proposal: { id: string; intent: Intent } | null = null;
  private _intents: Intent[] = [];
  /** Set while a confirmed proposal is applied: its own emission was the proposal, so it is not sent again */
  private _swallowEmit = false;
  /** The inverse each recent applied transaction was emitted with, by id (`rejectTransaction()`) */
  private _inverses = new Map<string, Operation[]>();

  /** Track which cell started editing for commit logic */
  private _editingCellKey: string | null = null;

  private _undoStack: CommandBatch[] = [];
  private _redoStack: CommandBatch[] = [];
  /** What the last `history-change` reported: undo and redo available */
  private _historyReported = '00:0';
  /** What had the focus, outside the grid, when a dialog was opened (see `_returnFocus`) */
  private _dialogOpener: HTMLElement | null = null;
  /** True while an edit is being committed because the focus is moving to a control outside the grid */
  private _focusLeaving = false;
  private readonly _maxHistory = 100;

  /** Reference mode cursor position */
  private _refCursorRow = 0;
  private _refCursorCol = 0;

  /** Start/end positions of the reference text within the formula string */
  private _refInsertStart = 0;
  private _refInsertEnd = 0;

  /** Whether an async paste operation is currently in progress */
  private _pasteInProgress = false;

  /** A formula bar commit made while a large paste was applied, applied when it is done */
  private _barCommitAfterPaste: { value: string; cellRef: string } | null = null;

  /** Clipboard reads and writes and progressive pastes that have not finished, for `settle()` and `busy` */
  private _pending = new Set<Promise<unknown>>();

  /** How to end each pointer drag being followed without applying it (several pointers: several drags) */
  private _gestures = new Set<() => void>();
  /** That of a reference being picked with the pointer, which commitEdit() ends */
  private _endRefPick: (() => void) | null = null;

  /**
   * Bumped whenever rows/columns are inserted or deleted (including undo/redo),
   * so async clipboard work can tell that its cell coordinates went stale.
   */
  private _structureRevision = 0;

  /**
   * Bumped when the data of any sheet is replaced (`setData()` / `data`),
   * which clears that sheet's undo history (`history-change` is reported again).
   */
  private _dataGeneration = 0;
  /**
   * The same per sheet (internal id), also bumped by a remote row/column
   * change: operations on a sheet that started before then must not push
   * history entries or keep writing (e.g. a progressive fill between frames).
   * Replacing one sheet's data leaves work on another alone.
   */
  private _generations = new Map<number, number>();

  /**
   * Bumped by every data change. Cancelable events compare it before and after
   * dispatch to detect a listener that changed the grid reentrantly.
   */
  private _mutationCount = 0;
  /** Bumped when a sheet's protection or its unlocked cells change */
  private _protectionRevision = 0;
  /** `_hasUnlockedCell()` for the sheet, data and protection it was worked out for */
  private _unlockedCache: { key: string; value: boolean } | null = null;
  /** `_selectionSummary()` result for the selection and data it was computed for */
  private _summaryCache: { key: string; value: SelectionSummary | null } | null = null;

  /** Number of cells to process per animation frame during large pastes */
  private static readonly PASTE_CHUNK_SIZE = 500;
  private static readonly INITIAL_VIEW_ROWS = 15;
  private static readonly INITIAL_VIEW_COLS = 8;
  private static readonly ROW_HEADER_WIDTH = 50;

  /**
   * Rendered cell size in px, measured from `--ls-cell-width` /
   * `--ls-cell-height` (see `_measureCellSize()`). Defaults match the CSS
   * fallbacks until the first measurement.
   */
  private _cellSize = { width: 100, height: 28 };

  /** Column widths set by the user or API, in px; other columns use `_cellSize.width` */
  private _colWidths = new Map<number, number>();
  /** Live widths while a header border is dragged, before the resize is committed */
  private _resizePreview: { cols: number[]; width: number } | null = null;
  /** Bumped whenever a column width (or preview) changes, to invalidate `_colLayout` */
  private _colWidthsRevision = 0;
  /** Cached left offsets of every column (`cols + 1` entries), see `_colOffsets()` */
  private _colLayout: { key: string; offsets: Float64Array } | null = null;
  private _measureCanvas: CanvasRenderingContext2D | null | undefined;

  /** The filter, if any (see `FilterState`) */
  private _filter: FilterState | null = null;
  /** Bumped whenever the filter changes, to invalidate `_rowLayout` and stale async work */
  private _filterRevision = 0;
  /** Bumped when any sheet's values or formats may have changed */
  private _contentRevision = 0;
  /** Cached ascending list of the rows not hidden by the filter, see `_visibleRowList()` */
  private _rowLayout: { key: string; visible: Int32Array | null } | null = null;
  /** Removes the filter menu's outside-click listener */
  private _filterMenuCleanup: (() => void) | null = null;
  private _pasteSpecialCleanup: (() => void) | null = null;

  /**
   * Conditional-format rules in priority order. Treated as immutable like
   * `_filter`: every change builds a new array, so undo can hold on to old ones.
   */
  private _cfRules: readonly ConditionalFormatRule[] = [];
  /** Bumped whenever the rules change, to detect a reentrant change during `before-conditional-format-change` */
  private _cfRevision = 0;
  private _cfNextId = 1;
  private _cfManagerCleanup: (() => void) | null = null;
  /** Works out what the rules give each cell, reading values the way sorting does */
  private _cf = new ConditionalFormatEvaluator({
    valueAt: (row, col) => this._cfValue(cellKey(row, col)),
    forEachValue: (range, visit) => {
      const r1 = Math.min(range.end.row, this.rows - 1);
      const c1 = Math.min(range.end.col, this.cols - 1);
      const area = Math.max(0, r1 - range.start.row + 1) * Math.max(0, c1 - range.start.col + 1);
      if (area <= this._internalData.size) {
        for (let r = range.start.row; r <= r1; r++) {
          for (let c = range.start.col; c <= c1; c++) {
            const key = cellKey(r, c);
            if (this._internalData.has(key)) visit(this._cfValue(key));
          }
        }
        return;
      }
      // A range much larger than the data (whole columns): walk the data instead
      for (const key of this._internalData.keys()) {
        const { row, col } = parseKey(key);
        if (row >= range.start.row && row <= r1 && col >= range.start.col && col <= c1) visit(this._cfValue(key));
      }
    },
    expired: () => {
      if (this._cfDeadline === null || Date.now() <= this._cfDeadline) return false;
      this._cfTimedOut = true;
      return true;
    },
    evaluate: (formula, at) => {
      // Against what the grid shows: precedents are read as computed, not computed again
      const result = this._cfEvaluate(formula, at);
      if (!result) return { kind: 'error' };
      switch (result.type) {
        case 'number':
          return { kind: 'number', value: Number(result.displayValue) };
        case 'boolean':
          return { kind: 'boolean', value: result.displayValue === 'TRUE' };
        case 'error':
          return { kind: 'error' };
        default:
          return result.displayValue === '' ? { kind: 'blank' } : { kind: 'text', value: result.displayValue };
      }
    },
    today: todaySerial,
  });
  /** When conditional-format formulas stop being evaluated in this render (`calcBudget`); null: no limit */
  private _cfDeadline: number | null = null;
  /** Set when a conditional-format formula ran out of the budget in this render */
  private _cfTimedOut = false;

  /** A conditional-format formula's value, or null when this render's `calcBudget` ran out (the rule does not apply) */
  private _cfEvaluate(formula: string, at?: CellCoord) {
    if (this._cfDeadline === null) return this._formulaEngine.evaluateCommitted(formula, undefined, at);
    this._formulaEngine.setDeadline(this._cfDeadline);
    try {
      return this._formulaEngine.evaluateCommitted(formula, undefined, at);
    } catch (e) {
      if (!(e instanceof EvalTimeoutError)) throw e;
      // What the rules gave the cells left is not their answer: forgotten after this render
      this._cfTimedOut = true;
      return null;
    } finally {
      this._formulaEngine.setDeadline(null);
    }
  }

  /** `calcBudget` as a number of milliseconds, or null when there is no limit. */
  private get _budgetMs(): number | null {
    const budget = Number(this.calcBudget);
    return this.calcBudget !== null && Number.isFinite(budget) && budget > 0 ? budget : null;
  }

  /** Most rows / columns the values popup shows of one array */
  private static readonly ARRAY_CARD_MAX_ROWS = 200;
  private static readonly ARRAY_CARD_MAX_COLS = 20;
  /** Most values the filter menu lists at once; the search box narrows the rest */
  private static readonly FILTER_MENU_MAX_VALUES = 500;

  private static readonly MIN_COL_WIDTH = 20;
  private static readonly MAX_COL_WIDTH = 2000;
  /** Alt+Shift+Left/Right step, in px */
  private static readonly COL_RESIZE_STEP = 8;
  /** The `_cellSize` object the last render used */
  private _renderedCellSize = this._cellSize;
  private _cellSizeObserver: ResizeObserver | null = null;
  private _viewObserver: ResizeObserver | null = null;

  // ─── Lifecycle ──────────────────────────────────────

  connectedCallback(): void {
    super.connectedCallback();
    // Re-attach after a move in the DOM; the first attach happens in firstUpdated
    if (this.hasUpdated) this._observeCellSize();
  }

  disconnectedCallback(): void {
    super.disconnectedCallback();
    this._cellSizeObserver?.disconnect();
    this._viewObserver?.disconnect();
    this._closeChoicePicker(false);
    this._closeFilterMenu(false);
    this._closePasteSpecial(false);
    this.closeConditionalFormatManager(false);
    this._closeObjectDialog(false);
    this.closeCellValues(false);
    this.closeNameManager(false);
    if (this._remoteTimer !== null) clearTimeout(this._remoteTimer);
    this._remoteTimer = null;
  }

  protected firstUpdated(): void {
    // Measure synchronously so API calls right after the first render
    // (scrolling, editor placement) already use the real size. The re-render
    // with it is left to the ResizeObserver's initial callback: requesting an
    // update from firstUpdated trips Lit's change-in-update warning.
    this._measureCellSize();
    if (!this._observeCellSize() && this._cellSize !== this._renderedCellSize) this.requestUpdate();
  }

  willUpdate(changedProps: Map<string, unknown>): void {
    if (changedProps.has('calcLocale') && this._formulaEngine.calcLocale !== resolveLocale(this.calcLocale || undefined).tag) {
      this._formulaEngine.setCalcLocale(this.calcLocale || undefined);
      this._recalcAll();
    }
    if (changedProps.has('locale') || changedProps.has('strings')) {
      this._localeChanged = true;
      // Rule labels (announced and hidden in cells) are in the grid's language
      this._cf.localization = this._l10n;
    }
    let resized = false;
    if (changedProps.has('rows') || changedProps.has('cols')) {
      this.rows = Math.max(1, Math.round(this.rows));
      this.cols = Math.max(1, Math.round(this.cols));
      this._selection.setBounds(this.rows, this.cols);
      resized = this._syncEngineSize();
    }
    if (changedProps.has('data') && this.data !== this._lastSyncedDataRef) {
      this._syncData();
    }
    if (resized) {
      // The size bounds spills and whole-column references, also for formulas on other sheets
      this._recalcAll();
    }
    if (changedProps.has('readOnly') && this.readOnly && this._isEditing) {
      // The grid became read-only mid-edit: discard the edit
      this._exitRefMode();
      this._cancelEdit();
    }
    if (this._choicePicker) {
      if (this._arrayCard || this._filterMenu || this._pasteSpecial || this._cfManagerOpen || this._nameManagerOpen) {
        this._closeChoicePicker(false);
      } else if (!this._choiceCurrent()) {
        this._closeChoicePicker(true);
      }
    }
    if (changedProps.has('functions')) {
      // On first render the old value is undefined and this.functions is the
      // default empty object.  Skip the setFunctions call in that case so we
      // don't wipe out functions added imperatively via registerFunction().
      const prev = changedProps.get('functions') as Record<string, FormulaFunction> | undefined;
      if (prev !== undefined || Object.keys(this.functions).length > 0) {
        this._formulaEngine.setFunctions(this.functions);
        this._recalcAll();
      }
    }
  }

  // ─── Public API Methods ─────────────────────────────

  /**
   * Returns a shallow copy of the current grid data.
   *
   * @returns A new Map containing all cell data
   */
  getData(): GridData {
    const copy: GridData = new Map();
    for (const [key, cell] of this._internalData) {
      copy.set(key, cloneCell(cell));
    }
    return copy;
  }

  /**
   * Replaces the entire grid data and resets undo/redo history.
   *
   * @param data - The new sparse grid data map
   */
  setData(data: GridData): void {
    this.data = data;
    this._syncData();
    this.requestUpdate();
  }

  /**
   * Register a custom formula function at runtime.
   * Triggers a full recalculation of all formulas.
   *
   * @param name - Function name (will be uppercased for lookup)
   * @param fn - The function implementation
   */
  registerFunction(name: string, fn: FormulaFunction, options?: FormulaFunctionOptions): void {
    this._formulaEngine.registerFunction(name, fn, options);
    this._recalcAll();
  }

  /**
   * Serialize grid contents as CSV (or TSV etc. via `delimiter`).
   * By default exports display values from A1 to the last row and column
   * that contain a value.
   *
   * @param options - Range, delimiter, and whether to export display or raw values
   * @returns The delimited text (rows joined with `\n`); empty string for an empty grid
   */
  toCSV(options: CSVExportOptions = {}): string {
    const { delimiter = ',', values = 'display' } = options;
    let range = options.range;
    if (!range) {
      let maxRow = -1;
      let maxCol = -1;
      for (const [key, cell] of this._internalData) {
        if (!hasContent(cell)) continue;
        const { row, col } = parseKey(key);
        if (row > maxRow) maxRow = row;
        if (col > maxCol) maxCol = col;
      }
      if (maxRow < 0) return '';
      range = { start: { row: 0, col: 0 }, end: { row: maxRow, col: maxCol } };
    }

    const rows: string[][] = [];
    for (let r = range.start.row; r <= range.end.row; r++) {
      const fields: string[] = [];
      for (let c = range.start.col; c <= range.end.col; c++) {
        const cell = this._internalData.get(cellKey(r, c));
        fields.push((values === 'raw' ? cell?.rawValue : cell?.displayValue) ?? '');
      }
      rows.push(fields);
    }
    return serializeDelimited(rows, delimiter);
  }

  /**
   * Write CSV (or TSV etc. via `delimiter`) text into the grid starting at
   * `start` (default A1). Values beginning with `=` become formulas. Values
   * outside the grid's `rows`/`cols` are dropped, so grow the grid first if
   * needed. The import is a single undoable step and fires `data-change`
   * with `operation: 'import'`.
   *
   * @param text - Delimited text
   * @param options - Delimiter, top-left target cell, strict bounds and literal text handling
   * @throws CSVOverflowError when strict is set and fields would be dropped
   */
  fromCSV(text: string, options: CSVImportOptions = {}): void {
    if (this._pasteInProgress) return;
    this._syncPendingData();
    const { delimiter = ',', start = { row: 0, col: 0 } } = options;
    if (!Number.isInteger(start.row) || !Number.isInteger(start.col) || start.row < 0 || start.col < 0) {
      throw new RangeError('fromCSV: start must be a cell with non-negative integer row and col');
    }
    const rows = parseDelimited(text, delimiter);
    if (options.strict) {
      let requiredCols = 0;
      let droppedFields = 0;
      const availableCols = Math.max(0, this.cols - start.col);
      rows.forEach((fields, r) => {
        requiredCols = Math.max(requiredCols, start.col + fields.length);
        const available = start.row + r < this.rows ? availableCols : 0;
        droppedFields += Math.max(0, fields.length - available);
      });
      if (droppedFields) throw new CSVOverflowError(start.row + rows.length, requiredCols, droppedFields);
    }
    const updates: CellUpdate[] = [];
    rows.forEach((fields, r) => {
      fields.forEach((value, c) => {
        const row = start.row + r;
        const col = start.col + c;
        if (row < this.rows && col < this.cols) {
          if (options.literal) {
            value = literalFor(value, 'text');
            const limit = value.startsWith('=') ? DEFAULT_WORKBOOK_LIMITS.formulaLength : DEFAULT_WORKBOOK_LIMITS.rawValueLength;
            if (value.length > limit) {
              throw new RangeError(`fromCSV cannot store the literal at ${coordToRef({ row, col })} within ${limit} characters`);
            }
          }
          updates.push({ id: cellKey(row, col), value });
        }
      });
    });

    const selection = this._snapshotSelection();
    const batch = this._buildCellBatch(updates, 'import', selection);
    if (!batch) return;
    this._commitBatch(batch, 'programmatic');
  }

  // ─── Rows / Columns API ──────────────────────────────

  /**
   * Insert `count` empty rows before row `index` (0-based; `index === rows`
   * appends). Cells below move down, the grid grows by `count` rows, and
   * formula references are rewritten to follow the cells they point to.
   * Undoable; fires `data-change` and `structure-change`.
   *
   * @param index - Row to insert before
   * @param count - Number of rows to insert (default 1)
   */
  insertRows(index: number, count = 1): void {
    this._changeStructure({ axis: 'row', kind: 'insert', index, count }, 'programmatic');
  }

  /**
   * Delete `count` rows starting at row `index` (0-based). Cells below move
   * up and the grid shrinks; references to deleted cells become `#REF!`.
   * At least one row must remain. Undoable; fires `data-change` and
   * `structure-change`.
   *
   * @param index - First row to delete
   * @param count - Number of rows to delete (default 1)
   */
  deleteRows(index: number, count = 1): void {
    this._changeStructure({ axis: 'row', kind: 'delete', index, count }, 'programmatic');
  }

  /**
   * Insert `count` empty columns before column `index` (0-based;
   * `index === cols` appends). See `insertRows()`.
   *
   * @param index - Column to insert before
   * @param count - Number of columns to insert (default 1)
   */
  insertColumns(index: number, count = 1): void {
    this._changeStructure({ axis: 'col', kind: 'insert', index, count }, 'programmatic');
  }

  /**
   * Delete `count` columns starting at column `index` (0-based). See
   * `deleteRows()`.
   *
   * @param index - First column to delete
   * @param count - Number of columns to delete (default 1)
   */
  deleteColumns(index: number, count = 1): void {
    this._changeStructure({ axis: 'col', kind: 'delete', index, count }, 'programmatic');
  }

  // ─── Sort API ────────────────────────────────────────

  /**
   * Sort the rows of `range` by one or more key columns. Only cells inside
   * the range move; with `hasHeader`, its first row stays in place.
   *
   * Ascending order is numbers (smallest first), text (A to Z, ignoring
   * case), FALSE, TRUE, then errors; descending reverses it. Blank cells go
   * last either way. The sort is stable, and later keys break ties of
   * earlier ones. Cells move with their formats and read-only flags.
   * Formulas in moved cells shift their relative references by the rows they
   * moved, as if copied; references from outside the range are not changed.
   *
   * One undoable step; fires `data-change` and `sort-change` (not
   * `before-sort`). Throws a RangeError for a range outside the grid or a key
   * column outside the range.
   *
   * @param range - The cells to sort
   * @param keys - Sort key(s) in priority order
   * @param options - Whether the first row is a header
   * @returns Whether any cell moved
   */
  sort(range: SelectionRange, keys: SortKey | SortKey[], options: SortOptions = {}): boolean {
    const keyList = Array.isArray(keys) ? keys : [keys];
    const normalized = this._normalizeRange(range, 'sort');
    if (keyList.length === 0) throw new RangeError('sort: at least one key is required');
    const resolved = keyList.map((key) => {
      if (!key || !Number.isInteger(key.col) || key.col < normalized.start.col || key.col > normalized.end.col) {
        throw new RangeError(`sort: key column ${key?.col} is outside the range`);
      }
      const direction = key.direction ?? 'ascending';
      if (direction !== 'ascending' && direction !== 'descending') {
        throw new RangeError(`sort: direction must be 'ascending' or 'descending'`);
      }
      return { col: key.col, direction };
    });
    return this._sortRange(
      { range: normalized, keys: resolved, hasHeader: options.hasHeader === true },
      'programmatic'
    );
  }

  /**
   * Sort as the user would with Alt+Shift+Up / Alt+Shift+Down: by the
   * active cell's column, over the selection, or over the block of data
   * around the active cell when a single cell or a single column of a wider
   * table is selected. A first row of
   * text headers over other data is detected and kept in place. Respects
   * `readOnly`, refuses to move read-only cells, and fires the cancelable
   * `before-sort`. The outcome is announced to screen readers. Use this to
   * back a "Sort A to Z" button.
   *
   * @param direction - Default: `'ascending'`
   * @returns Whether any cell moved
   */
  sortSelection(direction: SortDirection = 'ascending'): boolean {
    if (this.readOnly || this._pasteInProgress || !this._readyForCommand()) return false;

    const active = this._selection.activeCell;
    const selected = this._selection.range;
    const single = selected.start.row === selected.end.row && selected.start.col === selected.end.col;
    const region = single ? this._extensions.dataRegion(active) : null;
    if (region) return this._sortRange({ range: region, keys: [{ col: active.col, direction }], hasHeader: true }, 'user');
    const filterRange = this._filter?.range;
    if (
      single &&
      filterRange &&
      active.row >= filterRange.start.row &&
      active.row <= filterRange.end.row &&
      active.col >= filterRange.start.col &&
      active.col <= filterRange.end.col
    ) {
      // Inside a filter: sort its table, below its header row
      return this._sortRange({ range: filterRange, keys: [{ col: active.col, direction }], hasHeader: true }, 'user');
    }
    let range = single ? this._currentRegion(active.row, active.col) : this._clipToData(selected, active);
    // Sorting one column of a wider table would split its records apart, so
    // sort the whole table instead (Excel's default when it asks)
    if (range && range.start.col === range.end.col) {
      // Grow from the column's first filled cell: the active cell may be below the data
      let row = range.start.row;
      while (row < range.end.row && !this._isCellFilled(row, range.start.col)) row++;
      const region = this._currentRegion(row, range.start.col);
      if (region && region.start.col < region.end.col) range = region;
    }
    if (!range) {
      this._modeAnnouncement = this._t('nothingToSort');
      return false;
    }
    return this._sortRange(
      { range, keys: [{ col: active.col, direction }], hasHeader: this._looksLikeHeader(range) },
      'user'
    );
  }

  // ─── Column Widths API ───────────────────────────────

  /**
   * The width of a column in px: its custom width, or the default from
   * `--ls-cell-width`.
   *
   * @param col - 0-based column index
   */
  getColumnWidth(col: number): number {
    return this._colWidth(col);
  }

  /**
   * The custom column widths, keyed by 0-based column index. Columns at the
   * default width are left out. Pass the result to `setColumnWidths()` to
   * restore a saved layout.
   */
  getColumnWidths(): Record<number, number> {
    const out: Record<number, number> = {};
    for (const [col, width] of [...this._colWidths].sort((a, b) => a[0] - b[0])) {
      if (col < this.cols) out[col] = width;
    }
    return out;
  }

  /**
   * Set the width of a column in px, or `null` for the default width.
   * Widths are rounded and clamped to 20–2000px. Undoable; fires
   * `column-resize`.
   *
   * @param col - 0-based column index
   * @param width - Width in px, or null to reset
   */
  setColumnWidth(col: number, width: number | null): void {
    this.setColumnWidths({ [col]: width });
  }

  /**
   * Set several column widths at once (one undo step). Keys are 0-based
   * column indices; `null` resets a column to the default width. Throws a
   * RangeError for a column outside the grid or a width that isn't a
   * positive number.
   *
   * @param widths - Widths in px keyed by column index
   */
  setColumnWidths(widths: Record<number, number | null>): void {
    const changes = Object.entries(widths).map(([key, width]) => {
      const col = Number(key);
      if (!Number.isInteger(col) || col < 0 || col >= this.cols) {
        throw new RangeError(`setColumnWidths: column ${key} is outside the grid (${this.cols} columns)`);
      }
      if (width !== null && !(typeof width === 'number' && Number.isFinite(width) && width > 0)) {
        throw new RangeError(`setColumnWidths: the width of column ${key} must be a positive number or null`);
      }
      return { col, width };
    });
    this._resizeColumns(changes, 'programmatic');
  }

  /**
   * Fit columns to their widest value, as a double-click on a header border
   * does. Empty columns go back to the default width. Undoable; fires
   * `column-resize`.
   *
   * @param cols - 0-based column indices
   */
  autoFitColumns(cols: number[]): void {
    for (const col of cols) {
      if (!Number.isInteger(col) || col < 0 || col >= this.cols) {
        throw new RangeError(`autoFitColumns: column ${col} is outside the grid (${this.cols} columns)`);
      }
    }
    this._resizeColumns(this._fitWidths(cols), 'programmatic');
  }

  // ─── Frozen Panes API ────────────────────────────────

  /**
   * Freeze the top `rows` rows and left `cols` columns (default 0) so they
   * stay in view while the rest scrolls. Without arguments, freezes the rows
   * above and the columns left of the active cell, as Alt+Shift+F does (at
   * A1 that unfreezes). Values are
   * clamped so at least one row and column scroll. Not undoable (a view
   * setting); fires `freeze-change`.
   *
   * @param rows - Number of rows to freeze
   * @param cols - Number of columns to freeze
   */
  freezePanes(rows?: number, cols?: number): void {
    const active = this._selection.activeCell;
    const r = rows ?? active.row;
    // freezePanes(1) freezes one row, not also the columns left of the active cell
    const c = cols ?? (rows === undefined ? active.col : 0);
    if (!Number.isInteger(r) || !Number.isInteger(c) || r < 0 || c < 0) {
      throw new RangeError('freezePanes: rows and cols must be non-negative integers');
    }
    this._setFrozen(r, c, 'programmatic');
  }

  /** Unfreeze all rows and columns. Fires `freeze-change`. */
  unfreezePanes(): void {
    this._setFrozen(0, 0, 'programmatic');
  }

  /**
   * Freeze panes as a user action, to back a button: like `freezePanes()`,
   * and without arguments what Alt+Shift+F freezes (the rows above and the
   * columns left of the active cell), but refused when the frozen area would
   * not leave room to scroll, announced to screen readers, and reported by
   * `freeze-change` with `source: 'user'`. `freezePanesAsUser(0, 0)`
   * unfreezes.
   *
   * @returns Whether the frozen panes changed
   */
  freezePanesAsUser(rows?: number, cols?: number): boolean {
    if (!this._readyForCommand()) return false;
    const active = this._selection.activeCell;
    const r = rows ?? active.row;
    const c = cols ?? (rows === undefined ? active.col : 0);
    if (!Number.isInteger(r) || !Number.isInteger(c) || r < 0 || c < 0) {
      throw new RangeError('freezePanesAsUser: rows and cols must be non-negative integers');
    }
    return this._freezeAsUser(r, c);
  }

  // ─── Filter API ──────────────────────────────────────

  /**
   * Filter `range`: its first row is the header row (never hidden), and each
   * row below it stays visible only if, in every column of `columns`, it
   * displays one of that column's `values` (`''` matches blank cells).
   * Values are compared as displayed, number formats included. Replaces any
   * existing filter; with no `columns`, adds filter buttons without hiding
   * rows. Rows don't re-filter as cells are edited: call `reapplyFilter()`.
   *
   * One undoable step; fires `filter-change` (not `before-filter`). Throws a
   * RangeError for a range outside the grid or a column outside the range.
   *
   * @param range - The table to filter, header row first
   * @param columns - Criteria per column
   */
  setFilter(range: SelectionRange, columns: FilterColumn[] = []): void {
    const normalized = this._normalizeRange(range, 'setFilter');
    const criteria = new Map<number, Set<string>>();
    for (const column of columns) {
      if (!column || !Number.isInteger(column.col) || column.col < normalized.start.col || column.col > normalized.end.col) {
        throw new RangeError(`setFilter: column ${column?.col} is outside the range`);
      }
      criteria.set(column.col, new Set(Array.from(column.values ?? [], String)));
    }
    this._syncPendingData();
    this._commitFilter(this._evaluateFilter(normalized, criteria), 'programmatic');
  }

  /**
   * Set (or, with `null`, clear) one column's criteria in the current filter
   * and re-filter the rows. See `setFilter()`. Throws if there is no filter
   * or `col` is outside its range.
   *
   * @param col - 0-based column inside the filter range
   * @param values - Displayed values to keep (`''` keeps blanks), or null for all
   */
  setColumnFilter(col: number, values: string[] | null): void {
    const filter = this._filter;
    if (!filter) throw new RangeError('setColumnFilter: there is no filter; call setFilter() first');
    if (!Number.isInteger(col) || col < filter.range.start.col || col > filter.range.end.col) {
      throw new RangeError(`setColumnFilter: column ${col} is outside the filter range`);
    }
    const criteria = new Map(filter.criteria);
    if (values === null) criteria.delete(col);
    else criteria.set(col, new Set(Array.from(values, String)));
    this._syncPendingData();
    this._commitFilter(this._evaluateFilter(filter.range, criteria), 'programmatic');
  }

  /** Re-filter the rows with the current criteria (after cells were edited). Undoable. */
  reapplyFilter(): void {
    const filter = this._filter;
    if (!filter) return;
    this._syncPendingData();
    this._commitFilter(this._evaluateFilter(filter.range, filter.criteria), 'programmatic');
  }

  /** Remove the filter, showing every row. Undoable; fires `filter-change`. */
  removeFilter(): void {
    this._commitFilter(null, 'programmatic');
  }

  /** The current filter, or null. */
  getFilter(): FilterInfo | null {
    return this._filter ? this._filterInfo(this._filter) : null;
  }

  /**
   * Whether the filter hides a row.
   *
   * @param row - 0-based row index
   */
  isRowHidden(row: number): boolean {
    return this._isRowHidden(row);
  }

  /**
   * Reapply the filter as a user action, as Ctrl+Alt+L does, to back a
   * button: unlike `reapplyFilter()` it takes in rows added under the table,
   * fires the cancelable `before-filter`, and announces how many rows are
   * shown. Allowed in read-only mode.
   */
  reapplyFilterAsUser(): void {
    if (!this._readyForCommand()) return;
    this._reapplyUserFilter();
  }

  /**
   * Add or remove a filter as the user would with Ctrl+Shift+L: removes the
   * filter if there is one, otherwise filters the selection, or the block of
   * data around the active cell when a single cell is selected, using its
   * first row as the header. Allowed in read-only mode, fires the cancelable
   * `before-filter`, and announces the outcome. Use this to back a "Filter" button.
   *
   * @returns Whether the filter was added or removed
   */
  toggleFilter(): boolean {
    if (this._pasteInProgress || !this._readyForCommand()) return false;
    if (this._filter) {
      return this._announceFilterCommit(this._commitFilter(null, 'user'), this._t('filterRemoved'));
    }
    const active = this._selection.activeCell;
    const selected = this._selection.range;
    const single = selected.start.row === selected.end.row && selected.start.col === selected.end.col;
    const range = single
      ? (this._extensions.dataRegion(active) ?? this._currentRegion(active.row, active.col))
      : this._clipToData(selected, active);
    if (!range) {
      this._modeAnnouncement = this._t('nothingToFilter');
      return false;
    }
    const ref = `${coordToRef(range.start)}:${coordToRef(range.end)}`;
    return this._announceFilterCommit(
      this._commitFilter(this._evaluateFilter(range, new Map()), 'user'),
      this._t('filterAdded', { range: ref })
    );
  }

  /**
   * Open the filter menu of a column (default: the active cell's), as
   * Alt+Down on a filter header cell does, moving the active cell to that
   * header and focusing the menu's search box.
   *
   * @param col - 0-based column inside the filter range
   * @returns Whether the menu opened (false without a filter or outside its columns)
   */
  async openFilterMenu(col?: number): Promise<boolean> {
    const filter = this._filter;
    if (!filter) return false;
    const c = col ?? this._selection.activeCell.col;
    if (c < filter.range.start.col || c > filter.range.end.col) return false;
    if (this._refuseFilter()) return false;
    this._syncPendingData();
    if (this._isEditing) this._commitEdit();
    const headerRow = filter.range.start.row;
    const active = this._selection.activeCell;
    if (active.row !== headerRow || active.col !== c || this._selection.range.end.row !== headerRow) {
      this._selection.moveTo(headerRow, c);
      this._dispatchSelectionChange();
    }
    this._ensureCellVisible(headerRow, c);
    this.closeConditionalFormatManager(false);
    const { values, labels } = this._filterMenuValues(c);
    this._filterMenu = {
      col: c,
      values,
      labels,
      checked: this._checkedForCriteria(values, filter.criteria.get(c)),
      search: '',
      focus: 0,
    };
    if (!this._filterMenuCleanup) {
      // Clicking anywhere outside the menu closes it, like a native dropdown.
      // Bubble phase, so the menu's own filter button can toggle it closed.
      const onPointerDown = (e: PointerEvent) => {
        const menuEl = this.renderRoot.querySelector('.ls-filter-menu');
        if (menuEl && e.composedPath().includes(menuEl)) return;
        this._closeFilterMenu(false);
      };
      document.addEventListener('pointerdown', onPointerDown);
      this._filterMenuCleanup = () => document.removeEventListener('pointerdown', onPointerDown);
    }
    this._modeAnnouncement = '';
    await this.updateComplete;
    this.renderRoot.querySelector<HTMLInputElement>('#filter-search')?.focus();
    return true;
  }

  // ─── Sheets API ──────────────────────────────────────

  /** Names of the sheets, in tab order. */
  get sheets(): string[] {
    return this._sheets.map((s) => s.name);
  }

  /** Id and name of each sheet, in tab order. Ids stay the same through renames and moves. */
  getSheetInfo(): SheetInfo[] {
    return this._sheets.map((s) => (s.local ? { id: s.uid, name: s.name, local: true } : { id: s.uid, name: s.name }));
  }

  /**
   * The id of a sheet: given to `addSheet()` (`options.id`) or a random UUID.
   * It stays the same through renames and moves.
   *
   * @throws {RangeError} If there is no sheet of that name
   */
  getSheetId(name: string): string {
    return this._requireSheet(name, 'getSheetId').uid;
  }

  /**
   * Name of the sheet being shown. `data`, `rows`, `cols`, the selection,
   * the filter and every method that takes cell keys work on this sheet.
   * Assign a sheet's name to show it.
   */
  get activeSheet(): string {
    return this._activeState.name;
  }

  set activeSheet(name: string) {
    this.activateSheet(name);
  }

  /**
   * Show another sheet. Each sheet keeps its own data, size, selection,
   * scroll position, column widths, frozen panes, filter and conditional formats.
   *
   * @returns False when it couldn't be shown right now (a paste is in progress)
   * @throws {RangeError} If there is no sheet of that name
   */
  activateSheet(name: string): boolean {
    return this._activateSheet(this._requireSheet(name, 'activateSheet'), 'programmatic');
  }

  /**
   * Add a sheet. Formulas refer to its cells as `Name!A1` (`'My sheet'!A1`
   * when the name has spaces). Not undoable. With more than one sheet the
   * sheet tabs appear under the grid.
   *
   * @param name - Default: the next free `Sheet2`, `Sheet3`, ...
   * @param options - Data, size, position, whether to show the sheet, and its id
   * @returns The sheet's name
   * @throws {RangeError} If the name is not a valid, unused sheet name, or the id is taken
   * @throws {TypeError} If the id is not a non-empty string
   */
  addSheet(name?: string, options: AddSheetOptions = {}): string {
    this._syncPendingData();
    const sheetName = name ?? nextSheetName(this.sheets);
    const problem = validateSheetName(sheetName, this.sheets);
    if (problem) throw new RangeError(`addSheet: ${problem}`);
    const id = options.id;
    if (id !== undefined && (typeof id !== 'string' || id === '')) {
      throw new TypeError('addSheet: id must be a non-empty string');
    }
    if (id !== undefined && this._sheets.some((s) => s.uid === id)) {
      throw new RangeError(`addSheet: there is already a sheet with the id "${id}"`);
    }
    if (options.meta !== undefined && (typeof options.meta !== 'object' || options.meta === null || Array.isArray(options.meta))) {
      throw new TypeError('addSheet: meta must be an object');
    }
    if (this._sheets.length >= DEFAULT_WORKBOOK_LIMITS.sheets) {
      throw new RangeError(`addSheet: a workbook holds at most ${DEFAULT_WORKBOOK_LIMITS.sheets} sheets`);
    }
    return this._addSheet(sheetName, options, 'programmatic');
  }

  /**
   * Remove a sheet and its data. Not undoable; changes made on that sheet
   * leave the undo history. Formulas that refer to the sheet keep their text
   * and show `#REF!` (until a sheet of that name exists again).
   *
   * @returns False when it couldn't be removed right now (a paste is in progress)
   * @throws {RangeError} If there is no sheet of that name, or it is the only sheet
   */
  removeSheet(name: string): boolean {
    const state = this._requireSheet(name, 'removeSheet');
    if (this._sheets.length === 1) throw new RangeError('removeSheet: a workbook needs at least one sheet');
    return this._removeSheet(state, 'programmatic');
  }

  /**
   * Rename a sheet. Formulas, defined names and conditional formats that
   * refer to it are rewritten, on every sheet. Not undoable.
   *
   * @throws {RangeError} If there is no sheet of that name, or the new name is invalid or taken
   */
  renameSheet(name: string, newName: string): void {
    const state = this._requireSheet(name, 'renameSheet');
    const problem = validateSheetName(newName, this.sheets.filter((n) => n !== state.name));
    if (problem) throw new RangeError(`renameSheet: ${problem}`);
    this._renameSheet(state, newName, 'programmatic');
  }

  /**
   * Move a sheet to another position among the tabs (0 = first).
   *
   * @throws {RangeError} If there is no sheet of that name
   */
  moveSheet(name: string, index: number): void {
    this._moveSheet(this._requireSheet(name, 'moveSheet'), index, 'programmatic');
  }

  /**
   * A copy of a sheet's data, like `getData()` for the sheet being shown.
   *
   * @throws {RangeError} If there is no sheet of that name
   */
  getSheetData(name: string): GridData {
    const state = this._requireSheet(name, 'getSheetData');
    if (state.id === this._activeSheetId) return this.getData();
    const copy: GridData = new Map();
    for (const [key, cell] of state.data) copy.set(key, cloneCell(cell));
    return copy;
  }

  /**
   * Replace a sheet's data, like `setData()` for the sheet being shown.
   * Changes made on that sheet leave the undo history.
   *
   * @throws {RangeError} If there is no sheet of that name
   */
  setSheetData(name: string, data: GridData): void {
    const state = this._requireSheet(name, 'setSheetData');
    if (state.id === this._activeSheetId) {
      this.setData(data);
      return;
    }
    this._syncPendingData();
    state.data = this._prepareSheetData(data);
    this._dropHistoryOf(state.id);
    this._formulaEngine.setData(state.data, state.name);
    this._recalcAll();
    this.requestUpdate();
  }

  // ─── Protection API ──────────────────────────────────

  /**
   * Protect a sheet, or with `null` stop protecting it. On a protected sheet
   * every cell is locked except those marked `unlocked` (`setCellsUnlocked()`),
   * and users cannot insert or delete rows or columns or change conditional
   * formats; they can still select, copy, filter (unless `allowFilter` is
   * false), freeze panes and resize columns. Not undoable: the sheet's undo
   * history is dropped. Fires `protection-change`. Programmatic calls are not
   * restricted, and there is no password: a host that must enforce it does
   * so on its server.
   *
   * @throws {RangeError} If there is no sheet of that name
   * @throws {TypeError} If `protection` is neither an object nor null
   */
  setSheetProtection(name: string, protection: SheetProtection | null): void {
    const state = this._requireSheet(name, 'setSheetProtection');
    if (protection !== null && (typeof protection !== 'object' || Array.isArray(protection))) {
      throw new TypeError('setSheetProtection: protection must be an object or null');
    }
    this._syncPendingData();
    state.protection =
      protection === null
        ? null
        : protection.allowFilter === undefined
          ? {}
          : { allowFilter: protection.allowFilter !== false };
    this._dropHistoryOf(state.id);
    this._afterProtectionChange(state);
    this._dispatchProtectionChange({ kind: 'sheet', sheet: state.name, protection: state.protection });
  }

  /**
   * A sheet's protection (a copy), or null when it is not protected.
   *
   * @throws {RangeError} If there is no sheet of that name
   */
  getSheetProtection(name: string): SheetProtection | null {
    const protection = this._requireSheet(name, 'getSheetProtection').protection;
    return protection && { ...protection };
  }

  /**
   * Mark cells as unlocked (editable while their sheet is protected) or
   * locked again, setting or removing `CellData.unlocked`. Works whether or
   * not the sheet is protected. Not undoable; fires `protection-change`.
   *
   * @param range - The cells
   * @param unlocked - True to unlock, false to lock
   * @param sheet - Default: the sheet being shown
   * @throws {RangeError} If there is no such sheet or the range is outside it
   */
  setCellsUnlocked(range: SelectionRange, unlocked: boolean, sheet?: string): void {
    const state = sheet === undefined ? this._activeState : this._requireSheet(sheet, 'setCellsUnlocked');
    const active = state.id === this._activeSheetId;
    if (active) this._syncPendingData();
    const { start, end } = active
      ? this._normalizeRange(range, 'setCellsUnlocked')
      : this._normalizeRange(range, 'setCellsUnlocked', state.rows, state.cols);
    const cells = this._sheetCells(state);
    if (unlocked) {
      for (let r = start.row; r <= end.row; r++) {
        for (let c = start.col; c <= end.col; c++) {
          const key = cellKey(r, c);
          const cell = cells.get(key);
          if (cell) cell.unlocked = true;
          else cells.set(key, { rawValue: '', displayValue: '', type: 'text', unlocked: true });
        }
      }
    } else {
      for (const [key, cell] of cells) {
        if (!cell.unlocked) continue;
        const { row, col } = parseKey(key);
        if (row < start.row || row > end.row || col < start.col || col > end.col) continue;
        delete cell.unlocked;
        if (cell.rawValue === '' && cell.spilledFrom === undefined && !keepsEmptyCell(cell)) cells.delete(key);
      }
    }
    this._afterProtectionChange(state);
    this._dispatchProtectionChange({
      kind: 'cells',
      sheet: state.name,
      protection: state.protection && { ...state.protection },
      range: { start: { ...start }, end: { ...end } },
      unlocked: !!unlocked,
    });
  }

  /**
   * Replace the data of several sheets (by name) with one recalculation, like
   * `setSheetData()` for each. Changes made on those sheets leave the undo history.
   *
   * @throws {RangeError} If there is no sheet of one of the names (nothing is changed then)
   */
  setSheetsData(sheets: Record<string, GridData>): void {
    this._syncPendingData();
    const targets = Object.entries(sheets).map(([name, data]) => [this._requireSheet(name, 'setSheetsData'), data] as const);
    for (const [state, data] of targets) {
      const prepared = this._prepareSheetData(data);
      if (state.id === this._activeSheetId) {
        this._internalData = prepared;
        this.data = data;
        this._lastSyncedDataRef = data;
      } else {
        state.data = prepared;
      }
      this._dropHistoryOf(state.id);
      this._formulaEngine.setData(prepared, state.name);
      this._bumpGeneration(state.id);
    }
    if (targets.length === 0) return;
    this._mutationCount++;
    this._recalcAll();
    this.requestUpdate();
  }

  // ─── Workbook API ────────────────────────────────────

  /**
   * The whole workbook as plain data to save (`JSON.stringify()` it): every
   * sheet in tab order with its stored cells, size, frozen panes, column
   * widths, filter and conditional formats, the defined names, and `meta`.
   * Computed values, spilled values, the selection, scroll positions and the
   * sheet shown are not part of it. Local sheets' cells are left out.
   *
   * @param options.omitCells - Ids of further sheets whose cells to leave out
   */
  getWorkbook(options: GetWorkbookOptions = {}): Workbook {
    this._syncPendingData();
    return this._workbookSnapshot(options);
  }

  // ─── Host Coordination ───────────────────────────────

  /**
   * True while a clipboard read or write or a large paste, fill or clear
   * applied over several frames is still to finish. The data can then hold
   * part of the change, which `getWorkbook()` would return.
   */
  get busy(): boolean {
    return this._pending.size > 0;
  }

  /**
   * Resolves once nothing is pending (see `busy`) and the grid has rendered,
   * so every change event of what was pending has been fired. A host that
   * saves `getWorkbook()` awaits this first, so it never saves half a paste.
   */
  async settle(): Promise<void> {
    for (;;) {
      while (this._pending.size > 0) await Promise.allSettled([...this._pending]);
      // False: the update asked for another one (a listener of an event it fired changed something)
      const rendered = await this.updateComplete;
      // A listener of an event fired by that update may also have started more
      if (rendered && this._pending.size === 0) return;
    }
  }

  /**
   * End an edit as moving the focus away would: a value the cell accepts is
   * committed, a rejected one discarded (and announced). Also ends picking a
   * reference with the pointer or on another sheet. Does nothing when no edit
   * is open, and leaves it open while a large paste is still being applied
   * (writes wait for it): call it again after `settle()`. A host calls this before it makes the grid read-only, which
   * discards an open edit, for the cases a blur does not commit (a reference
   * being picked). A formula bar draft needs nothing: leaving the bar commits it.
   */
  commitEdit(): void {
    if (this._refPickPointer) this._endRefPick?.();
    this._exitRefMode();
    if (!this._isEditing) return;
    // During a large paste a write is refused: the edit stays open, for a call after settle()
    if (this._pasteInProgress) {
      this._modeAnnouncement = this._t('editWaitsForPaste');
      return;
    }
    this._commitEdit('cancel');
  }

  /**
   * End a pointer drag in progress (column resize, fill, selection,
   * reference pick, sheet tab move) as Escape would, so releasing the
   * pointer later changes nothing.
   */
  cancelGestures(): void {
    for (const cancel of [...this._gestures]) cancel();
    this._gestures.clear();
    this.shadowRoot?.querySelector<Y11nSheetTabs>('y11n-sheet-tabs')?.cancelDrag();
  }

  /** Keep `work` in `_pending` until it settles. */
  private _whilePending<T>(work: Promise<T>): Promise<T> {
    this._pending.add(work);
    const done = () => {
      this._pending.delete(work);
    };
    work.then(done, done);
    return work;
  }

  /** Follow a pointer drag until `controller` aborts; `cancel` ends it without applying it. */
  private _followGesture(controller: AbortController, cancel: () => void, refPick = false): void {
    this._gestures.add(cancel);
    if (refPick) this._endRefPick = cancel;
    controller.signal.addEventListener('abort', () => {
      this._gestures.delete(cancel);
      if (this._endRefPick === cancel) this._endRefPick = null;
    });
  }

  /** `getWorkbook()` without importing a pending `data` assignment first. */
  private _workbookSnapshot(options: GetWorkbookOptions = {}): Workbook {
    this._stashSheet(this._activeState);
    const omit = new Set(options.omitCells ?? []);
    const sheets = this._sheets.map((s) => this._workbookSheet(s, s.local || omit.has(s.uid)));
    const workbook: Workbook = { format: 'y11n-workbook', version: requiredVersion(sheets), sheets };
    const names = this._workbookNames();
    if (names.length > 0) workbook.names = names;
    if (this._structureProtected) workbook.protection = { structure: true };
    if (this._workbookMeta) workbook.meta = JSON.parse(JSON.stringify(this._workbookMeta)) as Record<string, unknown>;
    // Left out for en-US, so workbooks without one are saved as before
    const calcLocale = this._formulaEngine.calcLocale;
    if (calcLocale !== 'en-US') workbook.calcLocale = calcLocale;
    return workbook;
  }

  /**
   * Replace the whole workbook with a saved one (`getWorkbook()`, or JSON
   * from anywhere: it is checked with `parseWorkbook()` first). An edit or
   * dialog that is open is cancelled. Formulas are computed once, filters
   * hide their rows again, and the first sheet is shown. Fires `workbook-load`.
   *
   * @param workbook - The workbook, as data or parsed JSON
   * @param options - Cells for local sheets (`sheetCells`, by sheet id), and whether to keep the view and the undo history
   * @returns False when it couldn't be loaded right now (a paste is in progress)
   * @throws {WorkbookError} If it is not a valid workbook (nothing is changed then)
   * @throws {RangeError} If `sheetCells` names a sheet the workbook doesn't have
   */
  loadWorkbook(workbook: unknown, options: LoadWorkbookOptions = {}): boolean {
    const wb = parseWorkbook(workbook, options.limits);
    const sheetCells = options.sheetCells ?? {};
    for (const id of Object.keys(sheetCells)) {
      if (!wb.sheets.some((s) => s.id === id)) throw new RangeError(`loadWorkbook: there is no sheet with the id "${id}"`);
    }
    if (this._pasteInProgress) return false;
    this._syncPendingData();
    if (this._isEditing) {
      // Discarded without moving the focus: the load may come from a control outside the grid
      this._refMode = false;
      this._isEditing = false;
      this._editingCellKey = null;
      this._editListMode = false;
      this._validationMessage = '';
    }
    this._closeFilterMenu(false);
    this._closePasteSpecial(false);
    this.closeConditionalFormatManager(false);
    this._closeObjectDialog('held');
    this.closeCellValues(false);
    this.closeNameManager(false);
    this._fillPreview = null;
    this._stashSheet(this._activeState);
    // The workbook's calculation locale, before anything is computed
    this._formulaEngine.setCalcLocale(wb.calcLocale);
    this.calcLocale = this._formulaEngine.calcLocale;

    const previous = new Map(this._sheets.map((s) => [s.uid, s]));
    const shownUid = this._activeState.uid;
    const states = wb.sheets.map((sheet) => {
      const old = previous.get(sheet.id);
      const data = this._prepareSheetData(new Map(cellEntries((hasOwn(sheetCells, sheet.id) ? sheetCells[sheet.id] : undefined) ?? sheet.cells)));
      // A sheet that stays keeps its internal id, so its undo history and its tab still find it
      // A local sheet grows to hold the cells given for it (`sheetCells`), as `replaceSheetData()` grows it
      const { rows, cols } = sheetSizeFor(data, sheet);
      const state = newSheetState(old?.id ?? this._nextSheetId++, sheet.id, sheet.name, data, rows, cols);
      state.frozenRows = sheet.frozenRows ?? 0;
      state.frozenCols = sheet.frozenCols ?? 0;
      for (const [col, width] of Object.entries(sheet.colWidths ?? {})) state.colWidths.set(Number(col), this._clampWidth(width));
      state.cfRules = sheet.conditionalFormats ?? [];
      state.objects = objectsOf(sheet);
      state.local = !!sheet.local;
      if (sheet.meta) state.meta = sheet.meta;
      state.protection = sheet.protection ? { ...sheet.protection } : null;
      if (options.preserveView && old) {
        const clamp = (c: CellCoord) => ({ row: Math.min(c.row, rows - 1), col: Math.min(c.col, cols - 1) });
        const sel = old.selection;
        state.selection = { anchor: clamp(sel.anchor), head: clamp(sel.head), active: sel.active && clamp(sel.active) };
        state.scrollTop = old.scrollTop;
        state.scrollLeft = old.scrollLeft;
      }
      return state;
    });
    const nameOf = new Map(wb.sheets.map((s) => [s.id, s.name]));
    this._formulaEngine.replaceSheets(
      states.map((s) => ({ name: s.name, data: s.data, rows: s.rows, cols: s.cols })),
      // A name whose sheet is unknown keeps no sheet: its unqualified references are #REF!
      (wb.names ?? []).map((n) => ({ name: n.name, formula: n.refersTo, sheet: (n.sheet !== null && nameOf.get(n.sheet)) || '' }))
    );

    for (const s of states) {
      this._formulaEngine.setTables(s.objects.tables, s.name);
      setPivotFormats(this._formulaEngine, s.objects.pivots, s.name, []);
    }

    const active = (options.preserveView && states.find((s) => s.uid === shownUid)) || states[0];
    this._sheets = states;
    this._activeSheetId = active.id;
    this._workbookMeta = wb.meta;
    this.structureProtected = wb.protection?.structure === true;
    const kept = new Set(states.map((s) => s.id));
    this._undoStack = options.preserveHistory ? this._undoStack.filter((b) => b.sheetId === undefined || kept.has(b.sheetId)) : [];
    this._redoStack = options.preserveHistory ? this._redoStack.filter((b) => b.sheetId === undefined || kept.has(b.sheetId)) : [];
    // A proposal made on the workbook that was replaced no longer fits it
    if (this._proposal || this._intents.length > 0) {
      const intent = this._proposal?.intent ?? this._intents[0];
      this._proposal = null;
      this._intents = [];
      this._modeAnnouncement = this._tc('proposalDiscarded', { action: this._tc(intentAction(intent)) });
    }
    this._loadSheet(active);
    this._lastSyncedDataRef = this.data;
    this._bumpGeneration();
    this._mutationCount++;
    this._recalcAll(() => {
      // Evaluate all saved filters against the same snapshot of formatted values.
      const filtered: string[] = [];
      wb.sheets.forEach((sheet, i) => {
        if (!sheet.filter) return;
        const state = states[i];
        const criteria = new Map(sheet.filter.columns.map((c) => [c.col, new Set(c.values)]));
        const filter = this._evaluateFilter(sheet.filter.range, criteria, state.data, state.rows);
        this._setSheetFilter(state, filter);
        if (filter.hidden.size) filtered.push(state.name);
      });
      this._filterRevision++;
      const cell = this._selection.activeCell;
      if (this._isRowHidden(cell.row)) {
        const visible = { row: this._nearestVisibleRow(cell.row), col: cell.col };
        this._selection.setSelection(visible, visible, null);
      }
      this._summaryCache = null;
      return filtered;
    });

    const bar = this.shadowRoot?.querySelector<Y11nFormulaBar>('y11n-formula-bar');
    bar?.resetDraft();
    bar?.resetNameBox();
    this.dispatchEvent(
      new CustomEvent<WorkbookLoadDetail>('workbook-load', {
        detail: { sheets: this.getSheetInfo(), activeSheet: active.name },
        bubbles: true,
        composed: true,
      })
    );
    this._dispatchSelectionChange();
    this.requestUpdate();
    this.updateComplete.then(() => {
      if (this._activeSheetId !== active.id || !this._grid) return;
      this._grid.scrollTop = active.scrollTop;
      this._grid.scrollLeft = active.scrollLeft;
    });
    return true;
  }

  /** The defined names as the workbook stores them: sheets by id. */
  private _workbookNames(): WorkbookName[] {
    return serializeWorkbookNames(this._sheets, this.getNames());
  }

  /** A sheet as `getWorkbook()` stores it (call `_stashSheet()` for the shown sheet first). */
  private _workbookSheet(state: SheetState, omitCells: boolean): WorkbookSheet {
    return serializeWorkbookSheet(state, omitCells, (filter) => this._filterInfo(filter));
  }

  // ─── Collaboration API ───────────────────────────────

  /**
   * This grid's id in the transactions it emits: `Transaction.id` is
   * `clientId:n`. A random UUID for each element.
   */
  get clientId(): string {
    return this._clientId;
  }

  /**
   * Apply a transaction another grid emitted (its `operation` event), as the
   * host relays it. Every operation is applied as `applyOperations()` applies
   * it, on whichever sheet it names, shown or not: one that does not fit the
   * workbook (a sheet that is not there, cells outside the sheet, a name that
   * is taken) is skipped (`options.onSkip`), and operations on a local
   * sheet's content are ignored.
   *
   * A remote change is not the user's: nothing is recorded for undo, nothing
   * is emitted, and `read-only`, protection, read-only cells and
   * `validateCell` do not apply. The focus stays where it is, and the
   * selection, an open edit and the scroll position follow the cells they
   * were on through a row or column change. An edit survives a write to its
   * cell (its commit comes later, and wins); it is cancelled, and that is
   * announced, when its row, column or sheet is deleted. Changes that concern
   * the user (their active cell, rows and columns of the sheet shown) are
   * announced politely, a second apart at most. The events of the sheet
   * shown fire with `source: 'remote'`. A change a listener of those events
   * makes is this grid's own: it is emitted (and recorded for undo) like any
   * other local change. Filters, protection and read-only or unlocked flags
   * are each reader's own and are never replicated.
   *
   * @param transaction - From another grid's `operation` event (checked with `parseOperations()`)
   * @param options - Who made it, and what to call for each operation skipped
   * @returns False when a progressive paste is in progress: the transaction is applied when it ends
   * @throws {OperationError} If it is not a valid transaction (nothing is changed then)
   */
  applyRemote(transaction: Transaction, options: ApplyRemoteOptions = {}): boolean {
    const tx = parseOperations(transaction, {
      operations: Number.MAX_SAFE_INTEGER,
      cellEntries: Number.MAX_SAFE_INTEGER,
    });
    if (this._pasteInProgress) {
      this._remoteQueue.push({ tx, options });
      return false;
    }
    this._applyRemoteNow(tx, options);
    return true;
  }

  /**
   * Replace the cells of a sheet, found by its id, with data the host fetched
   * (a local sheet's rows). Only what differs is recalculated. Nothing is
   * emitted: the rows are this viewer's own. Changes made on
   * that sheet leave the undo history; every other sheet keeps its history,
   * and the selection stays. Work in progress on another sheet (a paste) is
   * not disturbed.
   *
   * The sheet takes the size given (`size.rows`, `size.cols`), shown or not,
   * keeps its size where none is given, and grows to hold every cell of
   * `data`. Whole-column references on any sheet (`=SUM(Data!B:B)`) end at
   * that size, so they read every row the host gives. A sheet made smaller
   * keeps its selection inside it. The size is this viewer's, like the rows:
   * not emitted and not undoable.
   *
   * @param sheetId - The sheet's id (`getSheetId()`): unlike its name, a co-editor cannot change it
   * @param size - The sheet's rows and columns (e.g. a header row plus the rows fetched)
   * @throws {RangeError} If there is no sheet with that id
   * @throws {TypeError} If the sheet is not local (`addSheet(name, { local: true })`): a shared
   *   sheet's cells belong to the workbook, and replacing them without emitting would leave
   *   co-editors with other content
   */
  replaceSheetData(sheetId: string, data: GridData, size: SheetSizeOptions = {}): void {
    const state = this._sheets.find((s) => s.uid === sheetId);
    if (!state) throw new RangeError(`replaceSheetData: there is no sheet with the id "${sheetId}"`);
    // A shared sheet's cells are the workbook's: replacing them here would leave co-editors behind
    if (!state.local) {
      throw new TypeError(`replaceSheetData: the sheet "${state.name}" is not local; use setSheetData() or loadWorkbook() for a shared sheet`);
    }
    if (this._isShown(state)) {
      this._syncPendingData();
      const { rows, cols } = sheetSizeFor(data, { rows: this.rows, cols: this.cols }, size);
      // Before the data: a recalculation of it sees the new size (`_recalcAffected`)
      this.rows = rows;
      this.cols = cols;
      this._selection.setBounds(rows, cols);
      this.setData(data);
      return;
    }
    this._syncPendingData();
    const { data: next, changedKeys } = this._incomingCells(state.data, data);
    const full = state.data.size === 0;
    state.data = next;
    const { rows, cols } = sheetSizeFor(next, state, size);
    state.rows = rows;
    state.cols = cols;
    const clamp = (c: CellCoord): CellCoord => ({ row: Math.min(c.row, rows - 1), col: Math.min(c.col, cols - 1) });
    const { anchor, head, active } = state.selection;
    state.selection = { anchor: clamp(anchor), head: clamp(head), active: active && clamp(active) };
    // The size bounds whole-column references, also those on other sheets: compute everything again
    const resized = this._formulaEngine.setSheetSize(rows, cols, state.name);
    this._fitObjects(state);
    this._dropHistoryOf(state.id);
    this._bumpGeneration(state.id);
    this._mutationCount++;
    const engine = this._formulaEngine;
    // Literals are displayed from their raw value, formulas by the recalculation
    const keys = full ? [...next.keys()] : changedKeys;
    for (const key of keys) {
      const cell = next.get(key);
      if (cell && !cell.rawValue.startsWith('=')) {
        const evaluated = engine.evaluate(cell.rawValue, undefined, state.name);
        cell.displayValue = evaluated.displayValue;
        cell.type = evaluated.type;
      }
    }
    if (full || changedKeys.length === 0 || resized) {
      engine.setData(next, state.name);
      this._recalcAll();
    } else {
      engine.updateData(next, changedKeys, state.name);
      this._recalcAffectedOn(state, changedKeys);
    }
    for (const key of keys) {
      const cell = next.get(key);
      if (cell) applyDisplay(engine, key, cell, state.name);
    }
    this.requestUpdate();
  }

  /**
   * Replace a sheet's host data (`meta`, saved with the workbook and given to
   * co-editors), or remove it with `null`. Not undoable.
   *
   * @param sheet - The sheet's id, or its name
   * @throws {RangeError} If there is no such sheet
   * @throws {TypeError} If `meta` is neither an object nor null
   */
  setSheetMeta(sheet: string, meta: Record<string, unknown> | null): void {
    const state = this._sheets.find((s) => s.uid === sheet) ?? this._findSheet(sheet);
    if (!state) throw new RangeError(`setSheetMeta: there is no sheet "${sheet}"`);
    if (meta !== null && (typeof meta !== 'object' || Array.isArray(meta))) {
      throw new TypeError('setSheetMeta: meta must be an object or null');
    }
    const before = state.meta;
    const next = meta === null ? undefined : jsonClone(meta);
    if (JSON.stringify(before) === JSON.stringify(next)) return;
    if (next) state.meta = next;
    else delete state.meta;
    const op = (value: Record<string, unknown> | undefined): Operation => ({
      type: 'setSheetMeta',
      sheet: state.uid,
      meta: value ? jsonClone(value) : null,
    });
    this._emit([op(next)], 'programmatic', [op(before)]);
  }

  /**
   * Mark a sheet as local (its cells are host-supplied per viewer, never saved
   * by `getWorkbook()`, never emitted as operations, and immune to remote
   * cell/structure operations) or shared again. Not undoable.
   *
   * @param sheet - The sheet's id, or its name
   * @throws {RangeError} If there is no such sheet
   */
  setSheetLocal(sheet: string, local: boolean): void {
    const state = this._sheets.find((s) => s.uid === sheet) ?? this._findSheet(sheet);
    if (!state) throw new RangeError(`setSheetLocal: there is no sheet "${sheet}"`);
    state.local = local;
  }

  /**
   * The typed committed value of one cell on any sheet (number with full
   * precision, string, boolean, nested array, error code, or `null` when
   * blank). Accepts the sheet's stable id or its current name, and a `"row:col"`
   * key (or A1 reference).
   *
   * @throws {RangeError} If there is no such sheet, or the cell is neither a key nor a reference
   */
  getCellValue(sheet: string, key: string): CellValue {
    this._syncPendingData();
    const state = this._sheets.find((s) => s.uid === sheet) ?? this._findSheet(sheet);
    if (!state) throw new RangeError(`getCellValue: there is no sheet "${sheet}"`);
    let resolvedKey = key;
    if (!/^\d+:\d+$/.test(key)) {
      let coord: CellCoord;
      try {
        coord = refToCoord(key);
      } catch {
        throw new RangeError(`getCellValue: "${key}" is neither a cell key nor a reference`);
      }
      resolvedKey = cellKey(coord.row, coord.col);
    }
    return this._formulaEngine.cellValue(resolvedKey, state.name);
  }

  /**
   * Resolve a defined name (or cell/range reference) to its target sheet and
   * coordinates, with the sheet's stable id. Returns `null` when the name is
   * undefined or does not refer to cells (e.g. a constant or LAMBDA).
   */
  resolveName(name: string): ResolvedName | null {
    this._syncPendingData();
    const ref = this._formulaEngine.referenceOf(name, this._activeState.name);
    if (!ref) return null;
    const state = this._findSheet(ref.sheet);
    if (!state) return null;
    return {
      sheetId: state.uid,
      sheet: state.name,
      start: { ...ref.start },
      end: { ...ref.end },
    };
  }

  /**
   * The unbuffered visible cell range currently in the grid's viewport, for
   * hosts (such as an AI assistant) that need to know what the user is looking
   * at. Accounts for scroll position, custom column widths and filtered rows.
   */
  getViewport(): ViewportRange {
    const cellHeight = this._cellSize.height;
    const cellWidth = this._cellSize.width;
    const gridEl = this._grid;
    const bodyHeight = gridEl?.clientHeight
      ? Math.max(cellHeight, gridEl.clientHeight - cellHeight)
      : cellHeight * Y11nSpreadsheet.INITIAL_VIEW_ROWS;
    const viewWidth = gridEl?.clientWidth || cellWidth * Y11nSpreadsheet.INITIAL_VIEW_COLS;

    const visible = this._visibleRowList();
    const rowCount = visible ? visible.length : this.rows;
    const maxRowIdx = Math.max(0, rowCount - 1);
    const startVis = Math.max(0, Math.min(maxRowIdx, Math.floor(this._scrollTop / cellHeight)));
    const endVis = Math.max(
      startVis,
      Math.min(maxRowIdx, Math.ceil((this._scrollTop + bodyHeight) / cellHeight) - 1)
    );
    const startRow = visible ? (visible[startVis] ?? 0) : startVis;
    const endRow = visible ? (visible[endVis] ?? startRow) : endVis;

    const maxCol = Math.max(0, this.cols - 1);
    const startCol = Math.max(0, Math.min(maxCol, this._colAt(this._scrollLeft)));
    const endCol = Math.max(startCol, Math.min(maxCol, this._colAt(this._scrollLeft + Math.max(0, viewWidth - 1))));

    return {
      sheetId: this._activeState.uid,
      sheet: this._activeState.name,
      startRow,
      endRow,
      startCol,
      endCol,
    };
  }


  // ─── Collaborative mode: proposals ──────────────────

  /**
   * Listen to `operation` events: what `CollabSession` (and any host)
   * needs, as a function. Returns the function that stops listening.
   */
  onOperation(listener: (detail: OperationDetail) => void): () => void {
    const handler = (e: Event) => listener((e as CustomEvent<OperationDetail>).detail);
    this.addEventListener('operation', handler);
    return () => this.removeEventListener('operation', handler);
  }

  /**
   * The id of the proposal waiting for the server (`collaborative` mode), or
   * null. Sequenced user actions made meanwhile wait behind it.
   */
  get pendingProposal(): string | null {
    return this._proposal?.id ?? null;
  }

  /**
   * The server accepted a transaction this grid emitted. For a proposal
   * (`applied: false`, collaborative mode), the change is made now, as the
   * user's: recorded for undo and announced, not emitted again. For an
   * applied transaction there is nothing to do.
   *
   * @returns Whether a proposal was applied
   */
  confirmTransaction(id: string): boolean {
    const proposal = this._proposal;
    if (!proposal || proposal.id !== id) return false;
    const newer = this._writtenSince;
    this._writtenSince = null;
    this._proposal = null;
    this._prepareProposal(proposal.intent);
    if (proposal.intent.kind === 'command') {
      const { run } = proposal.intent;
      this._applyCommand(run, withoutNewer(run.sent!, newer ?? new Set(), this._view), false);
      this._nextProposal();
      this.requestUpdate();
      return true;
    }
    // Its operations went out with the proposal: the emission applying it makes is not sent again
    this._swallowEmit = true;
    try {
      this._applyProposal(proposal.intent);
    } finally {
      this._swallowEmit = false;
    }
    this._nextProposal();
    this.requestUpdate();
    return true;
  }

  /**
   * The server refused a transaction this grid emitted (or the host gave up
   * on it).
   *
   * - A proposal refused as `'stale'` (made on a workbook that has changed
   *   since) is proposed again, made on the workbook as it is now, under a new
   *   id (a new `operation` event, fired before this returns); when it no
   *   longer fits (its rows were deleted, its sheet removed), it is dropped
   *   and that is announced. Refused as `'denied'` or `'gave-up'`, it is
   *   dropped and announced.
   * - Applied transactions (last-writer-wins changes the grid made at once)
   *   are taken out of the undo history and `options.restore` (by default
   *   the `inverse` each was emitted with, newest first) is applied as a
   *   remote change would be; that is announced. A host relaying to a server
   *   passes what it computed (`CollabSession` does: inverses moved over the
   *   changes received since, with the co-editors' writes it held back).
   *   A stale applied transaction is the host's to resend: the grid does
   *   nothing for `'stale'`.
   *
   * @param id - The transaction's id, or the ids of several sent together
   * @returns Whether the grid knew the transaction
   */
  rejectTransaction(id: string | string[], options: RejectTransactionOptions = {}): boolean {
    const reason = options.reason ?? 'denied';
    const ids = Array.isArray(id) ? id : [id];
    const proposal = this._proposal;
    if (proposal && ids.includes(proposal.id)) {
      this._proposal = null;
      this._writtenSince = null;
      if (reason === 'stale') {
        this._emitProposal(proposal.intent);
      } else {
        const action = this._tc(intentAction(proposal.intent));
        this._modeAnnouncement = this._tc(reason === 'gave-up' ? 'proposalGivenUp' : 'proposalDenied', { action });
      }
      this._nextProposal();
      return true;
    }
    if (reason === 'stale') return false;
    const known = new Set(ids);
    const before = this._undoStack.length + this._redoStack.length;
    this._undoStack = this._undoStack.filter((b) => !b.txId || !known.has(b.txId));
    this._redoStack = this._redoStack.filter((b) => !b.txId || !known.has(b.txId));
    const restore = options.restore ?? [...ids].reverse().flatMap((i) => this._inverses.get(i) ?? []);
    for (const i of ids) this._inverses.delete(i);
    const found = before !== this._undoStack.length + this._redoStack.length || restore.length > 0;
    if (restore.length > 0) {
      const tx = parseOperations(
        { id: 'rollback:0', ops: restore, sequenced: restore.some(isSequenced), source: 'remote', applied: true },
        { operations: Number.MAX_SAFE_INTEGER, cellEntries: Number.MAX_SAFE_INTEGER }
      );
      this._applyRemoteNow(tx, {}, true);
      const cells = new Set<string>();
      for (const op of restore) if (op.type === 'setCells') for (const w of op.cells) cells.add(`${op.sheet}|${w.key}`);
      const count = Math.max(1, cells.size);
      this._modeAnnouncement = this._tc(reason === 'gave-up' ? 'changesGivenUp' : 'changesRefused', { count });
    }
    this.requestUpdate();
    return found;
  }

  /**
   * Say something about the user's changes that the grid cannot know by
   * itself (`CollabSession` uses it): changes dropped when the workbook was
   * reloaded from the server.
   */
  announceCollaboration(notice: 'dropped', count: number): void {
    if (notice === 'dropped' && count > 0) this._modeAnnouncement = this._tc('changesDropped', { count });
  }

  /** Propose a sequenced user action, or queue it behind the proposal waiting. */
  private _propose(intent: Intent): boolean {
    if (this._proposal) {
      this._intents.push(intent);
      return true;
    }
    return this._emitProposal(intent);
  }

  /** Emit an intent as a proposal (`applied: false`), made on the workbook as it is now. False when it no longer fits. */
  private _emitProposal(intent: Intent): boolean {
    const ops = this._proposalOps(intent);
    if (!ops) {
      if (intent.kind === 'command' && intent.run.command.automatic) return false;
      this._modeAnnouncement = this._tc('proposalDiscarded', { action: this._tc(intentAction(intent)) });
      return false;
    }
    const id = `${this._clientId}:${++this._transactionCount}`;
    this._proposal = { id, intent };
    this._writtenSince = intent.kind === 'command' ? new Set() : null;
    const transaction: Transaction = {
      id,
      ops,
      sequenced: true,
      source: intent.kind === 'history' ? intent.step : intent.kind === 'command' ? intent.run.source : 'user',
      applied: false,
    };
    this.dispatchEvent(new CustomEvent<OperationDetail>('operation', { detail: { transaction }, bubbles: true, composed: true }));
    return true;
  }

  /** The next queued sequenced action, once nothing waits. */
  private _nextProposal(): void {
    while (!this._proposal && this._intents.length > 0) this._emitProposal(this._intents.shift()!);
  }

  /** What a proposal sends: its operations on the workbook as it is now, or null when it no longer fits. */
  private _proposalOps(intent: Intent): Operation[] | null {
    if (intent.stale) return null;
    switch (intent.kind) {
      case 'structure': {
        const state = this._sheets.find((s) => s.id === intent.sheet);
        if (!state) return null;
        const { axis, kind, index, count } = intent.change;
        const size = axis === 'row' ? this._sheetRows(state) : this._sheetCols(state);
        if (kind === 'insert' ? index > size : index + count > size) return null;
        if (kind === 'delete' && count >= size) return null;
        return [{ type: 'structure', sheet: state.uid, axis, kind, index, count }];
      }
      case 'sort': {
        const state = this._sheets.find((s) => s.id === intent.sheet);
        if (!state) return null;
        const { range, keys, hasHeader } = intent.spec;
        if (range.end.row >= this._sheetRows(state) || range.end.col >= this._sheetCols(state)) return null;
        if (intent.recompute) {
          // The rows moved: sort again what is there now (only on the sheet shown, whose filter is known)
          if (!this._isShown(state)) return null;
          const first = range.start.row + (hasHeader ? 1 : 0);
          intent.targets = this._visibleRowsBetween(first, range.end.row);
          intent.order = this._computeSortOrder(intent.targets, keys);
          intent.recompute = false;
          if (intent.order.every((src, i) => src === intent.targets[i])) return null;
        }
        return [
          {
            type: 'sort',
            sheet: state.uid,
            range: { start: { ...range.start }, end: { ...range.end } },
            keys: keys.map((k) => ({ ...k })),
            hasHeader,
            targets: [...intent.targets],
            order: [...intent.order],
          },
        ];
      }
      case 'history': {
        if (!this._sheets.some((s) => s.id === intent.batch.sheetId)) return null;
        return this._structuralStep(intent.batch, intent.step).ops;
      }
      case 'sheet': {
        const op = intent.op;
        const state = this._sheets.find((s) => s.uid === op.sheet);
        switch (op.type) {
          case 'addSheet':
            return state || validateSheetName(op.name, this.sheets) ? null : [{ ...op }];
          case 'removeSheet':
            return state && this._sheets.length > 1 ? [{ ...op }] : null;
          case 'renameSheet':
            if (!state || state.name === op.name) return null;
            return validateSheetName(op.name, this.sheets.filter((n) => n !== state.name)) ? null : [{ ...op }];
          case 'moveSheet':
            return state ? [{ ...op }] : null;
        }
        return null;
      }
      case 'names':
        return intent.ops.map((op) => ({ ...op }));
      case 'command': {
        const ops = this._planCommand(intent.run);
        if (ops) intent.run.sent = ops;
        return ops;
      }
    }
  }

  /** Before a confirmed proposal is applied: show its sheet, and end an edit it would disturb. */
  private _prepareProposal(intent: Intent): void {
    this._syncPendingData();
    const sheetId = intent.kind === 'command' ? this._sheets.find((s) => s.uid === intent.run.command.sheet)?.id : intent.kind === 'history' ? intent.batch.sheetId : intent.kind === 'structure' || intent.kind === 'sort' ? intent.sheet : undefined;
    if (sheetId === undefined) {
      if (intent.kind === 'sheet') this._endEditForSheetChange();
      return;
    }
    const state = this._sheets.find((s) => s.id === sheetId);
    if (!state) return;
    if (this._isEditing && this._editSheetId === state.id) {
      this._exitRefMode();
      this._commitEdit();
    }
    if (!this._isShown(state)) this._activateSheet(state, 'user');
  }

  /** Make a confirmed proposal's change, as the user's (see `confirmTransaction()`). */
  private _applyProposal(intent: Intent): void {
    switch (intent.kind) {
      case 'structure': {
        const state = this._sheets.find((s) => s.id === intent.sheet);
        if (!state || !this._isShown(state)) return;
        this._commitBatch(this._structureBatch(intent.change, state, this._snapshotSelection()), 'user');
        this._afterStructure(intent.change, intent.done);
        return;
      }
      case 'sort': {
        const state = this._sheets.find((s) => s.id === intent.sheet);
        if (!state || !this._isShown(state)) return;
        const { spec, targets, order } = intent;
        const selection = this._snapshotSelection();
        const batch: CommandBatch = {
          deltas: [],
          selectionBefore: selection,
          selectionAfter: selection,
          operation: 'sort',
          sort: {
            detail: { range: { start: { ...spec.range.start }, end: { ...spec.range.end } }, keys: spec.keys.map((k) => ({ ...k })), hasHeader: spec.hasHeader },
            cells: this._computeSortCells(order, targets, spec.range.start.col, spec.range.end.col, state),
            targets: [...targets],
            order: [...order],
          },
        };
        this._commitBatch(batch, 'user');
        this._announceSort(spec, 0);
        return;
      }
      case 'history': {
        const { batch, step } = intent;
        if (!this._sheets.some((s) => s.id === batch.sheetId)) return;
        const count = this._transactionCount;
        if (step === 'undo') this._redoStack.push(batch);
        this._applyStructuralStep(batch, step);
        this._tagBatch(step === 'undo' ? batch : this._undoStack[this._undoStack.length - 1], count);
        return;
      }
      case 'sheet': {
        const op = intent.op;
        const state = this._sheets.find((s) => s.uid === op.sheet);
        switch (op.type) {
          case 'addSheet':
            this._addSheet(op.name, { id: op.sheet, index: op.index, rows: op.rows, cols: op.cols, activate: true }, 'user');
            this._modeAnnouncement = this._t('sheetAdded', { name: op.name });
            intent.done?.();
            return;
          case 'removeSheet':
            if (state && this._removeSheet(state, 'user')) this._modeAnnouncement = this._t('sheetDeleted', { name: state.name });
            return;
          case 'renameSheet':
            if (!state) return;
            {
              const previous = state.name;
              this._renameSheet(state, op.name, 'user');
              this._modeAnnouncement = this._t('sheetRenamed', { previous, name: op.name });
            }
            return;
          case 'moveSheet':
            if (state) this._moveSheet(state, op.index, 'user');
            return;
        }
        return;
      }
      case 'names': {
        const ctx: RemoteContext = { source: 'user', skip: () => {} };
        for (const op of intent.ops) {
          if (op.type === 'setName' || op.type === 'removeName' || op.type === 'renameName') this._applyRemoteName(op, ctx);
        }
        return;
      }
      case 'command':
        // Applied by confirmTransaction(), from the operations that were sent
        return;
    }
  }

  /**
   * A co-editor's row/column change or sort reached a sheet: the proposal
   * waiting and the actions queued behind it follow it (a row change moves
   * with its rows, a sort is computed again), or can no longer be made.
   */
  private _transformProposals(state: SheetState, over: { change: StructureChange } | { sort: SortOperation }): void {
    const intents = this._proposal ? [this._proposal.intent, ...this._intents] : [...this._intents];
    for (const intent of intents) {
      if (intent.kind === 'history') {
        if (intent.batch.sheetId === state.id) intent.stale = true;
        continue;
      }
      if (intent.kind === 'command') {
        if (!followRun(intent.run, 'change' in over ? { sheet: state.uid, change: over.change } : over.sort, this._sheetNames)) intent.stale = true;
        continue;
      }
      if ((intent.kind !== 'structure' && intent.kind !== 'sort') || intent.sheet !== state.id) continue;
      if (!('change' in over)) {
        if (intent.kind === 'sort') intent.recompute = true;
        continue;
      }
      if (intent.kind === 'structure') {
        const moved = transformStructureChange(intent.change, over.change);
        if (moved) intent.change = moved;
        else intent.stale = true;
        continue;
      }
      // A sort: its range follows its rows or columns, and it is computed again
      const { range } = intent.spec;
      const isRow = over.change.axis === 'row';
      const lo = isRow ? range.start.row : range.start.col;
      const hi = isRow ? range.end.row : range.end.col;
      // Ends that were deleted: what is left of the range in between
      let start = shiftIndex(lo, over.change);
      let end = shiftIndex(hi, over.change);
      if (start === null) start = over.change.index;
      if (end === null) end = over.change.index - 1;
      if (end < start) {
        intent.stale = true;
        continue;
      }
      intent.spec.range = isRow
        ? { start: { row: start, col: range.start.col }, end: { row: end, col: range.end.col } }
        : { start: { row: range.start.row, col: start }, end: { row: range.end.row, col: end } };
      intent.spec.keys = isRow
        ? intent.spec.keys
        : intent.spec.keys.flatMap((k) => {
            const col = shiftIndex(k.col, over.change);
            return col === null ? [] : [{ ...k, col }];
          });
      if (intent.spec.keys.length === 0) intent.stale = true;
      intent.recompute = true;
    }
  }

  /** Give a recorded batch the id of the transaction emitted for it since `count`, so a refusal can find it. */
  private _tagBatch(batch: CommandBatch | undefined, count: number): void {
    if (batch && this._transactionCount > count) batch.txId = `${this._clientId}:${count + 1}`;
  }

  private _applyRemoteNow(tx: Transaction, options: ApplyRemoteOptions, quiet = false): void {
    this._syncPendingData();
    const hadFocus = this._gridHasFocus();
    const shown = this._activeSheetId;
    const selection = JSON.stringify(this._snapshotSelection());
    const ctx: RemoteContext = { source: 'remote', author: options.author, skip: (op, reason) => options.onSkip?.(op, reason), quiet };
    for (const op of tx.ops) this._applyRemoteOp(op, ctx);
    this.requestUpdate();
    // The active cell moved with its content: so does the focus, if the grid had it
    if (hadFocus && shown === this._activeSheetId && JSON.stringify(this._snapshotSelection()) !== selection) {
      this.updateComplete.then(() => {
        if (!this._isEditing && !this._focusedOutside()) this._focusActiveCell();
      });
    }
  }

  /** Remote transactions that waited for a progressive paste to end. */
  private _flushRemoteQueue(): void {
    while (this._remoteQueue.length > 0 && !this._pasteInProgress) {
      const { tx, options } = this._remoteQueue.shift()!;
      this._applyRemoteNow(tx, options);
    }
  }

  /** One remote operation, as `applyOperations()` applies it (see `applyRemote()`). */
  private _applyRemoteOp(op: Operation, ctx: RemoteContext): void {
    if (op.type === 'setName' || op.type === 'removeName' || op.type === 'renameName') {
      this._applyRemoteName(op, ctx);
      return;
    }
    const state = this._sheets.find((s) => s.uid === op.sheet);
    if (op.type === 'addSheet') {
      if (state) return ctx.skip(op, `there is already a sheet "${op.sheet}"`);
      const wrong = validateSheetName(op.name, this.sheets);
      if (wrong) return ctx.skip(op, wrong);
      const data = !op.local && op.cells ? new Map(cellEntries(op.cells)) : undefined;
      const options: AddSheetOptions = { id: op.sheet, index: op.index, rows: op.rows, cols: op.cols, data };
      if (op.local) options.local = true;
      if (op.meta) options.meta = op.meta;
      this._addSheet(op.name, options, 'remote');
      return;
    }
    if (!state) return ctx.skip(op, `there is no sheet "${op.sheet}"`);
    const shown = this._isShown(state);
    const who = this._who(ctx.author);
    switch (op.type) {
      case 'removeSheet':
        if (this._sheets.length === 1) return ctx.skip(op, 'a workbook needs at least one sheet');
        this._removeSheet(state, 'remote', ctx.author);
        return;
      case 'renameSheet': {
        const old = state.name;
        if (old === op.name) return;
        const wrong = validateSheetName(op.name, this.sheets.filter((n) => n !== old));
        if (wrong) return ctx.skip(op, wrong);
        this._renameSheet(state, op.name, 'remote');
        if (shown) this._announceRemote(this._tc('sheetRenamed', { who, old, name: op.name }));
        return;
      }
      case 'moveSheet':
        this._moveSheet(state, op.index, 'remote');
        return;
      case 'setSheetMeta':
        if (op.meta) state.meta = JSON.parse(JSON.stringify(op.meta)) as Record<string, unknown>;
        else delete state.meta;
        return;
    }
    if (state.local && ctx.source === 'remote') return ctx.skip(op, 'the sheet is local: its content is not shared');
    const selection = this._sheetSelection(state);
    switch (op.type) {
      case 'setObject':
      case 'removeObject':
        this._applyObjectOperation(state, op, ctx);
        return;
      case 'setTable':
      case 'removeTable':
      case 'renameTable':
      case 'renameTableColumn':
        this._applyTable(state, op, ctx);
        return;
      case 'setCells':
        this._applyRemoteCells(state, op, ctx);
        return;
      case 'setColumnWidths': {
        const cols = this._sheetCols(state);
        const widths = this._sheetWidths(state);
        const deltas: WidthDelta[] = [];
        for (const { col, width } of op.columns) {
          if (col >= cols) ctx.skip(op, `column ${col} is outside the sheet`);
          else deltas.push({ col, before: widths.get(col) ?? null, after: width });
        }
        if (deltas.length === 0) return;
        this._applyWidthBatch(
          { deltas: [], selectionBefore: selection, selectionAfter: selection, operation: 'format', widths: deltas },
          'after',
          ctx.source,
          state
        );
        return;
      }
      case 'setFrozen':
        this._setFrozen(op.rows, op.cols, ctx.source, state);
        return;
      case 'setConditionalFormats': {
        const rows = this._sheetRows(state);
        const cols = this._sheetCols(state);
        const outside = op.rules.find((r) => r.range.end.row >= rows || r.range.end.col >= cols);
        if (outside) return ctx.skip(op, `the range of rule "${outside.id}" is outside the sheet`);
        const conditional = { before: this._sheetRules(state), after: op.rules.map(cloneConditionalRule) };
        this._applyConditionalBatch(
          { deltas: [], selectionBefore: selection, selectionAfter: selection, operation: 'format', conditional },
          'after',
          ctx.source,
          state
        );
        return;
      }
      case 'structure': {
        const { axis, kind, index, count } = op;
        const change: StructureChange = { axis, kind, index, count };
        const size = axis === 'row' ? this._sheetRows(state) : this._sheetCols(state);
        if (kind === 'insert' ? index > size : index + count > size) return ctx.skip(op, `${index}+${count} is outside the sheet`);
        if (kind === 'delete' && count >= size) return ctx.skip(op, 'at least one row and column must remain');
        const message = this._describeStructure(change, size, ctx.author);
        // An edit on the sheet follows its cell, or ends with it
        if (this._isEditing && this._editingCellKey && this._editSheetId === state.id) {
          const { row, col } = parseKey(this._editingCellKey);
          const moved = shiftIndex(axis === 'row' ? row : col, change);
          if (moved === null) {
            this._cancelEditByRemote(this._tc('editCancelled', { ref: coordToRef({ row, col }), reason: message }));
          }
          else this._editingCellKey = axis === 'row' ? cellKey(moved, col) : cellKey(row, moved);
        }
        const scroll = shown ? this._scrollAnchor() : null;
        this._mutationCount++;
        // Coordinates on this sheet went stale: a paste waiting for the clipboard is dropped
        this._bumpGeneration(state.id);
        const rulesBefore = this._sheetRules(state);
        this._applyStructureBatch(this._structureBatch(change, state, selection), 'after', 'remote', state);
        // The user's own history on the sheet follows the cells (or goes, where it cannot)
        this._transformHistory(state, { change }, rulesBefore);
        this._transformProposals(state, { change });
        if (scroll) this._followScroll(scroll, change);
        if (shown) this._announceRemote(message);
        return;
      }
      case 'sort': {
        const { range } = op;
        if (range.end.row >= this._sheetRows(state) || range.end.col >= this._sheetCols(state)) {
          return ctx.skip(op, 'the range is outside the sheet');
        }
        const sort: SortBatch = {
          detail: { range, keys: op.keys, hasHeader: op.hasHeader },
          cells: this._computeSortCells(op.order, op.targets, range.start.col, range.end.col, state),
          targets: op.targets,
          order: op.order,
        };
        this._mutationCount++;
        this._applySortBatch(
          { deltas: [], selectionBefore: selection, selectionAfter: selection, operation: 'sort', sort },
          'after',
          'remote',
          state
        );
        this._transformHistory(state, { sort: { targets: op.targets, order: op.order, range } }, this._sheetRules(state));
        this._transformProposals(state, { sort: op });
        if (shown) this._announceRemote(this._tc('sorted', { who, range: rangeToA1(range) }));
        return;
      }
    }
  }

  /** A remote `setCells`: values and formats as written, recalculated like any change. */
  private _applyRemoteCells(state: SheetState, op: SetCellsOperation, ctx: RemoteContext): void {
    const rows = this._sheetRows(state);
    const cols = this._sheetCols(state);
    const written: string[] = [];
    const formatted: string[] = [];
    let values = 0;
    for (const write of op.cells) {
      const { row, col } = parseKey(write.key);
      if (row >= rows || col >= cols) {
        ctx.skip(op, `${write.key} is outside the sheet`);
        continue;
      }
      if (write.value !== undefined) {
        this._applyRawValueByString(write.key, write.value, state);
        values++;
      }
      if (write.format !== undefined) {
        this._applyCellFormat(write.key, write.format ? { ...write.format } : undefined, state);
        formatted.push(write.key);
      }
      written.push(write.key);
    }
    if (ctx.source === 'remote' && ctx.author && written.length > 0) {
      let writers = this._remoteWriters.get(state.id);
      if (!writers) this._remoteWriters.set(state.id, (writers = new Map()));
      for (const key of written) writers.set(key, ctx.author);
    }
    if (written.length === 0) return;
    this._mutationCount++;
    this._recalcAffectedOn(state, written);
    if (!this._isShown(state)) return;
    const data = this._internalData;
    this._dispatchDataChange({
      updates: written.map((id) => ({ id, value: data.get(id)?.rawValue ?? '' })),
      source: ctx.source,
      operation: values > 0 ? 'edit' : 'format',
    });
    if (formatted.length > 0) {
      this._dispatchFormatChange({ cellIds: formatted, format: { ...data.get(formatted[0])?.format }, source: ctx.source });
    }
    if (ctx.source === 'remote' && !ctx.quiet && written.includes(this._getActiveCellKey())) {
      const ref = this._getActiveCellRef();
      this._announceRemote(ctx.author ? this._tc('cellChangedBy', { ref, who: ctx.author }) : this._tc('cellChanged', { ref }));
    }
  }

  /** A remote change to the defined names, as `applyOperations()` makes it. */
  private _applyRemoteName(
    op: SetNameOperation | RemoveNameOperation | RenameNameOperation,
    ctx: RemoteContext
  ): void {
    const names = this._formulaEngine.getNames();
    const find = (name: string) => names.find((n) => foldCase(n.name) === foldCase(name));
    switch (op.type) {
      case 'setName': {
        if (this._formulaEngine.findTable(op.name)) return ctx.skip(op, `there is a table "${op.name}"`);
        const sheet = op.sheet === null ? undefined : this._sheets.find((s) => s.uid === op.sheet);
        this._defineNameOn(op.name, op.refersTo.startsWith('=') ? op.refersTo : '=' + op.refersTo, sheet?.name ?? '');
        break;
      }
      case 'removeName':
        if (!this._formulaEngine.removeName(op.name)) return ctx.skip(op, `there is no name "${op.name}"`);
        break;
      case 'renameName': {
        const old = find(op.name);
        if (!old) return ctx.skip(op, `there is no name "${op.name}"`);
        const renamed = foldCase(op.name) !== foldCase(op.newName);
        if (renamed && find(op.newName)) return ctx.skip(op, `there is already a name "${op.newName}"`);
        if (this._formulaEngine.findTable(op.newName)) return ctx.skip(op, `there is a table "${op.newName}"`);
        this._formulaEngine.removeName(op.name);
        // Formulas that use it follow, its own definition included; the new name goes last
        const definition = renamed ? this._renameNameEverywhere(op.name, op.newName, old.formula) : old.formula;
        this._defineNameOn(op.newName, definition, old.sheet);
        break;
      }
    }
    this._namesChanged(ctx.source);
  }

  /** Define (or redefine, in place) a name based on a sheet, or on none: `''` or a sheet that is not there. */
  private _defineNameOn(name: string, formula: string, sheet: string): void {
    if (sheet !== '' && this._formulaEngine.hasSheet(sheet)) {
      this._formulaEngine.defineName(name, formula, sheet);
      return;
    }
    const names = this._formulaEngine.getNames();
    const i = names.findIndex((n) => foldCase(n.name) === foldCase(name));
    const entry = { name, formula, sheet: '' };
    if (i >= 0) names[i] = entry;
    else names.push(entry);
    this._formulaEngine.setNames(names);
  }

  /** End an edit whose cell a co-editor deleted, without committing it, and say so (assertively). */
  private _cancelEditByRemote(message: string): void {
    const hadFocus = this._gridHasFocus();
    this._refMode = false;
    this._isEditing = false;
    this._editingCellKey = null;
    this._editListMode = false;
    this._validationMessage = '';
    this._modeAnnouncement = message;
    this.shadowRoot?.querySelector<Y11nFormulaBar>('y11n-formula-bar')?.resetDraft();
    if (hadFocus) {
      this.updateComplete.then(() => {
        if (!this._focusedOutside()) this._focusActiveCell();
      });
    }
  }

  /** Who a remote change is attributed to in announcements. */
  private _who(author: string | undefined): string {
    return author || this._tc('someone');
  }

  /** "Ana inserted 2 rows above row 5", "Ana deleted columns C to D". */
  private _describeStructure(change: StructureChange, size: number, author: string | undefined): string {
    const { axis, kind, index, count } = change;
    const isRow = axis === 'row';
    const label = (i: number) => (isRow ? String(i + 1) : colToLetter(i));
    const who = this._who(author);
    if (kind === 'delete') {
      const key = isRow ? (count === 1 ? 'deletedRow' : 'deletedRows') : count === 1 ? 'deletedColumn' : 'deletedColumns';
      return this._tc(key, { who, first: label(index), last: label(index + count - 1) });
    }
    if (index < size) return this._tc(isRow ? 'insertedRowsAbove' : 'insertedColumnsLeft', { who, count, at: label(index) });
    return this._tc(isRow ? 'insertedRowsBelow' : 'insertedColumnsRight', { who, count, at: label(index - 1) });
  }

  /**
   * Say a remote change in the polite region for them. Messages are
   * coalesced: one announcement at most every second, with what came in since.
   */
  private _announceRemote(message: string): void {
    this._remotePending.push(message);
    if (this._remoteTimer === null) this._flushRemoteAnnouncements();
  }

  private _flushRemoteAnnouncements(): void {
    this._remoteTimer = null;
    if (this._remotePending.length === 0) return;
    const text = this._remotePending.join('. ');
    this._remotePending = [];
    // The same text again is read again
    this._remoteAnnouncement = text === this._remoteAnnouncement ? `${text} ` : text;
    this._remoteTimer = setTimeout(() => this._flushRemoteAnnouncements(), 1000);
  }

  /** The row and column at the top left of the scrolled view, and how far into them it is scrolled. */
  private _scrollAnchor(): { row: number; col: number; dy: number; dx: number } | null {
    const grid = this._grid;
    if (!grid) return null;
    const visible = this._visibleRowList();
    const i = Math.floor(grid.scrollTop / this._cellSize.height);
    const row = visible ? (visible[Math.min(i, visible.length - 1)] ?? 0) : Math.min(i, this.rows - 1);
    const col = this._colAt(grid.scrollLeft);
    return { row, col, dy: grid.scrollTop - this._rowTop(row), dx: grid.scrollLeft - this._colLeft(col) };
  }

  /** After a remote row/column change: scroll so the content that was at the top left stays there. */
  private _followScroll(anchor: { row: number; col: number; dy: number; dx: number }, change: StructureChange): void {
    const move = (p: number, size: number) => Math.max(0, Math.min(shiftIndex(p, change) ?? change.index, size - 1));
    const top = change.axis === 'row' ? this._rowTop(move(anchor.row, this.rows)) + anchor.dy : null;
    const left = change.axis === 'col' ? this._colLeft(move(anchor.col, this.cols)) + anchor.dx : null;
    this.updateComplete.then(() => {
      const grid = this._grid;
      if (!grid) return;
      if (top !== null && Math.abs(grid.scrollTop - top) >= 1) grid.scrollTop = top;
      if (left !== null && Math.abs(grid.scrollLeft - left) >= 1) grid.scrollLeft = left;
    });
  }

  // ─── Tables API ─────────────────────────────────────

  /**
   * Make a table of a range (default: the selection) whose first row holds
   * the column names. Formulas can then use it by name: `=SUM(Sales[Amount])`.
   * One undo step.
   *
   * @returns The table's id
   * @throws {RangeError} If the range can't be a table (outside the sheet, no data row, over another table or a
   *   formula's spill), or the name is taken or not valid
   */
  addTable(range?: SelectionRange, options: AddTableOptions = {}): string {
    this._syncPendingData();
    const state = options.sheet === undefined ? this._activeState : this._requireSheet(options.sheet, 'addTable');
    const cells = this._normalizeRange(range ?? this._selection.range, 'addTable', this._sheetRows(state), this._sheetCols(state));
    return this._tables.add(this._view.sheet(state.uid)!, cells, options);
  }

  /** The tables of a sheet (default: the one shown), with their column names. */
  getTables(sheet?: string): TableInfo[] {
    this._syncPendingData();
    const state = sheet === undefined ? this._activeState : this._requireSheet(sheet, 'getTables');
    return this._tables.list(this._view.sheet(state.uid)!);
  }

  /**
   * Change a table: its name, range, totals or style. Each kind of change is
   * its own undo step.
   *
   * @returns Whether there is such a table
   * @throws {RangeError} If the name or range is not possible
   */
  updateTable(id: string, changes: TableChanges): boolean {
    this._syncPendingData();
    return this._tables.update(id, changes);
  }

  /** Turn a table into plain cells (Excel's "Convert to range"): its cells stay, formulas that use it get plain references. */
  removeTable(id: string): boolean {
    this._syncPendingData();
    return this._tables.remove(id, 'programmatic');
  }

  /** Add a row at the end of the table the active cell is in, above its totals, as a user action. */
  addTableRow(): boolean {
    return this._readyForCommand() && this._tables.addRow();
  }

  // ─── Pivot tables API ───────────────────────────────

  /**
   * Insert a pivot table: a `GROUPBY` or `PIVOTBY` formula written from its
   * fields, on a new sheet or from `target.cell` on. One undo step (a new
   * sheet stays).
   *
   * @returns The sheet's name and the cell of the formula
   * @throws {RangeError} If the source or a field is not there, or the model lacks a row or value field
   */
  insertPivotTable(model: PivotModel, target: PivotTarget = {}): { sheet: string; cell: CellCoord } {
    this._syncPendingData();
    return this._pivots.insertFor(model, target);
  }

  /** The pivot tables of a sheet (default: the one shown) that were made with the dialog or `insertPivotTable()`. */
  getPivotTables(sheet?: string): PivotInfo[] {
    this._syncPendingData();
    return this._pivots.list(this._viewOf(sheet, 'getPivotTables'));
  }

  /** The pivot table around a cell, also when its formula was typed; null when there is none. */
  getPivotTable(cell: CellCoord, sheet?: string): PivotInfo | null {
    this._syncPendingData();
    return this._pivots.at(this._viewOf(sheet, 'getPivotTable'), cell);
  }

  /**
   * Change the pivot table around a cell. One undo step.
   *
   * @returns Whether there is one
   * @throws {RangeError} As `insertPivotTable()`
   */
  updatePivotTable(cell: CellCoord, model: PivotModel, options: Omit<PivotTarget, 'cell'> = {}): boolean {
    this._syncPendingData();
    return this._pivots.updateFor(this._viewOf(options.sheet, 'updatePivotTable'), cell, model, options);
  }

  /** Open the pivot table dialog: for the pivot table the active cell is in, or to create one from the data around it. */
  async openPivotDialog(): Promise<boolean> {
    return this._readyForCommand() && this._pivots.openDialog();
  }

  /** Show the rows behind the pivot table number in the active cell on a new sheet, as a user action. */
  showPivotDetails(): boolean {
    return this._readyForCommand() && this._pivots.showDetails();
  }

  // ─── Charts API ─────────────────────────────────────

  /**
   * Add a chart. Without options, a column chart of the data around the
   * active cell, beside it. One undo step.
   *
   * @returns The chart's id
   * @throws {RangeError} If an option is not valid, or the sheet has as many charts as it can have
   */
  addChart(options: AddChartOptions = {}): string {
    this._syncPendingData();
    return this._charts.add(this._viewOf(options.sheet, 'addChart'), options);
  }

  /** The charts of a sheet (default: the one shown). */
  getCharts(sheet?: string): SheetChart[] {
    this._syncPendingData();
    return this._charts.list(this._viewOf(sheet, 'getCharts'));
  }

  /**
   * Change a chart: what is given replaces what it has. One undo step.
   *
   * @returns Whether there is such a chart
   * @throws {RangeError} If a change is not valid
   */
  updateChart(id: string, changes: ChartChanges): boolean {
    this._syncPendingData();
    return this._charts.update(id, changes);
  }

  /** Remove a chart. Its data stays. */
  removeChart(id: string): boolean {
    this._syncPendingData();
    return this._charts.remove(id);
  }

  /** Open the chart dialog: for a chart of the sheet shown, or to create one from the data around the active cell. */
  async openChartDialog(id?: string): Promise<boolean> {
    return this._readyForCommand() && this._charts.openDialog(id ?? null);
  }

  /** Put the keyboard focus on a chart of the sheet shown, as Alt+Shift+J does. */
  focusChart(id: string): boolean {
    return this._readyForCommand() && this._charts.focusChart(id);
  }

  /**
   * Draw a small chart in each cell of a range. `source` is the data of the
   * first cell, relative as in a formula that is filled over the range. They
   * take the place of any others there. One undo step.
   *
   * @returns The id of these sparklines
   * @throws {RangeError} If an option is not valid
   */
  addSparklines(options: AddSparklinesOptions): string {
    this._syncPendingData();
    return this._charts.addSparklines(this._viewOf(options.sheet, 'addSparklines'), options);
  }

  /** The sparklines of a sheet (default: the one shown). */
  getSparklines(sheet?: string): SheetSparkline[] {
    this._syncPendingData();
    return this._charts.listSparklines(this._viewOf(sheet, 'getSparklines'));
  }

  /**
   * Remove the sparklines in a range (default: the selection) of the sheet shown.
   *
   * @returns Whether there were any
   */
  removeSparklines(range: SelectionRange = this._selection.range): boolean {
    this._syncPendingData();
    return this._charts.removeSparklines(this._viewOf(undefined, 'removeSparklines'), range);
  }

  /** Open the sparkline dialog: for those the active cell is in, or to add some beside the selected numbers. */
  async openSparklineDialog(): Promise<boolean> {
    return this._readyForCommand() && this._charts.openSparklineDialog();
  }

  private _viewOf(sheet: string | undefined, method: string): SheetView {
    return this._view.sheet((sheet === undefined ? this._activeState : this._requireSheet(sheet, method)).uid)!;
  }

  /** Open the table dialog: for the table the active cell is in, or to create one from the selection. */
  async openTableDialog(): Promise<boolean> {
    return this._readyForCommand() && this._tables.openDialog();
  }

  // ─── Names API ───────────────────────────────────────

  /**
   * Define a name that formulas can use: for a range (`=A1:A10`,
   * `=Sheet2!B2`), a constant (`=0.19`) or a function (`=LAMBDA(x, x * 2)`,
   * called as `Name(3)`). Names are workbook-wide and not case-sensitive;
   * defining an existing name replaces it. The references a name holds move
   * when rows or columns are inserted or deleted. Not undoable.
   *
   * @param name - Letters, digits, `_` and `.`, not starting with a digit, and not a cell reference like `A1`
   * @param refersTo - A formula, with or without the leading `=`
   * @param sheet - Sheet that references without a sheet name point to. Default: the sheet being shown
   * @throws {RangeError} If the name is invalid or there is no such sheet
   */
  defineName(name: string, refersTo: string, sheet?: string): void {
    this._syncPendingData();
    if (!isValidName(name)) throw new RangeError(`defineName: "${name}" is not a valid name`);
    if (this._formulaEngine.findTable(name)) throw new RangeError(`defineName: "${name}" is the name of a table`);
    const scope = sheet === undefined ? this._activeState : this._requireSheet(sheet, 'defineName');
    const before = this._workbookNames();
    this._formulaEngine.defineName(name, refersTo, scope.name);
    this._namesChanged('programmatic', before);
  }

  /**
   * Remove a defined name. Formulas that use it show `#NAME?`.
   *
   * @returns Whether the name existed
   */
  removeName(name: string): boolean {
    this._syncPendingData();
    const before = this._workbookNames();
    if (!this._formulaEngine.removeName(name)) return false;
    this._namesChanged('programmatic', before);
    return true;
  }

  /** The defined names. */
  getNames(): DefinedName[] {
    return this._formulaEngine.getNames().map((n) => ({ name: n.name, refersTo: n.formula, sheet: n.sheet }));
  }

  /**
   * Replace all defined names (e.g. when loading a saved workbook):
   * `setNames(getNames())` changes nothing. A name without `sheet` is based
   * on the sheet being shown. A name whose `sheet` is not a sheet of the
   * workbook (`getNames()` gives `''` for a name whose sheet was removed)
   * keeps having none: it still works as a constant or with sheet-qualified
   * references, and its references without a sheet name are `#REF!`.
   *
   * @throws {RangeError} If a name is invalid
   */
  setNames(names: Array<{ name: string; refersTo: string; sheet?: string }>): void {
    this._syncPendingData();
    for (const n of names) {
      if (!isValidName(n.name)) throw new RangeError(`setNames: "${n.name}" is not a valid name`);
      if (this._formulaEngine.findTable(n.name)) throw new RangeError(`setNames: "${n.name}" is the name of a table`);
    }
    const before = this._workbookNames();
    // A name based on a sheet that doesn't exist (as getNames() reports one whose
    // sheet was removed) stays that way; only a name without a sheet gets this one
    this._formulaEngine.setNames(
      names.map((n) => ({ name: n.name, formula: n.refersTo, sheet: n.sheet ?? this._activeState.name }))
    );
    this._namesChanged('programmatic', before);
  }

  /**
   * Select the cells a reference or a defined name stands for, showing
   * their sheet: `goTo('B5')`, `goTo('A1:C3')`, `goTo('Orders!A2')`,
   * `goTo('sales')`. What typing into the Name Box and pressing Enter does.
   *
   * @returns False when the text is not a reference or a name for cells, or the cells are outside the grid
   */
  goTo(reference: string): boolean {
    this._syncPendingData();
    const target = this._formulaEngine.referenceOf(reference, this._activeState.name);
    return !!target && this._goToRange(target, 'programmatic');
  }

  /**
   * Go to where a co-editor is (`collaborators`): show their sheet and make
   * their active cell the active cell, as a user's navigation does (an open
   * edit is committed first).
   *
   * @returns False when there is no collaborator with that id, or their sheet or cell is not in this grid
   */
  goToCollaborator(id: string): boolean {
    const who = this.collaborators.find((c) => c.id === id);
    if (!who) return false;
    const state = this._sheets.find((s) => s.uid === who.sheet);
    const cell = parsePresenceKey(who.activeCell);
    if (!state || !cell) return false;
    this._syncPendingData();
    return this._goToRange({ sheet: state.name, start: cell, end: cell }, 'user');
  }

  /**
   * Open the name manager (what Ctrl+F3 does): a dialog that lists the
   * defined names and lets users add, edit, delete and go to them. Users'
   * changes fire the cancelable `before-names-change`; in read-only mode the
   * names can only be looked at.
   */
  async openNameManager(): Promise<boolean> {
    this._syncPendingData();
    if (this._isEditing) {
      this._exitRefMode();
      this._commitEdit();
    }
    this._closeFilterMenu(false);
    this._closePasteSpecial(false);
    this.closeConditionalFormatManager(false);
    this.closeCellValues(false);
    this._dialogOpener = this._focusedOutside();
    this._nameManagerStatus = '';
    this._nameManagerOpen = true;
    if (!this._nameManagerCleanup) {
      const onPointerDown = (e: PointerEvent) => {
        const el = this.renderRoot.querySelector('y11n-name-manager');
        if (el && e.composedPath().includes(el)) return;
        this.closeNameManager(false);
      };
      document.addEventListener('pointerdown', onPointerDown);
      this._nameManagerCleanup = () => document.removeEventListener('pointerdown', onPointerDown);
    }
    this._modeAnnouncement = '';
    await this.updateComplete;
    const dialog = this.renderRoot.querySelector<Y11nNameManager>('y11n-name-manager');
    await dialog?.updateComplete;
    dialog?.focusInitial();
    return true;
  }

  /**
   * Close the name manager.
   *
   * @param focusCell - Return focus to the active cell. Default: true
   */
  closeNameManager(focusCell = true): void {
    this._nameManagerCleanup?.();
    this._nameManagerCleanup = null;
    if (!this._nameManagerOpen) return;
    this._nameManagerOpen = false;
    if (focusCell) this._returnFocus();
  }

  /** Move the keyboard focus to the Name Box (what Ctrl+G does). */
  focusNameBox(): void {
    this.shadowRoot?.querySelector<Y11nFormulaBar>('y11n-formula-bar')?.focusNameBox();
  }

  // ─── Name Internals ─────────────────────────────────

  private _goToRange(
    target: { sheet: string; start: CellCoord; end: CellCoord },
    source: 'user' | 'programmatic'
  ): boolean {
    const state = this._findSheet(target.sheet);
    if (!state) return false;
    if (this._isEditing) {
      this._exitRefMode();
      this._commitEdit();
    }
    const rows = state.id === this._activeSheetId ? this.rows : state.rows;
    const cols = state.id === this._activeSheetId ? this.cols : state.cols;
    if (target.start.row >= rows || target.start.col >= cols) return false;
    if (!this._activateSheet(state, source)) return false;
    const clamp = (c: CellCoord): CellCoord => ({ row: Math.min(c.row, rows - 1), col: Math.min(c.col, cols - 1) });
    const start = clamp(target.start);
    // The first cell of the range becomes the active one
    this._restoreSelection({ anchor: clamp(target.end), head: start, active: null });
    this._ensureCellVisible(this._selection.activeCell.row, start.col);
    this.requestUpdate();
    return true;
  }

  /** The current selection as an absolute, sheet-qualified reference: `=Sheet1!$A$1:$B$3`. */
  private _selectionReference(): string {
    const { start, end } = this._selection.range;
    const abs = (c: CellCoord) => `$${colToLetter(c.col)}$${c.row + 1}`;
    const cells = start.row === end.row && start.col === end.col ? abs(start) : `${abs(start)}:${abs(end)}`;
    return `=${sheetPrefix(this._activeState.name)}${cells}`;
  }

  /** The defined name whose cells are exactly the selection, for the Name Box. */
  private _selectionName(): string {
    if (!this._nameRanges) {
      this._nameRanges = [];
      for (const n of this._formulaEngine.getNames()) {
        const range = this._formulaEngine.referenceOf(n.name);
        if (range) this._nameRanges.push({ name: n.name, ...range });
      }
    }
    if (this._nameRanges.length === 0) return '';
    const { start, end } = this._selection.range;
    const sheet = this._activeState.name;
    const match = this._nameRanges.find(
      (r) =>
        r.sheet === sheet &&
        r.start.row === start.row &&
        r.start.col === start.col &&
        r.end.row === end.row &&
        r.end.col === end.col
    );
    return match?.name ?? '';
  }

  private _nameListCache: { key: string; list: string[] } | null = null;

  /** The defined names in alphabetical order, for the Name Box's suggestions. */
  private _nameList(): string[] {
    const names = this._formulaEngine.getNames().map((n) => n.name);
    const key = names.join('\n');
    if (this._nameListCache?.key !== key) {
      const list = names.sort((x, y) => x.localeCompare(y, undefined, { sensitivity: 'base' }));
      this._nameListCache = { key, list };
    }
    return this._nameListCache.list;
  }

  /**
   * Change the defined names for a user: refused in read-only mode, and
   * `before-names-change` (describing the result) can veto it.
   */
  private _changeNamesByUser(next: DefinedName[], apply: () => void, rename?: { from: string; to: string }): boolean {
    if (this.readOnly) {
      this._modeAnnouncement = this._t('readOnlyNames');
      return false;
    }
    if (this._refuseStructureChange('cannotChangeNames')) return false;
    const event = new CustomEvent<NamesChangeDetail>('before-names-change', {
      detail: { names: next, source: 'user' },
      bubbles: true,
      composed: true,
      cancelable: true,
    });
    if (!this.dispatchEvent(event)) return false;
    const before = this._workbookNames();
    if (this.collaborative) {
      // Sequenced: the operations that turn the names into `next`, applied when confirmed
      const idOf = new Map(this._sheets.map((s) => [foldCase(s.name), s.uid]));
      const wanted: WorkbookName[] = next.map((n) => ({ name: n.name, refersTo: n.refersTo, sheet: idOf.get(foldCase(n.sheet ?? '')) ?? null }));
      const ops = this._nameOps(before, wanted, rename);
      return ops.length === 0 || this._propose({ kind: 'names', ops });
    }
    apply();
    this._namesChanged('user', before, rename);
    return true;
  }

  /** Show an outcome in the name manager. The same text twice in a row is announced again. */
  private _setNameStatus(text: string): void {
    if (this._nameManagerStatus !== text) {
      this._nameManagerStatus = text;
      return;
    }
    this._nameManagerStatus = '';
    this.updateComplete.then(() => {
      this._nameManagerStatus = text;
    });
  }

  private _handleNameSave(e: CustomEvent<NameSaveDetail>): void {
    const { name, refersTo, previous } = e.detail;
    if (this._formulaEngine.findTable(name)) {
      this._setNameStatus(this._t('nameIsTable', { name }));
      return;
    }
    const scope = this._findSheet(e.detail.sheet) ?? this._activeState;
    const same = (a: string, b: string) => foldCase(a) === foldCase(b);
    const renamed = previous !== undefined && !same(previous, name);
    if (renamed) {
      const conflict = this._renameConflict(previous!, name);
      if (conflict) {
        this._setNameStatus(this._t('nameNotRenamed', { previous: previous!, name, conflict }));
        return;
      }
    }
    const next = this.getNames().filter((n) => !same(n.name, previous ?? name) && !same(n.name, name));
    next.push({ name, refersTo, sheet: scope.name });
    const applied = this._changeNamesByUser(
      next,
      () => {
        if (previous !== undefined) this._formulaEngine.removeName(previous);
        // Formulas that use the name keep working under its new one, its own definition included (a recursive LAMBDA)
        const definition = renamed ? this._renameNameEverywhere(previous!, name, refersTo) : refersTo;
        this._formulaEngine.defineName(name, definition, scope.name);
      },
      renamed ? { from: previous!, to: name } : undefined
    );
    this._setNameStatus(
      this._t(!applied ? 'changeNotApplied' : previous === undefined ? 'nameAdded' : 'nameChanged', { name })
    );
  }

  private _handleNameRemove(e: CustomEvent<NameRemoveDetail>): void {
    const { name } = e.detail;
    const next = this.getNames().filter((n) => foldCase(n.name) !== foldCase(name));
    const applied = this._changeNamesByUser(next, () => this._formulaEngine.removeName(name));
    this._setNameStatus(this._t(applied ? 'nameDeleted' : 'changeNotApplied', { name }));
  }

  private _handleNameGo(e: CustomEvent<NameGoDetail>): void {
    const { name } = e.detail;
    const target = this._formulaEngine.referenceOf(name, this._activeState.name);
    if (!target) {
      this._setNameStatus(this._t('nameNotCells', { name }));
      return;
    }
    this.closeNameManager(false);
    if (!this._goToRange(target, 'user')) this._modeAnnouncement = this._t('outsideSheet', { name });
  }

  /**
   * What stands in the way of renaming a name: a formula that uses it and
   * has a LET or LAMBDA variable of the old or the new name, or that calls it
   * when the new name is a function, so rewriting it would change what it means. Looks at every formula the rename would
   * rewrite: cells of all sheets, other names, conditional formats, and what
   * undo would write back. Undefined when the rename is safe.
   */
  private _renameConflict(oldName: string, newName: string, history = true): string | undefined {
    const functions = new Set(this._formulaEngine.functionNames());
    const captured = (formula: string) => renameIsCaptured(formula, oldName, newName, (fn) => functions.has(fn));
    for (const sheet of this._sheets) {
      const data = sheet.id === this._activeSheetId ? this._internalData : sheet.data;
      for (const [key, cell] of data) {
        if (captured(cell.rawValue)) return this._t('conflictFormula', { ref: `${sheet.name}!${coordToRef(parseKey(key))}` });
      }
    }
    const other = this._formulaEngine.getNames().find((n) => captured(n.formula));
    if (other) return this._t('conflictName', { name: other.name });
    let stored: string | undefined;
    // Visits without changing anything
    this._rewriteStoredFormulas((formula) => {
      if (stored === undefined && captured(formula)) stored = formula;
      return formula;
    }, { history });
    return stored === undefined ? undefined : this._t('conflictStored', { formula: stored });
  }

  /**
   * Rewrite a renamed name in the formulas of every sheet, in the other
   * names, and in what undo would write back. Returns `definition` (the
   * name's own formula) rewritten the same way.
   */
  private _renameNameEverywhere(oldName: string, newName: string, definition: string): string {
    const functions = new Set(this._formulaEngine.functionNames());
    const rewrite = (formula: string) => renameNameInFormula(formula, oldName, newName, (fn) => functions.has(fn));
    for (const sheet of this._sheets) {
      const data = sheet.id === this._activeSheetId ? this._internalData : sheet.data;
      for (const cell of data.values()) {
        if (cell.rawValue.startsWith('=')) cell.rawValue = rewrite(cell.rawValue);
      }
    }
    this._formulaEngine.mapNameFormulas(rewrite);
    this._rewriteStoredFormulas(rewrite);
    // Undo of a row or column change finds the names it moved by name
    const lower = foldCase(oldName);
    for (const batch of [...this._undoStack, ...this._redoStack]) {
      for (const moved of batch.structure?.names ?? []) {
        if (foldCase(moved.name) === lower) moved.name = newName;
      }
    }
    return rewrite(definition.startsWith('=') ? definition : '=' + definition);
  }

  /** Enter in the Name Box: go to the cells typed, or name the selection. */
  private _handleNameBoxCommit(e: CustomEvent<NameBoxCommitDetail>): void {
    this._syncPendingData();
    const bar = e.currentTarget as Y11nFormulaBar;
    const value = e.detail.value;
    const target = this._formulaEngine.referenceOf(value, this._activeState.name);
    if (target) {
      if (!this._goToRange(target, 'user')) this._modeAnnouncement = this._t('outsideSheet', { name: value });
      bar.resetNameBox();
      return;
    }
    const names = this.getNames();
    const existing = names.find((n) => foldCase(n.name) === foldCase(value));
    if (existing) {
      this._modeAnnouncement = this._t('nameRefersTo', { name: existing.name, refersTo: existing.refersTo });
      bar.resetNameBox();
      return;
    }
    if (!isValidName(value)) {
      this._modeAnnouncement = this._t('notReferenceOrName', { name: value });
      bar.resetNameBox();
      return;
    }
    const sheet = this._activeState.name;
    const refersTo = this._selectionReference();
    const defined = this._changeNamesByUser([...names, { name: value, refersTo, sheet }], () =>
      this._formulaEngine.defineName(value, refersTo, sheet)
    );
    bar.resetNameBox();
    if (!defined) return;
    this._modeAnnouncement = this._t('namedSelection', { ref: refersTo.slice(1), name: value });
    this.updateComplete.then(() => this._focusActiveCell());
  }

  // ─── Sheet Internals ────────────────────────────────

  /** The sheet being shown. */
  private get _activeState(): SheetState {
    return this._sheets.find((s) => s.id === this._activeSheetId)!;
  }

  private _findSheet(name: string): SheetState | undefined {
    const lower = foldCase(name);
    return this._sheets.find((s) => foldCase(s.name) === lower);
  }

  private _requireSheet(name: string, method: string): SheetState {
    const state = this._findSheet(name);
    if (!state) throw new RangeError(`${method}: there is no sheet named "${name}"`);
    return state;
  }

  /** Cells for a sheet that is not being shown: copies, with literal values displayed and formulas left to the engine. */
  private _prepareSheetData(data: GridData | undefined): GridData {
    return prepareCells(this._formulaEngine, data);
  }

  /** Keep the view of the sheet being shown, before another one replaces it. */
  private _stashSheet(state: SheetState): void {
    state.data = this._internalData;
    state.rows = this.rows;
    state.cols = this.cols;
    state.frozenRows = this.frozenRows;
    state.frozenCols = this.frozenCols;
    state.colWidths = this._colWidths;
    state.filter = this._filter;
    state.cfRules = this._cfRules;
    state.selection = this._snapshotSelection();
    state.scrollTop = this._scrollTop;
    state.scrollLeft = this._scrollLeft;
  }

  private _loadSheet(state: SheetState): void {
    this._internalData = state.data;
    this.rows = state.rows;
    this.cols = state.cols;
    this.frozenRows = state.frozenRows;
    this.frozenCols = state.frozenCols;
    this._colWidths = state.colWidths;
    this._colWidthsRevision++;
    this._resizePreview = null;
    this._filter = state.filter;
    this._filterRevision++;
    this._formulaEngine.setActiveSheet(state.name);
    this._syncEngineSize();
    this._setConditionalRules(state.cfRules);
    this._contentChanged();
    this._selection.setBounds(this.rows, this.cols);
    this._selection.setSelection(state.selection.anchor, state.selection.head, state.selection.active);
    this._fillPreview = null;
    this._summaryCache = null;
    // Work that is waiting on the clipboard must not land on another sheet
    this._structureRevision++;
    this._mutationCount++;
    this._scrollTop = state.scrollTop;
    this._scrollLeft = state.scrollLeft;
  }

  private _activateSheet(state: SheetState, source: SheetChangeDetail['source']): boolean {
    if (state.id === this._activeSheetId) return true;
    if (this._pasteInProgress) return false;
    this._syncPendingData();
    if (this._isEditing) {
      if (source === 'user' && this._editValue.startsWith('=')) {
        // A formula stays open while another sheet is shown, so a reference can be picked on it.
        // A reference already being picked stays replaceable: the next pick takes its place.
        this._switchSheetView(state, source);
        const edited = this._sheets.find((s) => s.id === this._editSheetId);
        const cell = this._editingCellKey ? coordToRef(parseKey(this._editingCellKey)) : '';
        this._modeAnnouncement =
          state.id === this._editSheetId || !edited
            ? this._t('sheetStillEditing', { name: state.name, ref: cell })
            : this._t('sheetPickReference', { name: state.name, ref: `${edited.name}!${cell}` });
        return true;
      }
      this._exitRefMode();
      this._commitEdit();
      // Committing shows the edited cell's sheet again, which may be this one
      if (state.id === this._activeSheetId) return true;
    }
    this._closeFilterMenu(false);
    this._closePasteSpecial(false);
    this.closeConditionalFormatManager(false);
    this._closeObjectDialog('held');
    this.closeCellValues(false);
    this._switchSheetView(state, source);
    if (source !== 'programmatic') {
      this._modeAnnouncement = this._t(state.protection !== null ? 'sheetShownProtected' : 'sheetShown', {
        name: state.name,
        position: this._sheets.indexOf(state) + 1,
        total: this._sheets.length,
      });
      const more = this._extensions.sheetShown();
      if (more) this._modeAnnouncement += `. ${more}`;
    }
    return true;
  }

  /** Swap the view to another sheet: store this sheet's view, load the other's, tell listeners. */
  private _switchSheetView(state: SheetState, source: SheetChangeDetail['source']): void {
    const hadFocus = this._gridHasFocus();
    const previous = this._activeState;
    // A size set just before must reach the engine while this sheet is still the active one
    if (this._syncEngineSize()) this._recalcAll();
    this._stashSheet(previous);
    this._activeSheetId = state.id;
    this._loadSheet(state);
    // Text typed into the formula bar or the Name Box was for the sheet that was shown
    const bar = this.shadowRoot?.querySelector<Y11nFormulaBar>('y11n-formula-bar');
    bar?.resetDraft();
    bar?.resetNameBox();
    this.dispatchEvent(
      new CustomEvent<SheetChangeDetail>('sheet-change', {
        detail: { sheet: state.name, previous: previous.name, source },
        bubbles: true,
        composed: true,
      })
    );
    this._dispatchSelectionChange();
    this.requestUpdate();
    this.updateComplete.then(() => {
      if (this._activeSheetId !== state.id) return;
      const grid = this._grid;
      if (grid) {
        grid.scrollTop = state.scrollTop;
        grid.scrollLeft = state.scrollLeft;
      }
      if (hadFocus && !this._isEditing) this._focusActiveCell();
    });
  }

  /** Show the sheet a recorded change belongs to. False when that sheet no longer exists. */
  private _showSheetOf(batch: CommandBatch, source: 'undo' | 'redo'): boolean {
    if (batch.sheetId === undefined || batch.sheetId === this._activeSheetId) return true;
    const state = this._sheets.find((s) => s.id === batch.sheetId);
    return !!state && this._activateSheet(state, source);
  }

  private _stepSheet(delta: number): void {
    const count = this._sheets.length;
    const index = this._sheets.indexOf(this._activeState);
    const next = this._sheets[(index + delta + count) % count];
    if (this._activateSheet(next, 'user')) {
      this.updateComplete.then(() => {
        if (!this._isEditing) this._focusActiveCell();
      });
    }
  }

  /** Adding, removing or renaming sheets ends an edit first (and shows its sheet again). */
  private _endEditForSheetChange(): void {
    if (!this._isEditing) return;
    this._exitRefMode();
    this._commitEdit();
  }

  private _dropHistoryOf(sheetId: number): void {
    this._undoStack = this._undoStack.filter((b) => b.sheetId !== sheetId);
    this._redoStack = this._redoStack.filter((b) => b.sheetId !== sheetId);
    this.requestUpdate();
  }

  /** A sheet's data generation (see `_generations`). */
  private _generationOf(sheetId: number): number {
    return this._generations.get(sheetId) ?? 0;
  }

  /** Bump a sheet's data generation, or every sheet's. */
  private _bumpGeneration(sheetId?: number): void {
    for (const id of sheetId === undefined ? this._sheets.map((s) => s.id) : [sheetId]) {
      this._generations.set(id, this._generationOf(id) + 1);
    }
    this._dataGeneration++;
  }

  // ─── Per-sheet state ────────────────────────────────
  // A sheet's size, frozen panes, widths, filter and rules: the component's
  // own fields for the sheet being shown, the `SheetState` for the others.

  private _isShown(state: SheetState): boolean {
    return state.id === this._activeSheetId;
  }

  private _sheetRows(state: SheetState): number {
    return this._isShown(state) ? this.rows : state.rows;
  }

  private _sheetCols(state: SheetState): number {
    return this._isShown(state) ? this.cols : state.cols;
  }

  private _setSheetSize(state: SheetState, rows: number, cols: number): void {
    if (this._isShown(state)) {
      this.rows = rows;
      this.cols = cols;
    } else {
      state.rows = rows;
      state.cols = cols;
    }
  }

  /** Effective frozen counts (clamped so one row and column scroll). */
  private _sheetFrozen(state: SheetState): { rows: number; cols: number } {
    if (this._isShown(state)) return { rows: this._frozenRowCount, cols: this._frozenColCount };
    return {
      rows: Math.max(0, Math.min(state.frozenRows, state.rows - 1)),
      cols: Math.max(0, Math.min(state.frozenCols, state.cols - 1)),
    };
  }

  private _setSheetFrozen(state: SheetState, rows: number, cols: number): void {
    if (this._isShown(state)) {
      this.frozenRows = rows;
      this.frozenCols = cols;
    } else {
      state.frozenRows = rows;
      state.frozenCols = cols;
    }
  }

  private _sheetWidths(state: SheetState): Map<number, number> {
    return this._isShown(state) ? this._colWidths : state.colWidths;
  }

  private _setSheetWidths(state: SheetState, widths: Map<number, number>): void {
    if (this._isShown(state)) {
      this._colWidths = widths;
      this._colWidthsRevision++;
    } else {
      state.colWidths = widths;
    }
  }

  private _sheetFilter(state: SheetState): FilterState | null {
    return this._isShown(state) ? this._filter : state.filter;
  }

  private _setSheetFilter(state: SheetState, filter: FilterState | null): void {
    if (this._isShown(state)) {
      this._filter = filter;
      this._filterRevision++;
    } else {
      state.filter = filter;
    }
  }

  private _sheetRules(state: SheetState): readonly ConditionalFormatRule[] {
    return this._isShown(state) ? this._cfRules : state.cfRules;
  }

  private _setSheetRules(state: SheetState, rules: readonly ConditionalFormatRule[]): void {
    if (this._isShown(state)) this._setConditionalRules(rules);
    else state.cfRules = rules;
  }

  private _sheetSelection(state: SheetState): SelectionSnapshot {
    return this._isShown(state) ? this._snapshotSelection() : state.selection;
  }

  private _addSheet(name: string, options: AddSheetOptions, source: 'user' | 'programmatic' | 'remote'): string {
    const rows = Math.max(1, Math.round(options.rows ?? this.rows));
    const cols = Math.max(1, Math.round(options.cols ?? this.cols));
    const uid = options.id ?? randomUuid();
    const state = newSheetState(this._nextSheetId++, uid, name, this._prepareSheetData(options.data), rows, cols);
    state.local = !!options.local;
    if (options.meta) state.meta = JSON.parse(JSON.stringify(options.meta)) as Record<string, unknown>;
    const index = Math.max(0, Math.min(Math.trunc(options.index ?? this._sheets.length), this._sheets.length));
    const sheets = [...this._sheets];
    sheets.splice(index, 0, state);
    this._sheets = sheets;
    this._formulaEngine.addSheet(name, state.data, rows, cols);
    this._formulaEngine.moveSheet(name, index);
    // Formulas that already named this sheet now resolve
    this._recalcAll();
    if (source !== 'remote') {
      const op: AddSheetOperation = { type: 'addSheet', sheet: uid, name, index, rows, cols };
      if (state.local) op.local = true;
      if (state.meta) op.meta = JSON.parse(JSON.stringify(state.meta)) as Record<string, unknown>;
      const cells = state.local ? {} : this._workbookSheet(state, false).cells;
      if (Object.keys(cells).length > 0) op.cells = cells;
      this._emit([op], source);
    }
    this._dispatchSheetsChange('add', name, source);
    if (options.activate) this._activateSheet(state, source);
    this.requestUpdate();
    return name;
  }

  private _removeSheet(state: SheetState, source: 'user' | 'programmatic' | 'remote', author?: string): boolean {
    if (this._sheets.length === 1) return false;
    if (source === 'remote') {
      // An edit elsewhere stays open; one on this sheet has nowhere to go
      if (this._isEditing && this._editSheetId === state.id) {
        this._cancelEditByRemote(this._tc('sheetDeleted', { who: this._who(author), sheet: state.name }));
      }
    } else {
      if (this._pasteInProgress) return false;
      this._syncPendingData();
      this._endEditForSheetChange();
    }
    const index = this._sheets.indexOf(state);
    if (state.id === this._activeSheetId) {
      const next = this._sheets[index + 1] ?? this._sheets[index - 1];
      if (source === 'remote') {
        this._closeFilterMenu(false);
        this._closePasteSpecial(false);
        this.closeConditionalFormatManager(false);
        this._closeObjectDialog('held');
        this.closeCellValues(false);
        this._switchSheetView(next, 'remote');
        this._announceRemote(this._tc('shownSheetDeleted', { who: this._who(author), sheet: state.name, next: next.name }));
      } else if (!this._activateSheet(next, source)) return false;
    }
    const namesBefore = JSON.stringify(this.getNames());
    this._sheets = this._sheets.filter((s) => s !== state);
    this._formulaEngine.removeSheet(state.name);
    this._dropHistoryOf(state.id);
    this._recalcAll();
    this._emit([{ type: 'removeSheet', sheet: state.uid }], source);
    this._dispatchSheetsChange('remove', state.name, source);
    // Names that were based on the sheet no longer have one
    if (JSON.stringify(this.getNames()) !== namesBefore) this._dispatchNamesChange(source);
    this.requestUpdate();
    return true;
  }

  private _renameSheet(state: SheetState, newName: string, source: 'user' | 'programmatic' | 'remote'): void {
    const oldName = state.name;
    if (oldName === newName) return;
    this._syncPendingData();
    // A co-editor's rename leaves an open edit alone (its text is not rewritten)
    if (this._isEditing && source !== 'remote') {
      this._exitRefMode();
      this._commitEdit();
    }
    const namesBefore = JSON.stringify(this.getNames());
    // Rewrites the formulas of every sheet, and the defined names
    this._formulaEngine.renameSheet(oldName, newName);
    state.name = newName;

    this._rewriteStoredFormulas((formula) => renameSheetInFormula(formula, oldName, newName));
    for (const batch of [...this._undoStack, ...this._redoStack]) {
      for (const moved of batch.structure?.names ?? []) {
        if (moved.sheet === oldName) moved.sheet = newName;
      }
    }
    this._recalcAll();
    this._emit([{ type: 'renameSheet', sheet: state.uid, name: newName }], source);
    this._dispatchSheetsChange('rename', newName, source, oldName);
    // Names based on the sheet, or referring to it, changed with it
    if (JSON.stringify(this.getNames()) !== namesBefore) this._dispatchNamesChange(source);
    this.requestUpdate();
  }

  /** Every batch undo or redo may apply, those waiting for the server included. */
  private _recordedBatches(): CommandBatch[] {
    const waiting = [this._proposal?.intent, ...this._intents].flatMap((i) => (i?.kind === 'command' && i.run.batch ? [i.run.batch] : []));
    return [...this._undoStack, ...this._redoStack, ...waiting];
  }

  /**
   * Apply a rewrite to the formulas kept outside the cells: what undo and
   * redo would write back (unless `history` is false), and the
   * conditional-format rules and objects of every sheet. The rewrite gets
   * the cell a formula is in, when it is in one. `by` is the table operation
   * it is made for, which recorded table operations follow.
   */
  private _rewriteStoredFormulas(
    rewrite: (formula: string, at: FormulaCell | null) => string,
    { history = true, by }: { history?: boolean | readonly CommandBatch[]; by?: TableOperation } = {}
  ): void {
    const cellAt = (sheet: string, id: string): FormulaCell => ({ sheet, ...parseKey(id) });
    const rewriteCell = (cell: CellData | undefined, at: FormulaCell) => {
      if (cell) cell.rawValue = rewrite(cell.rawValue, at);
    };
    // Undo knows a sheet's rules by identity, and one array can be in several
    // batches: every array is rewritten once, and everything pointing at it follows
    const rewritten = new Map<readonly ConditionalFormatRule[], readonly ConditionalFormatRule[]>();
    const rewriteRules = (rules: readonly ConditionalFormatRule[], sheet: string) => {
      let next = rewritten.get(rules);
      if (!next) {
        const each = rules.map((rule) => mapRuleFormulas([rule], (f) => rewrite(f, { sheet, ...rule.range.start }))[0]);
        next = each.some((rule, i) => rule !== rules[i]) ? each : rules;
        rewritten.set(rules, next);
      }
      return next;
    };
    const rewriteObjects = (objects: SheetObjects, sheet: string) => mapSheetObjectFormulas(objects, (f, at) => rewrite(f, { sheet, ...at }));
    const nameOf = (id: number | undefined) => this._sheets.find((s) => s.id === id)?.name ?? '';
    const only = typeof history === 'object';
    for (const batch of only ? history : history ? this._recordedBatches() : []) {
      const own = nameOf(batch.sheetId);
      for (const delta of batch.deltas) {
        const at = cellAt(own, delta.id);
        delta.before = rewrite(delta.before, at);
        delta.after = rewrite(delta.after, at);
      }
      for (const cell of [...(batch.structure?.cells ?? []), ...(batch.sort?.cells ?? [])]) {
        rewriteCell(cell.before, cellAt(own, cell.id));
        rewriteCell(cell.after, cellAt(own, cell.id));
      }
      for (const other of batch.structure?.others ?? []) {
        const at = cellAt(nameOf(other.sheetId), other.id);
        other.before = rewrite(other.before, at);
        other.after = rewrite(other.after, at);
      }
      for (const moved of batch.structure?.names ?? []) {
        moved.before = rewrite(moved.before, null);
        moved.after = rewrite(moved.after, null);
      }
      for (const rules of batch.structure?.otherRules ?? []) {
        rules.before = rewriteRules(rules.before, nameOf(rules.sheetId));
        rules.after = rewriteRules(rules.after, nameOf(rules.sheetId));
      }
      for (const objects of batch.structure?.objects ?? []) {
        objects.before = rewriteObjects(objects.before, nameOf(objects.sheetId));
        objects.after = rewriteObjects(objects.after, nameOf(objects.sheetId));
      }
      if (batch.conditional) {
        batch.conditional = {
          before: rewriteRules(batch.conditional.before, own),
          after: rewriteRules(batch.conditional.after, own),
        };
      }
      if (batch.commands) batch.commands = rewriteBatch(batch.commands, rewrite, this._sheetNames, by);
    }
    if (only) return;
    for (const sheet of this._sheets) {
      const rules = rewriteRules(this._sheetRules(sheet), sheet.name);
      if (rules !== this._sheetRules(sheet)) this._setSheetRules(sheet, rules);
      this._setSheetObjects(sheet, rewriteObjects(sheet.objects, sheet.name), null);
    }
  }

  private _moveSheet(state: SheetState, index: number, source: 'user' | 'programmatic' | 'remote'): void {
    const from = this._sheets.indexOf(state);
    const to = Math.max(0, Math.min(Math.trunc(index) || 0, this._sheets.length - 1));
    if (from === to) return;
    const sheets = this._sheets.filter((s) => s !== state);
    sheets.splice(to, 0, state);
    this._sheets = sheets;
    this._formulaEngine.moveSheet(state.name, to);
    this._emit([{ type: 'moveSheet', sheet: state.uid, index: to }], source);
    this._dispatchSheetsChange('move', state.name, source);
    this.requestUpdate();
  }

  private _dispatchSheetsChange(
    kind: SheetsChangeDetail['kind'],
    sheet: string,
    source: SheetsChangeDetail['source'],
    previous?: string
  ): void {
    const detail: SheetsChangeDetail = { sheets: this.sheets, kind, sheet, source };
    if (previous !== undefined) detail.previous = previous;
    this.dispatchEvent(new CustomEvent<SheetsChangeDetail>('sheets-change', { detail, bubbles: true, composed: true }));
  }

  /**
   * Ask `before-sheets-change` listeners whether a user may change the
   * sheets as described. Returns false when cancelled.
   */
  private _confirmSheetsChange(detail: SheetsChangeDetail): boolean {
    const event = new CustomEvent<SheetsChangeDetail>('before-sheets-change', {
      detail,
      bubbles: true,
      composed: true,
      cancelable: true,
    });
    return this.dispatchEvent(event);
  }

  /**
   * After the defined names changed: recalculate, and tell listeners. With
   * the names as they were (`before`), emits what changed: a rename (formulas
   * that use the name follow it) and the names defined or removed.
   */
  private _namesChanged(
    source: NamesChangeDetail['source'],
    before?: WorkbookName[],
    rename?: { from: string; to: string }
  ): void {
    this._recalcAll();
    if (before && source !== 'remote') this._emit(this._nameOps(before, this._workbookNames(), rename), source);
    this._dispatchNamesChange(source);
    this.requestUpdate();
  }

  /** The operations that turn the names `before` into `after`: the rename first, if there is one. */
  private _nameOps(before: WorkbookName[], after: WorkbookName[], rename?: { from: string; to: string }): Operation[] {
    const ops: Operation[] = [];
    let expected = before;
    if (rename) {
      ops.push({ type: 'renameName', name: rename.from, newName: rename.to });
      const workbook: Workbook = {
        format: 'y11n-workbook',
        version: 1,
        sheets: this._sheets.map((s) => ({ id: s.uid, name: s.name, rows: 1, cols: 1, cells: {} })),
        names: before,
      };
      const tx: Transaction = { id: 'local:0', ops: [...ops], sequenced: true, source: 'user', applied: true };
      expected = applyOperations(workbook, tx, { functions: this._formulaEngine.functionNames() }).names ?? [];
    }
    ops.push(...diffNames(expected, after));
    return ops;
  }

  private _dispatchNamesChange(source: NamesChangeDetail['source']): void {
    this.dispatchEvent(
      new CustomEvent<NamesChangeDetail>('names-change', {
        detail: { names: this.getNames(), source },
        bubbles: true,
        composed: true,
      })
    );
  }

  /**
   * Add to a structure batch what a row/column change on this sheet does
   * elsewhere: formulas on other sheets that refer to it, and defined names.
   */
  private _addCrossSheetStructure(structure: StructureBatch, state: SheetState): void {
    const { change } = structure;
    const changedSheet = state.name;
    const others: NonNullable<StructureBatch['others']> = [];
    for (const sheet of this._sheets) {
      if (sheet === state) continue;
      for (const [id, cell] of this._sheetCells(sheet)) {
        // Only a sheet-qualified reference can point here
        if (!cell.rawValue.startsWith('=') || !cell.rawValue.includes('!')) continue;
        const after = adjustFormulaForStructureChange(cell.rawValue, change, { formulaSheet: sheet.name, changedSheet });
        if (after !== cell.rawValue) others.push({ sheetId: sheet.id, id, before: cell.rawValue, after });
      }
    }
    if (others.length > 0) structure.others = others;

    const otherRules: NonNullable<StructureBatch['otherRules']> = [];
    for (const sheet of this._sheets) {
      if (sheet === state) continue;
      const rules = this._sheetRules(sheet);
      const after = mapRuleFormulas(rules, (formula) =>
        adjustFormulaForStructureChange(formula, change, { formulaSheet: sheet.name, changedSheet })
      );
      if (after !== rules) otherRules.push({ sheetId: sheet.id, before: rules, after });
    }
    if (otherRules.length > 0) structure.otherRules = otherRules;

    const objects: NonNullable<StructureBatch['objects']> = [];
    for (const sheet of this._sheets) {
      const before = sheet.objects;
      const after =
        sheet === state
          ? adjustSheetObjects(before, change, changedSheet)
          : mapSheetObjectFormulas(before, (f) => adjustFormulaForStructureChange(f, change, { formulaSheet: sheet.name, changedSheet }));
      if (after !== before) objects.push({ sheetId: sheet.id, before, after });
    }
    if (objects.length > 0) structure.objects = objects;

    const names: NonNullable<StructureBatch['names']> = [];
    for (const n of this._formulaEngine.getNames()) {
      const after = adjustFormulaForStructureChange(n.formula, change, { formulaSheet: n.sheet, changedSheet });
      if (after !== n.formula) names.push({ name: n.name, sheet: n.sheet, before: n.formula, after });
    }
    if (names.length > 0) structure.names = names;
  }

  // ─── Tables, pivots, charts and sparklines ──────────
  // What a feature does goes through a command (`objects/command.ts`), which
  // is made of operations; `_runOperations()` applies those as a co-editor's
  // are applied. The features themselves are extensions (`grid/extensions/`).

  /** The workbook as commands and extensions read it. */
  private readonly _view: WorkbookView = createWorkbookView(
    ((grid: Y11nSpreadsheet) => ({
      get sheets() {
        return grid._sheets;
      },
      get engine() {
        return grid._formulaEngine;
      },
      rows: (s: SheetState) => grid._sheetRows(s),
      cols: (s: SheetState) => grid._sheetCols(s),
      cells: (s: SheetState) => grid._sheetCells(s),
      widths: (s: SheetState) => grid._sheetWidths(s),
      frozen: (s: SheetState) => grid._sheetFrozen(s),
      rules: (s: SheetState) => grid._sheetRules(s),
      filterRange: (s: SheetState) => grid._sheetFilter(s)?.range ?? null,
    }))(this)
  );

  private readonly _sheetNames = { sheetName: (id: string) => this._sheets.find((s) => s.uid === id)?.name };

  /** Events held back while a command's operations are applied: listeners see the command done, never half of it. */
  private _heldEvents: Event[] | null = null;

  /** While a command waits for the server: the fields written here since it was sent */
  private _writtenSince: Set<string> | null = null;

  dispatchEvent(event: Event): boolean {
    if (this._heldEvents) {
      this._heldEvents.push(event);
      return true;
    }
    return super.dispatchEvent(event);
  }

  /** The features on the grid. Each reaches it only through `ObjectsHost`. */
  private readonly _tables = new TablesExtension(this._createHost());
  private readonly _pivots = new PivotsExtension(this._createHost());
  private readonly _charts = new ChartsExtension(this._createHost(), () => this.renderRoot);
  private readonly _extensions = combineExtensions([this._tables, this._pivots, this._charts]);

  /** The active cell and the one before it, for what is said on entering and leaving a table */
  private _spoken: { at: string; cell: CellCoord; from: CellCoord | null } = { at: '', cell: { row: 0, col: 0 }, from: null };

  /** The dialog or menu of a feature that is open */
  @state() private _objectDialog: HostDialog | null = null;
  private _objectDialogCleanup: (() => void) | null = null;

  private _createHost(): ObjectsHost {
    // eslint-disable-next-line @typescript-eslint/no-this-alias
    const grid = this;
    const stateOf = (id: string) => grid._sheets.find((s) => s.uid === id);
    return {
      get view() {
        return grid._view;
      },
      get l10n() {
        return grid._l10n;
      },
      get readOnly() {
        return grid.readOnly;
      },
      get locked() {
        return grid.readOnly || grid._activeState.protection !== null;
      },
      get autoExpand() {
        return grid.autoExpandTables;
      },
      get computed() {
        return grid._formulaEngine;
      },
      get selection() {
        return { sheet: grid._activeState.uid, range: grid._selection.range, active: grid._selection.activeCell };
      },
      newId: randomUuid,
      // Renaming a table leaves the undo history as it is
      renameConflict: (from, to) => grid._renameConflict(from, to, false),
      text: ({ row, col }) => grid._getCellDisplay(row, col),
      columns: (table) => grid._formulaEngine.findTable(table.name)?.columns ?? [],
      get viewport() {
        return grid._viewport;
      },
      chartCells: ({ name }) => engineChartCells(grid._formulaEngine, name, (on) => grid._hiddenRowsOf(on), grid._loc),
      evaluate: (formula, { row, col }) => grid._formulaEngine.evaluate(formula, cellKey(row, col)).displayValue,
      // Before the first layout nothing is scrolled away yet
      isRowInView: (row) => !grid._grid?.clientHeight || grid._isCellInView(row, grid._selection.activeCell.col),
      run: (command, { source = 'user', announce, vetted, done } = {}) => grid._runCommand({ command, source, announce, vetted, done }),
      allowed: (name, detail) => grid.dispatchEvent(new CustomEvent(name, { detail, bubbles: true, composed: true, cancelable: true })),
      refuse() {
        if (grid.readOnly) grid._modeAnnouncement = grid._t('readOnly');
        return grid.readOnly || grid._refuseOnProtectedSheet('cannotChangeObjects');
      },
      insertCells: (axis, index, count, done) => grid._readyForCommand() && grid._changeStructure({ axis, kind: 'insert', index, count }, 'user', done),
      addSheet: ({ name, rows, cols }, source, done) => grid._addSheetFor({ name: freeSheetName(name, grid.sheets), rows, cols }, source, done),
      setFilter(range) {
        if (grid._pasteInProgress || grid._refuseFilter()) return false;
        return grid._announceFilterCommit(
          grid._commitFilter(range && grid._evaluateFilter(range, new Map()), 'user'),
          range ? grid._t('filterAdded', { range: `${coordToRef(range.start)}:${coordToRef(range.end)}` }) : grid._t('filterRemoved')
        );
      },
      select(sheet, range, active) {
        const state = stateOf(sheet);
        if (!state || !grid._activateSheet(state, 'user')) return;
        grid._selection.setSelection(range.start, range.end, active ?? null);
        grid._dispatchSelectionChange();
        grid._ensureCellVisible(range.start.row, range.start.col);
        grid.requestUpdate();
      },
      focusCells: () => grid._focusCellUnlessOutside(),
      history: (step) => void grid[step](),
      announce(text) {
        grid._modeAnnouncement = text;
      },
      openDialog: (dialog) => grid._openObjectDialog(dialog),
      closeDialog: (focus = true) => grid._closeObjectDialog(focus),
      requestUpdate: () => grid.requestUpdate(),
    };
  }

  private _hiddenRowsOf(sheet: string): ReadonlySet<number> | undefined {
    const state = this._findSheet(sheet);
    return state && this._sheetFilter(state)?.hidden;
  }

  /** Where cells are and what of them is in view, for what is drawn over them. */
  private readonly _viewport: HostViewport = this._createViewport();

  private _createViewport(): HostViewport {
    // eslint-disable-next-line @typescript-eslint/no-this-alias
    const grid = this;
    /** What small steps of the wheel add up to before they are a row */
    let rest = 0;
    return {
      get revision() {
        return grid._contentRevision + grid._filterRevision;
      },
      get width() {
        return grid._grid?.clientWidth ?? 0;
      },
      get height() {
        return grid._grid?.clientHeight ?? 0;
      },
      get scrollLeft() {
        return grid._scrollLeft;
      },
      get scrollTop() {
        return grid._scrollTop;
      },
      get headers() {
        return { width: Y11nSpreadsheet.ROW_HEADER_WIDTH, height: grid._cellSize.height };
      },
      get frozen() {
        return { width: grid._frozenWidth, height: grid._frozenHeight, rows: grid._frozenRowCount, cols: grid._frozenColCount };
      },
      get rowHeight() {
        return grid._cellSize.height;
      },
      left: (col) => grid._colLeft(col),
      top: (row) => grid._rowTop(row),
      colAt: (x) => grid._colAt(x),
      rowAt(y) {
        const visible = grid._visibleRowList();
        const count = visible ? visible.length : grid.rows;
        const index = Math.max(0, Math.min(count - 1, Math.floor(y / grid._cellSize.height)));
        return visible ? (visible[index] ?? 0) : index;
      },
      get focused() {
        return grid._isEditing || grid._gridHasFocus();
      },
      scrollBy(x, y) {
        const el = grid._grid;
        if (!el) return false;
        const { scrollTop, scrollLeft } = el;
        const { height } = grid._cellSize;
        rest = Math.sign(y) === -Math.sign(rest) ? y : rest + y;
        const rows = Math.trunc(rest / height);
        rest -= rows * height;
        const end = scrollTop + el.clientHeight >= el.scrollHeight - 1;
        if (x) el.scrollLeft += x;
        if (rows) el.scrollTop += rows * height;
        return el.scrollTop !== scrollTop || el.scrollLeft !== scrollLeft || (y > 0 && !end) || (y < 0 && scrollTop > 0);
      },
    };
  }

  /** Run a user's commands in turn, each once the one before it is made. */
  private _runSteps([step, ...rest]: Step[], vetted = false): void {
    if (!step) return;
    const next = () => this._runSteps(rest, vetted);
    if (!this._runCommand({ ...step, source: 'user', vetted, done: next })) next();
  }

  /** Open a feature's dialog or menu in place of any other, once its element is loaded. */
  private async _openObjectDialog(dialog: HostDialog): Promise<boolean> {
    this._syncPendingData();
    if (this._isEditing) this._commitEdit();
    this._closeFilterMenu(false);
    this._closePasteSpecial(false);
    this.closeConditionalFormatManager(false);
    this.closeNameManager(false);
    this.closeCellValues(false);
    this._closeObjectDialog(false);
    const opener = this._focusedOutside();
    const waiting = setTimeout(() => (this._modeAnnouncement = this._t('dialogLoading')), 500);
    try {
      await dialog.load();
    } catch {
      this._modeAnnouncement = this._t('dialogFailed');
      return false;
    } finally {
      clearTimeout(waiting);
    }
    if (!this.isConnected) return false;
    this._dialogOpener = opener;
    this._objectDialog = dialog;
    const find = () => this.renderRoot.querySelector<LitElement & { focusInitial(): void }>(dialog.selector);
    const onPointerDown = (e: PointerEvent) => {
      const el = find();
      if (!el || !e.composedPath().includes(el)) this._closeObjectDialog(false);
    };
    document.addEventListener('pointerdown', onPointerDown);
    this._objectDialogCleanup = () => document.removeEventListener('pointerdown', onPointerDown);
    this._modeAnnouncement = '';
    await this.updateComplete;
    await find()?.updateComplete;
    find()?.focusInitial();
    return true;
  }

  /** Close it. The focus goes back to where it came from: always, never, or only when it is in the dialog, so it is not lost. */
  private _closeObjectDialog(focus: boolean | 'held'): void {
    this._objectDialogCleanup?.();
    this._objectDialogCleanup = null;
    if (!this._objectDialog) return;
    const held = this.shadowRoot?.activeElement?.matches(this._objectDialog.selector) ?? false;
    this._objectDialog = null;
    if (focus === true || (focus === 'held' && held)) this._returnFocus();
  }

  private _openMenu(label: string, entries: MenuEntry[]): boolean {
    if (entries.length === 0) return false;
    const { row, col } = this._selection.activeCell;
    const { top, left } = this._getFilterMenuStyle(col, row);
    void this._openObjectDialog({
      selector: 'y11n-menu',
      load: () => import('./components/y11n-menu.js'),
      render: () => html`<y11n-menu
        style=${inlineStyle({ top, left })}
        .label=${label}
        .items=${entries}
        @menu-select=${(e: CustomEvent<{ id: string }>) => {
          this._closeObjectDialog(true);
          entries.find((entry) => entry.id === e.detail.id)?.run();
        }}
        @dialog-close=${() => this._closeObjectDialog(true)}
      ></y11n-menu>`,
    });
    return true;
  }

  /** The commands of the table or pivot table a cell is in. False when it is in none: then the browser's own menu opens. */
  private _openCellMenu(cell: CellCoord): boolean {
    const menu = this._isEditing ? null : this._extensions.menu(cell);
    return menu !== null && this._openMenu(menu.label, menu.entries);
  }

  private _handleContextMenu(e: MouseEvent): void {
    // Shift with a right click always gives the browser's menu
    if (e.shiftKey && e.button === 2) return;
    const el = (e.target as HTMLElement).closest('[data-row]') as HTMLElement | null;
    if (this._objectDialog || (el && this._openCellMenu({ row: Number(el.dataset.row), col: Number(el.dataset.col) }))) e.preventDefault();
  }

  /**
   * Open the menu of what can be inserted (what Alt+Shift+N does): a table, a
   * pivot table, a chart, sparklines.
   */
  openInsertMenu(): boolean {
    return this._readyForCommand() && this._openMenu(this._t('insertMenu'), this._extensions.insert());
  }

  /** Replace a sheet's objects. With a `source`, fires the change event of each list that changed. */
  private _setSheetObjects(state: SheetState, objects: SheetObjects, source: ChangeSource | null): void {
    const before = state.objects;
    if (before === objects) return;
    state.objects = objects;
    if (before.tables !== objects.tables) this._formulaEngine.setTables(objects.tables, state.name);
    if (before.pivots !== objects.pivots) {
      setPivotFormats(this._formulaEngine, objects.pivots, state.name, [...before.pivots, ...objects.pivots]);
    }
    this.requestUpdate();
    if (!source) return;
    for (const list of OBJECT_KEYS) {
      if (before[list] === objects[list]) continue;
      const name = list === 'tables' ? 'table-change' : list === 'pivots' ? 'pivot-change' : 'chart-change';
      const detail: ObjectsChangeDetail = { list, sheet: state.name, source };
      this.dispatchEvent(new CustomEvent<ObjectsChangeDetail>(name, { detail, bubbles: true, composed: true }));
    }
  }

  /** The host replaced a sheet's data or size: objects that no longer fit are clipped or dropped. */
  private _fitObjects(state: SheetState): void {
    if (state.objects === NO_OBJECTS) return;
    this._setSheetObjects(state, fitSheetObjects(state.objects, this._sheetRows(state), this._sheetCols(state)), 'programmatic');
  }

  private _applyObjectOperation(state: SheetState, op: SetObjectOperation | RemoveObjectOperation, ctx: RemoteContext): void {
    const key: ObjectKey = op.list;
    const list: readonly SheetObject[] = state.objects[key];
    if (op.type === 'setObject' && objectKind(key).fit(op.object, this._sheetRows(state), this._sheetCols(state)) !== op.object) {
      return ctx.skip(op, `object "${op.object.id}" is outside the sheet`);
    }
    const next = op.type === 'setObject' ? withObject<SheetObject>(list, jsonClone(op.object)) : withoutObject(list, op.id);
    if (next !== list) this._setSheetObjects(state, withList(state.objects, key, next), ctx.source);
    else if (op.type === 'removeObject') ctx.skip(op, `there is no object "${op.id}"`);
  }

  private _applyTable(state: SheetState, op: TableOperation, ctx: RemoteContext): void {
    if (op.type === 'setTable' && this._sheets.some((s) => s !== state && findObject(s.objects.tables, op.table.id))) {
      return ctx.skip(op, `"${op.table.id}" is the id of a table on another sheet`);
    }
    const change = applyTableOperation(op, tableSheet(this._view.sheet(state.uid)!), (name) => this._view.isNameTaken(name));
    if (typeof change === 'string') return ctx.skip(op, change);
    // Formulas first: where they are in the table is where it was
    const by = formulaRewrite(op, state.name);
    if (by) this._rewriteTableUses(by, op, ctx.source);
    this._setSheetObjects(state, withList(state.objects, 'tables', change.tables), ctx.source);
    const written: string[] = [];
    if (change.header) {
      const { row, col, rawValue } = change.header;
      written.push(cellKey(row, col));
      this._applyRawValueByString(written[0], rawValue, state);
    }
    this._mutationCount++;
    if (by) this._recalcAll();
    else this._recalcAffectedOn(state, written);
    const filter = this._sheetFilter(state);
    if (change.filter && filter) {
      const { start, end } = change.filter;
      const criteria = new Map([...filter.criteria].filter(([col]) => col >= start.col && col <= end.col));
      const next: FilterState =
        criteria.size === filter.criteria.size
          ? { range: change.filter, criteria, hidden: new Set([...filter.hidden].filter((r) => r > start.row && r <= end.row)) }
          : this._evaluateFilter(change.filter, criteria, this._sheetCells(state), this._sheetRows(state));
      this._setSheetFilter(state, next);
      if (this._isShown(state)) this._dispatchFilterChange(this._filterDetail(next, ctx.source));
    }
    if (written.length > 0 && this._isShown(state)) {
      const updates = [{ id: written[0], value: change.header!.rawValue }];
      this._dispatchDataChange({ updates, source: ctx.source, operation: 'edit' });
    }
  }

  /** Rewrite the formulas that use a table, everywhere. */
  private _rewriteTableUses(by: FormulaRewrite, op: TableOperation, source: ChangeSource): void {
    // What was recorded before a change made here is reached again only once that is undone, and what was undone
    // only once it is redone: both are right as they are, also when another table has had the name
    const history = source === 'remote';
    const rewrite = (formula: string, at: FormulaCell | null) => (by.mentions(formula) ? by.rewrite(formula, at) : formula);
    for (const sheet of this._sheets) {
      for (const [key, cell] of this._sheetCells(sheet)) {
        if (cell.rawValue.startsWith('=')) cell.rawValue = rewrite(cell.rawValue, { sheet: sheet.name, ...parseKey(key) });
      }
    }
    const names = JSON.stringify(this.getNames());
    this._formulaEngine.mapNameFormulas((formula) => rewrite(formula, null));
    this._rewriteStoredFormulas(rewrite, { history, by: op });
    if (JSON.stringify(this.getNames()) !== names) this._dispatchNamesChange(source);
  }

  /**
   * Apply a command's operations: state and results first, then one
   * transaction (with `emit`), then the DOM events. `record` gets what undoes
   * them before anything is told. Remote transactions don't come this way.
   */
  private _runOperations(ops: Operation[], source: CommandSource, emit: boolean, record: (step: OperationsBatch) => void): void {
    const isLocal = (op: Operation) => 'sheet' in op && this._sheets.some((s) => s.uid === op.sheet && s.local);
    const removes = ops.some((op) => op.type === 'removeTable');
    // By comparison: a removal, which rewrites formulas beyond the table; names, whose undo by renaming back would
    // change formulas that were typed otherwise; and what is on a local sheet, since its operations don't go out
    const named = !removes && this._renamesFormulas(ops);
    const before = removes || named || ops.some((op) => isTableOperation(op) && isLocal(op)) ? this._comparableSnapshot() : null;
    let undo = removes ? [] : invertOperations(ops, this._view);
    const held: Event[] = [];
    this._heldEvents = held;
    try {
      const ctx: RemoteContext = { source, skip: () => {} };
      for (const op of ops) this._applyRemoteOp(op, ctx);
    } finally {
      this._heldEvents = null;
    }
    const after = before && this._comparableSnapshot();
    const effects = after ? diffWorkbooks(before, after) : [];
    let kept: Operation[] = [];
    if (named) {
      const undone = applyOperations(after!, { id: 'local:0', ops: undo, sequenced: true, source: 'undo', applied: true });
      kept = diffWorkbooks(undone, before!).filter((op) => !isTableOperation(op));
      undo = [...undo, ...kept];
    }
    // Of a field in several the last one counts: what the step leaves there. `kept` also has fields the step does
    // not change but its undo would, which are left as they were
    record({ next: removes ? diffWorkbooks(after!, before!) : undo, left: [...kept, ...ops, ...effects] });
    if (emit) {
      const shared = ops.filter((op) => !isLocal(op));
      this._emit(shared.length === ops.length ? shared : [...shared, ...effects.filter((op) => !isLocal(op))], source, undo.filter((op) => !isLocal(op)));
    }
    for (const event of held) this.dispatchEvent(event);
    this.requestUpdate();
  }

  /** Whether formulas use a name that operations give to a table or a column, or take from it. */
  private _renamesFormulas(ops: readonly Operation[]): boolean {
    const uses = usesNamesOf(ops, (id) => this._sheets.some((s) => findObject(s.objects.tables, id)));
    if (!uses) return false;
    for (const sheet of this._sheets) for (const cell of this._sheetCells(sheet).values()) if (uses(cell.rawValue)) return true;
    if (this._formulaEngine.getNames().some((n) => uses(n.formula))) return true;
    let found = false;
    // Visits rules and objects without changing anything
    this._rewriteStoredFormulas((formula) => ((found ||= uses(formula)), formula), { history: false });
    return found;
  }

  /** The workbook with local sheets' cells, to compare two states of it. */
  private _comparableSnapshot(): Workbook {
    const workbook = this._workbookSnapshot();
    return { ...workbook, sheets: this._sheets.map((s) => ({ ...this._workbookSheet(s, false), local: undefined })) };
  }

  /** What a command writes now, after the user's checks; null when it can't be made (which has been said). */
  private _planCommand(run: CommandRun): Operation[] | null {
    const ops = run.command.plan(this._view);
    const sheet = this._view.sheet(run.command.sheet);
    if (!ops || !sheet || run.source !== 'user') return ops;
    const deltas = run.vetted ? [] : writtenCells(ops, sheet);
    if (deltas.length === 0) return ops;
    const selection = this._snapshotSelection();
    const values = deltas.some((d) => d.before !== d.after);
    const vetted = this._vetUserBatch({ deltas, selectionBefore: selection, selectionAfter: selection, operation: values ? 'fill' : 'format' });
    if ((vetted?.deltas.length ?? 0) < deltas.length && !run.command.optionalCells) return null;
    const left = withVettedCells(ops, sheet, vetted?.deltas ?? []);
    return left.length > 0 ? left : null;
  }

  /**
   * Make a command: at once, or in collaborative mode, when it has a part
   * that must go through the server in turn, once the server confirms it.
   *
   * @returns Whether it was made or proposed
   */
  private _runCommand(run: CommandRun): boolean {
    this._syncPendingData();
    if (this._pasteInProgress) return false;
    const ops = run.command.plan(this._view);
    if (!ops) return false;
    const isLocal = (id: string) => this._sheets.some((s) => s.uid === id && s.local);
    if (this.collaborative && run.source !== 'programmatic' && needsServer(ops, isLocal)) {
      return this._propose({ kind: 'command', run });
    }
    const vetted = this._planCommand(run);
    if (!vetted) return false;
    this._applyCommand(run, vetted, true);
    return true;
  }

  private _applyCommand(run: CommandRun, ops: Operation[], emit: boolean): void {
    const { source, batch } = run;
    const selection = this._snapshotSelection();
    const sheetId = batch?.sheetId ?? this._sheets.find((s) => s.uid === run.command.sheet)?.id;
    const count = this._transactionCount;
    let recorded: CommandBatch | null = null;
    this._runOperations(ops, source, emit, (commands) => {
      recorded = batch
        ? { ...batch, commands }
        : { sheetId, deltas: [], selectionBefore: selection, selectionAfter: selection, operation: 'edit', commands };
      if (emit) recorded.txId = `${this._clientId}:${count + 1}`;
      else delete recorded.txId;
      if (source === 'undo') this._redoStack.push(recorded);
      else if (source === 'redo') this._undoStack.push(recorded);
      else this._pushHistory(recorded, this._generationOf(sheetId ?? this._activeSheetId));
      while (this._undoStack.length > this._maxHistory) this._undoStack.shift();
    });
    // Nothing went out (a local sheet's): the number is the next transaction's
    if (recorded && this._transactionCount === count) delete (recorded as CommandBatch).txId;
    if (batch) {
      this._restoreSelection(source === 'undo' ? batch.selectionBefore : batch.selectionAfter, undefined, !this._extensions.holdsFocus());
      const what = this._extensions.names(ops);
      if (what) this._modeAnnouncement = this._t(source === 'undo' ? 'undone' : 'redone', { what });
    }
    if (run.announce) this._modeAnnouncement = typeof run.announce === 'string' ? run.announce : run.announce();
    run.done?.();
  }

  /** Undo or redo a recorded command, as far as it still applies. */
  private _stepCommand(batch: CommandBatch, step: 'undo' | 'redo'): boolean {
    const state = this._sheets.find((s) => s.id === batch.sheetId);
    if (!state) return false;
    const stale: StaleSummary = { cells: 0 };
    const run: CommandRun = { command: null as never, source: step, batch };
    // Reads the batch from the run, which follows what others change while it waits
    run.command = {
      sheet: state.uid,
      plan: (view) => historyCommand(run.batch!, state.uid, (cells) => (stale.cells = cells)).plan(view),
    };
    const made = this._runCommand(run);
    if (stale.cells > 0 || !made) this._modeAnnouncement = this._staleMessage(step, stale, !made);
    if (!made) this._passOver(batch, step);
    return made;
  }

  /**
   * A rename that can't be undone (redone), since a co-editor gave the table
   * or column yet another name: what was recorded beyond it has the name
   * this step would have brought back, and gets the one there is.
   */
  private _passOver(batch: CommandBatch, step: 'undo' | 'redo'): void {
    for (const op of batch.commands?.next ?? []) {
      if (op.type !== 'renameTable' && op.type !== 'renameTableColumn') continue;
      const sheet = this._view.sheet(op.sheet);
      const table = sheet && findObject(sheet.objects().tables, op.table);
      if (!table) continue;
      const by: TableOperation =
        op.type === 'renameTable'
          ? { ...op, from: op.to, to: table.name }
          : { ...op, tableName: table.name, range: table.range, from: op.to, to: this._formulaEngine.findTable(table.name)?.columns[op.column] ?? op.to };
      const rewrite = by.from === by.to ? undefined : formulaRewrite(by, sheet.name);
      if (!rewrite) continue;
      this._rewriteStoredFormulas((formula, at) => (rewrite.mentions(formula) ? rewrite.rewrite(formula, at) : formula), {
        history: step === 'undo' ? this._undoStack : this._redoStack,
        by,
      });
    }
  }

  // ─── Sheet tab events ───────────────────────────────

  private _handleSheetSelect(e: CustomEvent<{ id: number }>): void {
    const state = this._sheets.find((s) => s.id === e.detail.id);
    if (state) this._activateSheet(state, 'user');
  }

  /**
   * Refuse a user change to the sheets or names while the workbook's
   * structure is protected, saying so. False when it is not protected.
   */
  private _refuseStructureChange(what: keyof GridStrings): boolean {
    if (!this._structureProtected) return false;
    this._modeAnnouncement = this._t('refusedStructureProtected', { refusal: this._t(what) });
    return true;
  }

  private _handleSheetAdd(): void {
    this._addSheetFor({ rows: this.rows, cols: this.cols }, 'user');
  }

  /** Add a sheet and show it: for a user with their checks, and in collaborative mode once the server confirms it. */
  private _addSheetFor(
    { name = nextSheetName(this.sheets), rows, cols }: { name?: string; rows: number; cols: number },
    source: 'user' | 'programmatic',
    done?: (id: string) => void
  ): boolean {
    const id = randomUuid();
    if (source === 'programmatic') {
      this.addSheet(name, { id, rows, cols, activate: true });
      done?.(id);
      return true;
    }
    if (this.readOnly || this._refuseStructureChange('cannotAddSheets')) return false;
    if (this._sheets.length >= DEFAULT_WORKBOOK_LIMITS.sheets) {
      // More would make a workbook that loadWorkbook() refuses
      this._modeAnnouncement = this._t('tooManySheets', { max: DEFAULT_WORKBOOK_LIMITS.sheets });
      return false;
    }
    this._syncPendingData();
    this._endEditForSheetChange();
    if (!this._confirmSheetsChange({ sheets: [...this.sheets, name], kind: 'add', sheet: name, source: 'user' })) return false;
    // A before-sheets-change listener may have added one meanwhile
    if (this._sheets.length >= DEFAULT_WORKBOOK_LIMITS.sheets) {
      this._modeAnnouncement = this._t('tooManySheets', { max: DEFAULT_WORKBOOK_LIMITS.sheets });
      return false;
    }
    if (this.collaborative) {
      const op: AddSheetOperation = { type: 'addSheet', sheet: id, name, index: this._sheets.length, rows, cols };
      return this._propose({ kind: 'sheet', op, done: () => done?.(id) });
    }
    this._addSheet(name, { id, rows, cols, activate: true }, 'user');
    this._modeAnnouncement = this._t('sheetAdded', { name });
    done?.(id);
    return true;
  }

  private _handleSheetRename(e: CustomEvent<{ id: number; name: string }>): void {
    if (this.readOnly || this._refuseStructureChange('cannotRenameSheets')) return;
    const state = this._sheets.find((s) => s.id === e.detail.id);
    const newName = e.detail.name;
    if (!state || state.name === newName) return;
    const problem = validateSheetName(newName, this.sheets.filter((n) => n !== state.name), this._l10n);
    if (problem) {
      this._modeAnnouncement = problem;
      return;
    }
    const oldName = state.name;
    const sheets = this.sheets.map((n) => (n === oldName ? newName : n));
    if (!this._confirmSheetsChange({ sheets, kind: 'rename', sheet: newName, previous: oldName, source: 'user' })) return;
    if (this.collaborative) {
      this._propose({ kind: 'sheet', op: { type: 'renameSheet', sheet: state.uid, name: newName } });
      return;
    }
    this._renameSheet(state, newName, 'user');
    this._modeAnnouncement = this._t('sheetRenamed', { previous: oldName, name: newName });
  }

  private _handleSheetRemove(e: CustomEvent<{ id: number }>): void {
    if (this.readOnly || this._sheets.length === 1 || this._refuseStructureChange('cannotDeleteSheets')) return;
    const state = this._sheets.find((s) => s.id === e.detail.id);
    if (!state) return;
    const sheets = this.sheets.filter((n) => n !== state.name);
    if (!this._confirmSheetsChange({ sheets, kind: 'remove', sheet: state.name, source: 'user' })) return;
    if (this.collaborative) {
      this._propose({ kind: 'sheet', op: { type: 'removeSheet', sheet: state.uid } });
      return;
    }
    if (this._removeSheet(state, 'user')) this._modeAnnouncement = this._t('sheetDeleted', { name: state.name });
  }

  private _handleSheetMove(e: CustomEvent<{ id: number; index: number }>): void {
    if (this.readOnly || this._refuseStructureChange('cannotMoveSheets')) return;
    const state = this._sheets.find((s) => s.id === e.detail.id);
    if (!state) return;
    const sheets = this.sheets.filter((n) => n !== state.name);
    const index = Math.max(0, Math.min(e.detail.index, sheets.length));
    sheets.splice(index, 0, state.name);
    if (!this._confirmSheetsChange({ sheets, kind: 'move', sheet: state.name, source: 'user' })) return;
    if (this.collaborative) {
      this._propose({ kind: 'sheet', op: { type: 'moveSheet', sheet: state.uid, index } });
      return;
    }
    this._moveSheet(state, index, 'user');
  }

  // ─── Lists API ───────────────────────────────────────

  /**
   * Turn the text of the cells in a range into lists: several values in one
   * cell. `Ann, Bob` becomes a list of two items, which can be filtered by
   * item and used in formulas (`=HAS(A2, "Bob")`, `=COUNTA(A2)`). Formula
   * cells are left alone. A list is stored as the formula `={{"Ann";"Bob"}}`.
   * What Ctrl+J does for the selection. Undoable.
   *
   * @param range - Default: the selection
   * @returns The number of cells converted
   */
  convertToList(range?: SelectionRange): number {
    return this._convertLists(this._normalizeRange(range ?? this._selection.range, 'convertToList'), true, 'programmatic');
  }

  /**
   * Turn the lists in a range back into comma-separated text. Undoable.
   *
   * @param range - Default: the selection
   * @returns The number of cells converted
   */
  convertListToText(range?: SelectionRange): number {
    return this._convertLists(
      this._normalizeRange(range ?? this._selection.range, 'convertListToText'),
      false,
      'programmatic'
    );
  }

  /**
   * The values of a cell that holds several (a list, or an array kept in the
   * cell with `={...}`), or `null` for any other cell.
   *
   * @param cellId - Cell key in `"row:col"` format
   */
  getCellValues(cellId: string): CellArray | null {
    this._syncPendingData();
    const array = this._internalData.get(cellId)?.array;
    return array ? (JSON.parse(JSON.stringify(array)) as CellArray) : null;
  }

  /**
   * Open the popup that shows the values of a cell holding several values
   * (what Alt+Down and the cell's icon do). Nested arrays can be opened from
   * it. Escape closes it.
   *
   * @param cellId - Default: the active cell
   * @returns Whether it opened (false when the cell holds a single value)
   */
  async showCellValues(cellId?: string): Promise<boolean> {
    this._syncPendingData();
    const key = cellId ?? this._getActiveCellKey();
    if (!this._internalData.get(key)?.array) return false;
    if (this._isEditing) this._commitEdit();
    this._closeFilterMenu(false);
    const coord = parseKey(key);
    if (key !== this._getActiveCellKey()) {
      this._selection.setSelection(coord, coord, null);
      this._dispatchSelectionChange();
    }
    this._ensureCellVisible(coord.row, coord.col);
    this._arrayCard = { key, path: [] };
    if (!this._arrayCardCleanup) {
      const onPointerDown = (e: PointerEvent) => {
        const cardEl = this.renderRoot.querySelector('.ls-array-card');
        if (cardEl && e.composedPath().includes(cardEl)) return;
        this.closeCellValues(false);
      };
      document.addEventListener('pointerdown', onPointerDown);
      this._arrayCardCleanup = () => document.removeEventListener('pointerdown', onPointerDown);
    }
    this._modeAnnouncement = '';
    await this.updateComplete;
    this.renderRoot.querySelector<HTMLElement>('.ls-array-card-body')?.focus();
    return true;
  }

  /** Close the values popup. */
  closeCellValues(focusCell = true): void {
    this._arrayCardCleanup?.();
    this._arrayCardCleanup = null;
    if (!this._arrayCard) return;
    this._arrayCard = null;
    if (focusCell) this.updateComplete.then(() => this._focusActiveCell());
  }

  // ─── Paste API ───────────────────────────────────────

  /**
   * Paste the clipboard at the selection, as Ctrl+V does, with Paste Special
   * options: `mode: 'values'` pastes values without formulas or formats (what
   * Ctrl+Shift+V does), `mode: 'formats'` only the formats, and `transpose`
   * swaps rows and columns. Reads the system clipboard, so browsers may ask
   * for permission or require a user gesture. Undoable.
   */
  async paste(options: PasteSpecialOptions = {}): Promise<void> {
    if (!this._readyForCommand()) return;
    await this._handlePaste({ mode: options.mode ?? 'all', transpose: options.transpose ?? false });
  }

  /**
   * Open the Paste Special dialog (what Ctrl+Alt+V does): choose All, Values
   * or Formats, and whether to transpose. Returns false in read-only mode.
   */
  async openPasteSpecial(): Promise<boolean> {
    if (this.readOnly || !this._readyForCommand()) return false;
    this._closeFilterMenu(false);
    this.closeConditionalFormatManager(false);
    this._dialogOpener = this._focusedOutside();
    this._pasteSpecial = { mode: 'all', transpose: false };
    if (!this._pasteSpecialCleanup) {
      const onPointerDown = (e: PointerEvent) => {
        const el = this.renderRoot.querySelector('.ls-paste-special');
        if (el && e.composedPath().includes(el)) return;
        this._closePasteSpecial(false);
      };
      document.addEventListener('pointerdown', onPointerDown);
      this._pasteSpecialCleanup = () => document.removeEventListener('pointerdown', onPointerDown);
    }
    await this.updateComplete;
    this.renderRoot.querySelector<HTMLInputElement>('.ls-paste-special input:checked')?.focus();
    return true;
  }

  // ─── Find API ────────────────────────────────────────

  /**
   * Find the cells whose displayed value (or formula text, with
   * `formulas: true`) contains `query`. Case-insensitive by default.
   *
   * @param query - Text to search for
   * @param options - Case sensitivity and whether to search formulas
   * @returns Matching cell keys in reading order (row by row)
   */
  findCells(query: string, options: FindOptions = {}): string[] {
    if (!query) return [];
    const { matchCase = false, formulas = false } = options;
    // Matches what the reader sees and types: with a locale, its numbers, formula syntax and letter case
    const locale = this._loc;
    const lower = (text: string) => (locale ? text.toLocaleLowerCase(locale.tag) : text.toLowerCase());
    const needle = matchCase ? query : lower(query);
    const hits: CellCoord[] = [];
    for (const [key, cell] of this._internalData) {
      const text = formulas
        ? locale
          ? localizeFormula(cell.rawValue, locale)
          : cell.rawValue
        : this._shownText(key, cell);
      if (!text) continue;
      const haystack = matchCase ? text : lower(text);
      if (!haystack.includes(needle)) continue;
      const coord = parseKey(key);
      if (coord.row < this.rows && coord.col < this.cols) hits.push(coord);
    }
    hits.sort((a, b) => a.row - b.row || a.col - b.col);
    return hits.map((c) => cellKey(c.row, c.col));
  }

  /** Open the find bar (as Ctrl/Cmd+F does) and focus its input. */
  async openFind(): Promise<void> {
    if (this._isEditing) this._commitEdit();
    this._findOpen = true;
    await this.updateComplete;
    this._findInput?.focus();
    this._findInput?.select();
  }

  /** Close the find bar and return focus to the active cell. */
  closeFind(): void {
    if (!this._findOpen) return;
    this._findOpen = false;
    this._findStatus = '';
    this.updateComplete.then(() => this._focusActiveCell());
  }

  // ─── Format API ──────────────────────────────────────

  /**
   * Returns the format for a cell, or undefined if unformatted.
   *
   * @param cellId - Cell key in `"row:col"` format
   * @returns The cell's format, or undefined
   */
  getCellFormat(cellId: string): CellFormat | undefined {
    return this._internalData.get(cellId)?.format;
  }

  /**
   * Merges format properties into a cell. Creates the cell if it does not exist.
   *
   * @param cellId - Cell key in `"row:col"` format
   * @param format - Format properties to merge
   */
  setCellFormat(cellId: string, format: CellFormat): void {
    this._applyFormat([cellId], format, 'programmatic');
  }

  /**
   * Applies format to all cells in a rectangular range.
   *
   * @param range - The selection range to format
   * @param format - Format properties to apply
   */
  setRangeFormat(range: SelectionRange, format: CellFormat): void {
    const cellIds: string[] = [];
    for (let r = range.start.row; r <= range.end.row; r++) {
      for (let c = range.start.col; c <= range.end.col; c++) {
        cellIds.push(cellKey(r, c));
      }
    }
    this._applyFormat(cellIds, format, 'programmatic');
  }

  /**
   * Removes all formatting from a single cell.
   *
   * @param cellId - Cell key in `"row:col"` format
   */
  clearCellFormat(cellId: string): void {
    this._clearFormat([cellId], 'programmatic');
  }

  /**
   * Removes all formatting from every cell in a range.
   *
   * @param range - The selection range to clear formatting from
   */
  clearRangeFormat(range: SelectionRange): void {
    const cellIds: string[] = [];
    for (let r = range.start.row; r <= range.end.row; r++) {
      for (let c = range.start.col; c <= range.end.col; c++) {
        cellIds.push(cellKey(r, c));
      }
    }
    this._clearFormat(cellIds, 'programmatic');
  }

  /**
   * Toggles a boolean format property on the current selection.
   * If all selected cells have the property set, it is removed; otherwise it is applied to all.
   *
   * @param prop - The boolean format property to toggle
   */
  toggleFormat(prop: 'bold' | 'italic' | 'underline' | 'strikethrough'): void {
    if (this.readOnly || this._pasteInProgress || !this._readyForCommand()) return;
    const range = this._selection.range;
    const cellIds: string[] = [];
    let allHaveProp = true;
    let locked = 0;

    // Rows hidden by the filter are left alone, as by every user edit
    for (const r of this._visibleRowsBetween(range.start.row, range.end.row)) {
      for (let c = range.start.col; c <= range.end.col; c++) {
        const id = cellKey(r, c);
        if (this._isCellLocked(id)) {
          locked++;
          continue;
        }
        cellIds.push(id);
        const cell = this._internalData.get(id);
        if (!cell?.format?.[prop]) {
          allHaveProp = false;
        }
      }
    }

    if (locked > 0) this._announceSkipped(locked, []);
    if (cellIds.length === 0) return;
    const format: CellFormat = { [prop]: !allHaveProp };
    this._applyFormat(cellIds, format, 'user');
  }

  /**
   * The format that the selected cells share: a property is set when every
   * selected cell has the same value for it, and left out when they differ
   * (or none has it). Rows hidden by the filter don't count, as they are
   * left alone by formatting. Use it to show the state of formatting
   * controls; `<y11n-toolbar>` does.
   */
  getSelectionFormat(): CellFormat {
    const { start, end } = this._selection.range;
    const rows = this._visibleRowsBetween(start.row, end.row);
    const area = rows.length * (end.col - start.col + 1);
    // More cells than the sheet stores: some have no format, so nothing is shared
    if (area > this._internalData.size) return {};
    const formats: CellFormat[] = [];
    for (const r of rows) {
      for (let c = start.col; c <= end.col; c++) {
        const format = this._internalData.get(cellKey(r, c))?.format;
        if (!format) return {};
        formats.push(format);
      }
    }
    const shared: CellFormat = {};
    const same = (a: unknown, b: unknown) => a === b || JSON.stringify(a) === JSON.stringify(b);
    for (const prop of Object.keys(formats[0] ?? {}) as (keyof CellFormat)[]) {
      const value = formats[0][prop];
      if (value === undefined || value === false) continue;
      if (formats.every((f) => same(f[prop], value))) {
        (shared as Record<string, unknown>)[prop] = typeof value === 'object' ? { ...value } : value;
      }
    }
    return shared;
  }

  /**
   * Merge format properties into the selected cells, as a user action: like
   * `toggleFormat()` it is refused in read-only mode, leaves read-only cells
   * and rows hidden by the filter alone, goes through `before-change` and is
   * one undo step. A property set to `undefined` is removed.
   *
   * @param format - Format properties to merge, e.g. `{ textAlign: 'center' }`
   */
  formatSelection(format: CellFormat): void {
    if (this.readOnly || this._pasteInProgress || !this._readyForCommand()) return;
    const { cellIds } = this._selectionCellsToFormat();
    if (cellIds.length > 0) this._applyFormat(cellIds, format, 'user');
  }

  /** Remove all formatting from the selected cells, as a user action (see `formatSelection()`). */
  clearSelectionFormat(): void {
    if (this.readOnly || this._pasteInProgress || !this._readyForCommand()) return;
    const { cellIds } = this._selectionCellsToFormat();
    if (cellIds.length > 0) this._clearFormat(cellIds, 'user');
  }

  /**
   * Show more or fewer decimal places in the selected cells, as a user
   * action. Every cell keeps its own kind of number format (currency stays
   * currency); a number without a format starts from the decimals it shows.
   * Dates, text and empty cells are left alone. One undo step.
   *
   * @param delta - Decimal places to add (negative: to remove)
   */
  changeDecimals(delta: number): void {
    if (this.readOnly || this._pasteInProgress || !this._readyForCommand()) return;
    const step = Math.trunc(delta);
    const { cellIds, locked } = this._selectionCellsToFormat();
    const selection = this._snapshotSelection();
    const deltas: CellDelta[] = [];
    const changed: string[] = [];
    let shown: number | null = null;
    const activeKey = this._getActiveCellKey();
    const push = (id: string, cell: CellData, numberFormat: NumberFormatOptions) => {
      const { rawValue, format } = cell;
      deltas.push({ id, before: rawValue, after: rawValue, formatBefore: format && { ...format }, formatAfter: { ...format, numberFormat } });
      changed.push(id);
    };
    for (const id of cellIds) {
      const cell = this._internalData.get(id);
      const current = cell?.format?.numberFormat;
      if (current?.type === 'date') continue;
      if (current?.type === 'custom') {
        const custom = changeCodeDecimals(current.code ?? 'General', step, 10);
        if (!custom) continue;
        if (id === activeKey || shown === null) shown = custom.decimals;
        if (custom.code !== current.code) push(id, cell!, { type: 'custom', code: custom.code });
        continue;
      }
      let decimals: number;
      if (current) decimals = current.decimals ?? 2;
      else if (cell?.type === 'number') decimals = /\.(\d+)/.exec(cell.displayValue)?.[1].length ?? 0;
      else continue;
      const next = Math.max(0, Math.min(10, decimals + step));
      if (id === activeKey || shown === null) shown = next;
      // Already there (0 decimals can't go lower): no format, no undo step
      if (next === decimals) continue;
      push(id, cell!, { ...(current ?? { type: 'number' as const }), decimals: next });
    }
    if (shown === null) {
      if (locked === 0) this._modeAnnouncement = this._t('noNumbers');
      return;
    }
    if (deltas.length > 0) {
      this._executeUserBatch({ deltas, selectionBefore: selection, selectionAfter: selection, operation: 'format' });
      const first = this._internalData.get(changed[0])?.format?.numberFormat;
      this._dispatchFormatChange({ cellIds: changed, format: { numberFormat: first }, source: 'user' });
    }
    if (locked === 0) this._modeAnnouncement = this._t('decimalPlaces', { count: shown });
  }

  /**
   * The cells of the selection that a user format change applies to: not the
   * read-only ones (announced) and not those on rows hidden by the filter.
   */
  private _selectionCellsToFormat(): { cellIds: string[]; locked: number } {
    const range = this._selection.range;
    const cellIds: string[] = [];
    let locked = 0;
    for (const r of this._visibleRowsBetween(range.start.row, range.end.row)) {
      for (let c = range.start.col; c <= range.end.col; c++) {
        const id = cellKey(r, c);
        if (this._isCellLocked(id)) locked++;
        else cellIds.push(id);
      }
    }
    if (locked > 0) this._announceSkipped(locked, []);
    return { cellIds, locked };
  }

  // ─── Selection and Command API ───────────────────────

  /**
   * The selected range and the active cell. `selection-change` reports the
   * range as it changes.
   */
  getSelection(): SelectionInfo {
    const { start, end } = this._selection.range;
    return {
      range: { start: { ...start }, end: { ...end } },
      activeCell: { ...this._selection.activeCell },
    };
  }

  /**
   * Whether there is a change to undo. `history-change` reports when this or
   * `canRedo` changes, and when new data (`setData()`) starts a fresh history.
   */
  get canUndo(): boolean {
    return this._undoStack.length > 0;
  }

  /** Whether there is an undone change to redo. */
  get canRedo(): boolean {
    return this._redoStack.length > 0;
  }

  /**
   * Undo the last change, as Ctrl+Z does. Refused in read-only mode.
   *
   * @returns Whether a change was undone
   */
  undo(): boolean {
    if (!this._readyForCommand()) return false;
    return this._undo();
  }

  /**
   * Redo the change that was undone last, as Ctrl+Y does.
   *
   * @returns Whether a change was redone
   */
  redo(): boolean {
    if (!this._readyForCommand()) return false;
    return this._redo();
  }

  /** Copy the selection to the clipboard, as Ctrl+C does. */
  async copy(): Promise<void> {
    if (!this._readyForCommand()) return;
    await this._handleCopy();
  }

  /** Cut the selection to the clipboard, as Ctrl+X does. Refused in read-only mode. */
  async cut(): Promise<void> {
    if (!this._readyForCommand()) return;
    await this._handleCut();
  }

  /**
   * Insert as many rows as the selection spans, above or below it, as a user
   * action: refused in read-only mode, fires the cancelable
   * `before-structure-change`, undoable and announced. Unlike the keyboard
   * shortcut it does not need whole rows selected.
   *
   * @param where - Default: `'above'`
   * @returns Whether rows were inserted
   */
  insertRowsAtSelection(where: 'above' | 'below' = 'above'): boolean {
    return this._changeStructureAtSelection('row', 'insert', where === 'below');
  }

  /**
   * Insert as many columns as the selection spans, left or right of it, as a
   * user action (see `insertRowsAtSelection()`).
   *
   * @param where - Default: `'left'`
   * @returns Whether columns were inserted
   */
  insertColumnsAtSelection(where: 'left' | 'right' = 'left'): boolean {
    return this._changeStructureAtSelection('col', 'insert', where === 'right');
  }

  /**
   * Delete the rows the selection spans, as a user action (see
   * `insertRowsAtSelection()`).
   *
   * @returns Whether rows were deleted
   */
  deleteSelectedRows(): boolean {
    return this._changeStructureAtSelection('row', 'delete');
  }

  /**
   * Delete the columns the selection spans, as a user action (see
   * `insertRowsAtSelection()`).
   *
   * @returns Whether columns were deleted
   */
  deleteSelectedColumns(): boolean {
    return this._changeStructureAtSelection('col', 'delete');
  }

  /** Fit the selected columns to their content, as Alt+Shift+0 does. Works in read-only mode. */
  autoFitSelectedColumns(): void {
    if (!this._readyForCommand()) return;
    const { start, end } = this._selection.range;
    this._autoFitUserColumns(Array.from({ length: end.col - start.col + 1 }, (_, i) => start.col + i));
  }

  /**
   * AutoSum, as Alt+= does: on a single cell, start a SUM of the numbers
   * above it (or to its left); on a range, write a SUM under each column
   * (or right of a single row). Refused in read-only mode.
   */
  autoSum(): void {
    if (!this._readyForCommand()) return;
    this._autoSum();
  }

  /**
   * Turn the comma-separated text of the selected cells into lists, or lists
   * back into text, as Ctrl+J does. On an empty cell it starts a new list.
   * Refused in read-only mode.
   */
  toggleLists(): void {
    if (!this._readyForCommand()) return;
    this._toggleListsInSelection();
  }

  /**
   * Have screen readers announce a message, through the grid's own live
   * region. For controls outside the grid that change it without a message
   * of their own.
   */
  announce(message: string): void {
    this._modeAnnouncement = message;
  }

  /** Announce the active cell with its configured headings, even when they are offscreen. */
  announceCellContext(): void {
    const { row, col } = this._selection.activeCell;
    const { headerRow, labelColumn } = this;
    const labels = new Set<string>();
    const value = this._getCellDisplay(row, col);
    const addLabel = (label: string) => {
      const text = label.trim();
      if (text && text !== value.trim()) labels.add(text);
    };
    const own = this._extensions.headings({ row, col });
    if (own) own.forEach(addLabel);
    else if (headerRow !== null && Number.isInteger(headerRow) && headerRow >= 0 && headerRow < this.rows && headerRow !== row) {
      addLabel(this._getCellDisplay(headerRow, col));
    }
    if (!own && labelColumn !== null && Number.isInteger(labelColumn) && labelColumn >= 0 && labelColumn < this.cols && labelColumn !== col) {
      addLabel(this._getCellDisplay(row, labelColumn));
    }
    const ref = [this._getActiveCellRef(), ...labels].join(', ');
    // A repeated request must update the live region even if the text is unchanged.
    this._contextRequest++;
    this.announce(value ? this._t('cellValue', { ref, value }) : ref);
  }

  /**
   * Whether a user command would be allowed now, for toolbars and menus to
   * disable what is not: read-only mode, the protection of the sheet shown
   * (on a protected sheet, commands that write cells need an unlocked cell
   * in the selection; inserting, deleting and conditional formats are not
   * allowed) and whether the step to undo or redo is allowed.
   * `<y11n-toolbar>` reads it after the events it follows, `protection-change`
   * among them. It does not run the command, which may still find nothing
   * to do or be cancelled by a `before-…` listener.
   *
   * @param command - A toolbar item or action: `'bold'`, `'insertRowAbove'`, `'filter'`, ...
   */
  isCommandAllowed(command: ToolbarItem | ToolbarAction): boolean {
    const protection = this._activeState.protection;
    switch (command) {
      case 'copy':
      case 'find':
      case 'names':
      case 'autoFit':
      case 'freeze':
      case 'freezeFirstRow':
      case 'freezeFirstColumn':
      case 'unfreeze':
        return true;
      case 'filter':
      case 'reapplyFilter':
        return protection?.allowFilter !== false;
    }
    if (this.readOnly) return false;
    switch (command) {
      case 'undo':
      case 'redo': {
        const stack = command === 'undo' ? this._undoStack : this._redoStack;
        const last = stack[stack.length - 1];
        return last !== undefined && this._protectedSheetOf(last) === null;
      }
      case 'pivotTable':
        // It can go on a sheet of its own
        return protection === null || !this._structureProtected;
      case 'table':
      case 'chart':
      case 'sparklines':
      case 'conditionalFormat':
      case 'insert':
      case 'delete':
      case 'insertRowAbove':
      case 'insertRowBelow':
      case 'insertColumnLeft':
      case 'insertColumnRight':
      case 'deleteRow':
      case 'deleteColumn':
        return protection === null;
      default:
        // The rest write to the selected cells
        return protection === null || this._selectionHasUnlockedCell();
    }
  }

  private _changeStructureAtSelection(axis: 'row' | 'col', kind: 'insert' | 'delete', after = false): boolean {
    if (this._pasteInProgress) return false;
    if (this.readOnly) {
      this._modeAnnouncement = this._t('readOnly');
      return false;
    }
    if (!this._readyForCommand()) return false;
    if (this._refuseOnProtectedSheet(structureRefusal(kind, axis))) return false;
    const { start, end } = this._selection.range;
    const first = axis === 'row' ? start.row : start.col;
    const last = axis === 'row' ? end.row : end.col;
    const count = last - first + 1;
    if (kind === 'delete' && count >= (axis === 'row' ? this.rows : this.cols)) {
      this._modeAnnouncement = this._t(axis === 'row' ? 'cannotDeleteEveryRow' : 'cannotDeleteEveryColumn');
      return false;
    }
    return this._changeStructure({ axis, kind, index: kind === 'insert' && after ? last + 1 : first, count }, 'user');
  }

  private _reportHistory(): void {
    const detail: HistoryChangeDetail = { canUndo: this.canUndo, canRedo: this.canRedo };
    // The generation counts the times the data was replaced: a fresh history
    const state = `${Number(detail.canUndo)}${Number(detail.canRedo)}:${this._dataGeneration}`;
    if (state === this._historyReported) return;
    this._historyReported = state;
    this.dispatchEvent(new CustomEvent<HistoryChangeDetail>('history-change', { detail, bubbles: true, composed: true }));
  }

  // ─── Conditional Format API ─────────────────────────

  /**
   * The conditional-format rules in priority order: where two rules set the
   * same thing for a cell, the earlier one wins. Returns copies.
   */
  getConditionalFormats(): ConditionalFormatRule[] {
    return this._cfRules.map(cloneConditionalRule);
  }

  /**
   * Add a conditional-format rule: a range, a condition and a format. Rules
   * live beside the data and are merged over the cells' own formats when they
   * are drawn, so `getData()`, copy, sort and CSV export are unaffected.
   * Undoable; fires `conditional-format-change`.
   *
   * @param rule - The rule; `id` is generated when left out
   * @param index - Priority position (0 = first). Default: 0, as in Excel
   * @returns The rule's id
   * @throws {TypeError} If the rule is invalid or its id is taken
   * @throws {RangeError} If the range is outside the grid
   */
  addConditionalFormat(rule: ConditionalFormatRuleInput, index = 0): string {
    const normalized = this._normalizeCfRule(rule, 'addConditionalFormat');
    if (this._cfRules.some((r) => r.id === normalized.id)) {
      throw new TypeError(`addConditionalFormat: a rule with id "${normalized.id}" already exists`);
    }
    const next = [...this._cfRules];
    next.splice(Math.max(0, Math.min(Math.trunc(index) || 0, next.length)), 0, normalized);
    this._commitConditional(next, 'programmatic');
    return normalized.id;
  }

  /**
   * Change a rule in place, keeping its priority. `changes` replaces the
   * given properties (`range`, `condition`, `format`, `stopIfTrue`, `label`).
   *
   * @returns False when there is no rule with that id
   */
  updateConditionalFormat(id: string, changes: Partial<Omit<ConditionalFormatRule, 'id'>>): boolean {
    const i = this._cfRules.findIndex((r) => r.id === id);
    if (i === -1) return false;
    const next = [...this._cfRules];
    next[i] = this._normalizeCfRule({ ...this._cfRules[i], ...changes, id }, 'updateConditionalFormat');
    this._commitConditional(next, 'programmatic');
    return true;
  }

  /**
   * Remove a rule.
   *
   * @returns False when there is no rule with that id
   */
  removeConditionalFormat(id: string): boolean {
    if (!this._cfRules.some((r) => r.id === id)) return false;
    this._commitConditional(this._cfRules.filter((r) => r.id !== id), 'programmatic');
    return true;
  }

  /**
   * Move a rule to another priority position (0 = first).
   *
   * @returns False when there is no rule with that id
   */
  moveConditionalFormat(id: string, index: number): boolean {
    const next = this._movedRules(id, index);
    if (!next) return false;
    this._commitConditional(next, 'programmatic');
    return true;
  }

  /**
   * Replace all rules, in priority order (for example, to restore saved ones).
   *
   * @throws {TypeError} If a rule is invalid or two share an id
   * @throws {RangeError} If a range is outside the grid
   */
  setConditionalFormats(rules: ConditionalFormatRuleInput[]): void {
    const next = rules.map((rule) => this._normalizeCfRule(rule, 'setConditionalFormats'));
    if (new Set(next.map((r) => r.id)).size !== next.length) {
      throw new TypeError('setConditionalFormats: rule ids must be unique');
    }
    this._commitConditional(next, 'programmatic');
  }

  /**
   * Remove conditional formatting: all of it, or from a range. Rules inside
   * the range are removed and rules it cuts across a whole edge are trimmed;
   * a rule that would no longer be one rectangle is kept as it is.
   */
  clearConditionalFormats(range?: SelectionRange): void {
    const next = range
      ? clearRulesInRange(this._cfRules, this._normalizeRange(range, 'clearConditionalFormats')).rules
      : [];
    this._commitConditional(next, 'programmatic');
  }

  /**
   * What the conditional-format rules give a cell: the merged style, the
   * labels exposed to assistive technology, and any data bar, icon or color
   * scale position. Null when no rule applies to it.
   *
   * @param cellId - Cell key in `"row:col"` format
   */
  getConditionalFormatResult(cellId: string): ConditionalFormatResult | null {
    this._syncPendingData();
    const { row, col } = parseKey(cellId);
    const result = this._cf.resultFor(row, col);
    return result ? (JSON.parse(JSON.stringify(result)) as ConditionalFormatResult) : null;
  }

  /**
   * Add a one-step rule to the selection, as the toolbar's
   * Conditional formatting menu does: `'duplicates'`, `'unique'`,
   * `'aboveAverage'`, `'belowAverage'`, `'top10'`, `'bottom10'`,
   * `'colorScale'`, `'dataBar'` or `'iconSet'`. A user action: refused in
   * read-only mode, fires the cancelable `before-conditional-format-change`,
   * and announces the outcome.
   *
   * @returns The new rule's id, or null when nothing was added
   */
  applyConditionalFormatPreset(preset: ConditionalFormatPreset): string | null {
    if (this.readOnly || !this._readyForCommand()) return null;
    if (this._refuseOnProtectedSheet('cannotChangeConditionalFormats')) return null;
    const { condition, format } = conditionalFormatPreset(preset);
    const { start, end } = this._selection.range;
    const rule = this._normalizeCfRule(
      { range: { start: { ...start }, end: { ...end } }, condition, format },
      'applyConditionalFormatPreset'
    );
    const result = this._commitConditional([rule, ...this._cfRules], 'user');
    this._modeAnnouncement =
      result === 'applied'
        ? this._t('cfAdded', { range: rangeToA1(rule.range), rule: describeCondition(rule.condition, this._l10n) })
        : this._t('cfCancelled');
    return result === 'applied' ? rule.id : null;
  }

  /**
   * Clear conditional formatting from the selection (see
   * `clearConditionalFormats()`), as a user action: refused in read-only
   * mode, cancelable, announced.
   *
   * @returns Whether any rule was removed or trimmed
   */
  clearSelectionConditionalFormats(): boolean {
    if (this.readOnly || !this._readyForCommand()) return false;
    if (this._refuseOnProtectedSheet('cannotChangeConditionalFormats')) return false;
    const outcome = clearRulesInRange(this._cfRules, this._selection.range);
    const kept = outcome.kept > 0 ? this._t('cfKept', { count: outcome.kept }) : '';
    if (outcome.removed + outcome.trimmed === 0) {
      this._modeAnnouncement = kept
        ? this._t('cfNothingClearedWithKept', { kept })
        : this._t('cfNoneInSelection');
      return false;
    }
    if (this._commitConditional(outcome.rules, 'user') !== 'applied') {
      this._modeAnnouncement = this._t('cfCancelled');
      return false;
    }
    const removed = outcome.removed > 0 ? this._t('cfRemoved', { count: outcome.removed }) : '';
    const trimmed = outcome.trimmed > 0 ? this._t('cfTrimmed', { count: outcome.trimmed }) : '';
    const parts =
      removed && trimmed
        ? this._t('cfClearedParts', { removed, trimmed })
        : removed || trimmed;
    this._modeAnnouncement = kept
      ? this._t('cfClearedWithKept', { parts, kept })
      : this._t('cfCleared', { parts });
    return true;
  }

  /**
   * Open the conditional-format rule manager (what Alt+Shift+C does): a
   * dialog that lists the rules in priority order and lets the user add,
   * edit, reorder and delete them. In read-only mode it only shows them.
   */
  async openConditionalFormatManager(): Promise<boolean> {
    this._syncPendingData();
    if (this._isEditing) this._commitEdit();
    this._closeFilterMenu(false);
    this._closePasteSpecial(false);
    this._dialogOpener = this._focusedOutside();
    this._cfManagerStatus = '';
    this._cfManagerOpen = true;
    if (!this._cfManagerCleanup) {
      const onPointerDown = (e: PointerEvent) => {
        const el = this.renderRoot.querySelector('y11n-conditional-format-dialog');
        if (el && e.composedPath().includes(el)) return;
        this.closeConditionalFormatManager(false);
      };
      document.addEventListener('pointerdown', onPointerDown);
      this._cfManagerCleanup = () => document.removeEventListener('pointerdown', onPointerDown);
    }
    this._modeAnnouncement = '';
    await this.updateComplete;
    const dialog = this.renderRoot.querySelector<Y11nConditionalFormatDialog>('y11n-conditional-format-dialog');
    await dialog?.updateComplete;
    dialog?.focusInitial();
    return true;
  }

  /**
   * Close the rule manager.
   *
   * @param focusCell - Return focus to the active cell. Default: true
   */
  closeConditionalFormatManager(focusCell = true): void {
    this._cfManagerCleanup?.();
    this._cfManagerCleanup = null;
    if (!this._cfManagerOpen) return;
    this._cfManagerOpen = false;
    if (focusCell) this._returnFocus();
  }

  // ─── Format Internals ────────────────────────────────

  private _applyFormat(cellIds: string[], format: CellFormat, source: FormatChangeDetail['source']): void {
    const selection = this._snapshotSelection();
    const batch = this._buildFormatBatch(cellIds, format, selection);
    if (!batch) return;

    if (source === 'user') {
      this._executeUserBatch(batch);
    } else {
      this._commitBatch(batch, source);
    }

    this._dispatchFormatChange({ cellIds, format, source });
  }

  private _clearFormat(cellIds: string[], source: FormatChangeDetail['source']): void {
    const selection = this._snapshotSelection();
    const deltas: CellDelta[] = [];

    for (const id of cellIds) {
      const cell = this._internalData.get(id);
      if (cell?.format) {
        deltas.push({
          id,
          before: cell.rawValue,
          after: cell.rawValue,
          formatBefore: { ...cell.format },
          formatAfter: undefined,
        });
      }
    }

    if (deltas.length === 0) return;

    const batch: CommandBatch = {
      deltas,
      selectionBefore: selection,
      selectionAfter: selection,
      operation: 'format',
    };

    if (source === 'user') {
      this._executeUserBatch(batch);
    } else {
      this._commitBatch(batch, source);
    }

    this._dispatchFormatChange({ cellIds, format: {}, source });
  }

  private _buildFormatBatch(
    cellIds: string[],
    format: CellFormat,
    selection: SelectionSnapshot
  ): CommandBatch | null {
    const deltas: CellDelta[] = [];

    for (const id of cellIds) {
      const cell = this._internalData.get(id);
      const existingFormat = cell?.format;
      const merged = { ...existingFormat, ...format };
      // Clean out undefined values
      for (const k of Object.keys(merged) as (keyof CellFormat)[]) {
        if (merged[k] === undefined) delete merged[k];
      }

      const formatChanged = !formatsEqual(existingFormat, merged);
      if (formatChanged) {
        deltas.push({
          id,
          before: cell?.rawValue ?? '',
          after: cell?.rawValue ?? '',
          formatBefore: existingFormat ? { ...existingFormat } : undefined,
          formatAfter: Object.keys(merged).length > 0 ? merged : undefined,
        });
      }
    }

    if (deltas.length === 0) return null;

    return {
      deltas,
      selectionBefore: selection,
      selectionAfter: selection,
      operation: 'format',
    };
  }

  /**
   * Convert CellFormat to inline styles for inlineStyle. `conditional` is the
   * style of the conditional-format rules that apply to the cell, merged over
   * its own format for display only.
   */
  private _getCellStyles(row: number, col: number, conditional?: ConditionalFormatStyle): Record<string, string> {
    const cell = this._getCell(row, col);
    if (!cell?.format && !conditional) return {};

    const styles: Record<string, string> = {};
    const fmt: CellFormat = conditional ? { ...cell?.format, ...conditional } : cell!.format!;

    if (fmt.bold) styles['font-weight'] = 'bold';
    if (fmt.italic) styles['font-style'] = 'italic';

    const decorations: string[] = [];
    if (fmt.underline) decorations.push('underline');
    if (fmt.strikethrough) decorations.push('line-through');
    if (decorations.length > 0) styles['text-decoration'] = decorations.join(' ');

    if (fmt.textColor) styles.color = fmt.textColor;
    if (fmt.backgroundColor) styles['background-color'] = fmt.backgroundColor;
    if (fmt.fontSize) styles['font-size'] = `${fmt.fontSize}px`;

    if (fmt.textAlign) {
      styles['text-align'] = fmt.textAlign;
      const justifyMap = { left: 'flex-start', center: 'center', right: 'flex-end' };
      styles['justify-content'] = justifyMap[fmt.textAlign];
    }

    if (fmt.verticalAlign) {
      const alignMap = { top: 'flex-start', middle: 'center', bottom: 'flex-end' };
      styles['align-items'] = alignMap[fmt.verticalAlign];
    }

    if (fmt.wrap) {
      styles['white-space'] = 'normal';
      styles['overflow-wrap'] = 'anywhere';
    }

    return styles;
  }

  // ─── Conditional Format Internals ────────────────────

  /** The value a cell is tested by: its number even when the display is formatted. */
  private _cfValue(key: string): SortValue {
    return sortValueOf(this._internalData.get(key), (cell) => this._sortNumber(key, cell));
  }

  /** Validate a rule from the API or the rule manager, giving it an id if it has none. */
  private _normalizeCfRule(input: ConditionalFormatRuleInput, method: string): ConditionalFormatRule {
    let id = input?.id;
    if (id !== undefined && (typeof id !== 'string' || id === '')) {
      throw new TypeError(`${method}: id must be a non-empty string`);
    }
    if (id === undefined) {
      do {
        id = `cf-${this._cfNextId++}-${randomUuid().slice(0, 8)}`;
      } while (this._cfRules.some((r) => r.id === id));
    }
    const rule = normalizeConditionalRule(input, id);
    this._normalizeRange(rule.range, method);
    return rule;
  }

  /** The rules with one moved to `index`, or null when there is no rule with that id. */
  private _movedRules(id: string, index: number): ConditionalFormatRule[] | null {
    const from = this._cfRules.findIndex((r) => r.id === id);
    if (from === -1) return null;
    const next = [...this._cfRules];
    const [rule] = next.splice(from, 1);
    next.splice(Math.max(0, Math.min(Math.trunc(index) || 0, next.length)), 0, rule);
    return next;
  }

  private _setConditionalRules(rules: readonly ConditionalFormatRule[]): void {
    this._cfRules = rules;
    this._cfRevision++;
    this._cf.setRules(rules);
  }

  /**
   * Change the rules as one undoable step. User changes can be vetoed via
   * `before-conditional-format-change`, whose detail describes the result.
   */
  private _commitConditional(
    next: readonly ConditionalFormatRule[],
    source: 'user' | 'programmatic'
  ): 'applied' | 'unchanged' | 'cancelled' {
    const before = this._cfRules;
    if (conditionalRulesEqual(before, next)) return 'unchanged';

    if (source === 'user') {
      const event = new CustomEvent<ConditionalFormatChangeDetail>('before-conditional-format-change', {
        detail: { rules: next.map(cloneConditionalRule), source },
        bubbles: true,
        composed: true,
        cancelable: true,
      });
      const revision = this._cfRevision;
      if (!this.dispatchEvent(event)) return 'cancelled';
      // A listener changed the rules: `next` was built from stale ones
      if (revision !== this._cfRevision) return 'cancelled';
    }

    const selection = this._snapshotSelection();
    this._commitBatch(
      // `operation` is never reported for these batches: they fire conditional-format-change, not data-change
      {
        deltas: [],
        selectionBefore: selection,
        selectionAfter: selection,
        operation: 'format',
        conditional: { before, after: next },
      },
      source
    );
    return 'applied';
  }

  private _applyConditionalBatch(
    batch: CommandBatch,
    side: 'before' | 'after',
    source: ChangeSource,
    state: SheetState = this._activeState
  ): void {
    const { before, after } = batch.conditional!;
    this._setSheetRules(state, side === 'after' ? after : before);
    if (this._emitsFor(state, source)) {
      const op = (rules: readonly ConditionalFormatRule[]): Operation => ({
        type: 'setConditionalFormats',
        sheet: state.uid,
        rules: rules.map(cloneConditionalRule),
      });
      this._emit([op(side === 'after' ? after : before)], source, [op(side === 'after' ? before : after)]);
    }
    if (!this._isShown(state)) return;
    if (source === 'undo' || source === 'redo') {
      this._restoreSelection(side === 'after' ? batch.selectionAfter : batch.selectionBefore);
    }
    this.requestUpdate();
    this._dispatchConditionalChange(source);
  }

  private _dispatchConditionalChange(source: ConditionalFormatChangeDetail['source']): void {
    this.dispatchEvent(
      new CustomEvent<ConditionalFormatChangeDetail>('conditional-format-change', {
        detail: { rules: this._cfRules.map(cloneConditionalRule), source },
        bubbles: true,
        composed: true,
      })
    );
  }

  /** Report a change made in the rule manager inside it, where its user is. */
  private _reportCfChange(result: ReturnType<Y11nSpreadsheet['_commitConditional']>, applied: string): void {
    this._cfManagerStatus =
      result === 'applied' ? applied : this._t(result === 'cancelled' ? 'changeCancelled' : 'nothingChanged');
  }

  private _handleCfSave(e: CustomEvent<ConditionalFormatSaveDetail>): void {
    // The manager is read-only then: these come from a host's own events
    if (this.readOnly || this._activeState.protection !== null) return;
    const { id, rule } = e.detail;
    let next: ConditionalFormatRule[];
    let saved: ConditionalFormatRule;
    try {
      if (id === null) {
        saved = this._normalizeCfRule(rule, 'conditional format');
        next = [saved, ...this._cfRules];
      } else {
        const i = this._cfRules.findIndex((r) => r.id === id);
        if (i === -1) {
          this._cfManagerStatus = this._t('cfRuleGone');
          return;
        }
        saved = this._normalizeCfRule({ ...rule, id }, 'conditional format');
        next = [...this._cfRules];
        next[i] = saved;
      }
    } catch (err) {
      this._cfManagerStatus = this._t('cfRuleRefused', { message: (err as Error).message });
      return;
    }
    const what = `${describeCondition(saved.condition, this._l10n)}, ${rangeToA1(saved.range)}`;
    this._reportCfChange(
      this._commitConditional(next, 'user'),
      this._t(id === null ? 'cfRuleAdded' : 'cfRuleSaved', { rule: what })
    );
  }

  private _handleCfRemove(e: CustomEvent<{ id: string }>): void {
    // The manager is read-only then: these come from a host's own events
    if (this.readOnly || this._activeState.protection !== null) return;
    const rule = this._cfRules.find((r) => r.id === e.detail.id);
    if (!rule) return;
    this._reportCfChange(
      this._commitConditional(this._cfRules.filter((r) => r !== rule), 'user'),
      this._t('cfRuleDeleted', { rule: `${describeCondition(rule.condition, this._l10n)}, ${rangeToA1(rule.range)}` })
    );
  }

  private _handleCfMove(e: CustomEvent<ConditionalFormatMoveDetail>): void {
    // The manager is read-only then: these come from a host's own events
    if (this.readOnly || this._activeState.protection !== null) return;
    const next = this._movedRules(e.detail.id, e.detail.index);
    if (!next) return;
    const position = next.findIndex((r) => r.id === e.detail.id) + 1;
    this._reportCfChange(
      this._commitConditional(next, 'user'),
      this._t('cfRuleMoved', { position, total: next.length })
    );
  }

  /** Classes for a cell that conditional formats apply to. */
  private _cfClasses(cf: ConditionalFormatResult): string {
    const graphics = (cf.dataBar ? 1 : 0) + (cf.icon ? 1 : 0) + (cf.scale !== undefined ? 1 : 0);
    // A highlight rule matched: forced-colors mode marks the cell, since it drops the fill
    return cf.ruleIds.length > graphics ? 'cf-match cf-highlight' : 'cf-match';
  }

  /** Whether a data bar or icon replaces the value on screen (it stays in the accessible name). */
  private _cfHidesValue(cf: ConditionalFormatResult): boolean {
    return cf.dataBar?.showValue === false || cf.icon?.showValue === false;
  }

  /** The data bar, icon and forced-colors scale meter of a cell. All decorative: the label carries the meaning. */
  private _renderCfGraphics(cf: ConditionalFormatResult) {
    const bar = cf.dataBar;
    const percent = (n: number) => `${Math.round(n * 1000) / 10}%`;
    return html`
      ${bar
        ? html`<span
            class="ls-cf-bar ${bar.negative ? 'negative' : ''}"
            aria-hidden="true"
            style=${inlineStyle({
              left: percent(bar.start),
              width: percent(bar.size),
              ...(bar.color ? { 'background-color': bar.color } : {}),
            })}
          ></span>`
        : nothing}
      ${cf.scale !== undefined
        ? html`<span class="ls-cf-meter" aria-hidden="true" style=${inlineStyle({ width: percent(cf.scale) })}></span>`
        : nothing}
      ${cf.icon
        ? html`<span class="ls-cf-icon" aria-hidden="true">${conditionalIcon(cf.icon.set, cf.icon.index)}</span>`
        : nothing}
    `;
  }

  // ─── Data Sync ──────────────────────────────────────

  private _syncData(): void {
    const oldData = this._internalData;
    const { data: newData, changedKeys } = this._incomingCells(oldData, this.data);

    this._internalData = newData;
    this._lastSyncedDataRef = this.data;
    // Changes made on this sheet can't be undone into the new data; other sheets keep theirs
    this._dropHistoryOf(this._activeSheetId);
    this._bumpGeneration(this._activeSheetId);
    this._mutationCount++;

    if (changedKeys.length > 0 && oldData.size > 0) {
      // Incremental update: preserve dep graph for unchanged cells
      this._formulaEngine.updateData(this._internalData, changedKeys);
      // Literal cells aren't recalculated by the engine: derive their display
      // from the raw value so an added or removed number format takes effect.
      for (const key of changedKeys) {
        const cell = this._internalData.get(key);
        if (cell && !cell.rawValue.startsWith('=')) {
          const evaluated = this._formulaEngine.evaluate(cell.rawValue);
          cell.displayValue = evaluated.displayValue;
          cell.type = evaluated.type;
        }
      }
      this._recalcAffected(changedKeys);
      this._applyNumberFormatsToKeys(new Set(changedKeys));
    } else {
      // Full reset: first load or complete replacement. Literals are displayed
      // from their raw value, as on every other sheet (`prepareCells`), not from
      // whatever display the caller's copy carries.
      for (const cell of this._internalData.values()) {
        if (!cell.rawValue.startsWith('=')) {
          const evaluated = this._formulaEngine.evaluate(cell.rawValue);
          cell.displayValue = evaluated.displayValue;
          cell.type = evaluated.type;
        }
      }
      this._formulaEngine.setData(this._internalData);
      this._recalcAll();
    }
  }

  /**
   * A sheet's cells replaced by a host's: copies of the stored part of each,
   * unchanged ones keeping what was computed for them, and the keys that
   * changed (added, removed, or with another value or format).
   */
  private _incomingCells(oldData: GridData, incoming: GridData): { data: GridData; changedKeys: string[] } {
    // Clone each cell so internal mutations (recalc, number formatting) never
    // leak into the caller's objects, and caller mutations never leak in.
    const newData: GridData = new Map();
    for (const [key, cell] of incoming) {
      // Spilled values are recomputed, never imported
      const stored = storedCell(cell);
      if (stored) newData.set(key, cloneCell(stored));
    }

    // Diff old vs new to collect changed keys for future targeted recalc
    const changedKeys: string[] = [];

    // Keys in new data that are different or absent in old data
    for (const [key, cell] of newData) {
      const oldCell = oldData.get(key);
      if (
        !oldCell ||
        oldCell.rawValue !== cell.rawValue ||
        !formatsEqual(oldCell.format, cell.format)
      ) {
        changedKeys.push(key);
        // What the caller's copy says it spills or holds is recomputed
        delete cell.spill;
        delete cell.array;
        delete cell.spilledFrom;
      } else {
        // Unchanged cells keep their computed values; the caller's copy may
        // carry a placeholder displayValue (e.g. '' for formulas).
        cell.displayValue = oldCell.displayValue;
        cell.type = oldCell.type;
        if (oldCell.spill) cell.spill = oldCell.spill;
        else delete cell.spill;
        if (oldCell.array) cell.array = oldCell.array;
        else delete cell.array;
        // A formatted cell that shows a spilled value still does
        if (oldCell.spilledFrom !== undefined && cell.rawValue === '') cell.spilledFrom = oldCell.spilledFrom;
      }
    }

    // Keys in old data that are absent in new data (deleted)
    for (const key of oldData.keys()) {
      if (!newData.has(key)) {
        changedKeys.push(key);
      }
    }
    return { data: newData, changedKeys };
  }

  /**
   * Whether the grid changed since `mutations` was read from `_mutationCount`,
   * counting a `data` assignment that hasn't been imported yet.
   */
  private _changedSince(mutations: number): boolean {
    return mutations !== this._mutationCount || this.data !== this._lastSyncedDataRef;
  }

  /**
   * Import a `data` assignment that Lit hasn't processed yet, so an API call
   * made right after it works on the new data instead of overwriting it.
   */
  private _syncPendingData(): void {
    if (this.data !== this._lastSyncedDataRef) this._syncData();
  }

  /**
   * Tell the engine the grid's size, which bounds spills and whole-column
   * references. Returns whether it changed.
   */
  private _syncEngineSize(): boolean {
    const resized = this._formulaEngine.setSheetSize(Math.max(1, Math.round(this.rows)), Math.max(1, Math.round(this.cols)));
    if (resized) this._fitObjects(this._activeState);
    return resized;
  }

  /** Run a recalculation within `calcBudget`, and announce when it ran out. */
  private _budgeted<T>(recalc: () => T): T {
    const budget = this._budgetMs;
    if (budget === null) return recalc();
    this._formulaEngine.setDeadline(Date.now() + budget, 'busy');
    try {
      return recalc();
    } finally {
      const stopped = this._formulaEngine.timedOut;
      this._formulaEngine.setDeadline(null);
      if (stopped) this._modeAnnouncement = this._t('calculationStopped');
    }
  }

  private _recalcAll(restoreFilters?: () => string[]): void {
    this._syncEngineSize();
    const changes = this._budgeted(() => {
      this._formulaEngine.recalculate();
      this._reapplyNumberFormats();
      this._formatOtherSheets();
      const initial = this._formulaEngine.changes;
      const filtered = restoreFilters?.();
      // One load, one budget and one event. Only subtotal readers and their dependents run again.
      if (filtered?.length && this._formulaEngine.recalculateFilters(filtered)) {
        this._formatChangedCells();
        for (const [sheet, keys] of this._formulaEngine.changes) {
          const earlier = initial.get(sheet);
          if (!earlier) initial.set(sheet, keys);
          else for (const key of keys) earlier.add(key);
        }
      }
      return initial;
    });
    this._contentChanged();
    this._nameRanges = null;
    this._emitRecalculate(changes);
  }

  /** Notify host listeners after recalculation, with changed keys per sheet id. */
  private _emitRecalculate(bySheet = this._formulaEngine.changes): void {
    const changes: Record<string, string[]> = {};
    for (const [name, keys] of bySheet) {
      if (keys.size === 0) continue;
      const state = this._findSheet(name);
      if (state) changes[state.uid] = [...keys];
    }
    this.dispatchEvent(
      new CustomEvent<RecalculateDetail>('recalculate', {
        detail: { changes },
        bubbles: true,
        composed: true,
      })
    );
  }

  /** Apply number formats to the cells of other sheets that the last recalculation changed. */
  private _formatOtherSheets(): void {
    if (this._sheets.length === 1) return;
    const active = this._activeState.name;
    for (const [name, keys] of this._formulaEngine.changes) {
      if (name === active) continue;
      const data = this._findSheet(name)?.data;
      if (!data) continue;
      for (const key of keys) {
        const cell = data.get(key);
        if (cell) applyDisplay(this._formulaEngine, key, cell, name);
      }
    }
  }

  /** `_recalcAffected()` for cells of any sheet. */
  private _recalcAffectedOn(state: SheetState, changedKeys: string[]): void {
    if (this._isShown(state)) {
      this._recalcAffected(changedKeys);
      return;
    }
    this._budgeted(() => this._formulaEngine.recalculateAffected(changedKeys, state.name));
    this._formatChangedCells();
    this._emitRecalculate();
  }

  private _formatChangedCells(): void {
    const shown = this._formulaEngine.changes.get(this._activeState.name);
    if (shown) {
      this._applyNumberFormatsToKeys(shown);
      this._contentChanged(shown);
    }
    this._formatOtherSheets();
  }

  private _recalcAffected(changedKeys: string[]): void {
    if (this._syncEngineSize()) {
      // The size bounds every spill and whole-column reference
      this._formulaEngine.updateData(this._internalData, changedKeys);
      this._recalcAll();
      return;
    }
    const changed = this._budgeted(() => this._formulaEngine.recalculateAffected(changedKeys));
    this._applyNumberFormatsToKeys(changed);
    this._formatOtherSheets();
    // Conditional formats follow the values: the written cells and every formula that changed with them
    this._contentChanged(changedKeys);
    this._contentChanged(changed);
    this._emitRecalculate();
  }

  /** Re-apply number formatting to all cells that have a numberFormat */
  private _reapplyNumberFormats(): void {
    for (const [key, cell] of this._internalData) {
      this._applyNumberFormatToCell(key, cell);
    }
  }

  /** Re-apply number formatting only to the given set of cell keys */
  private _applyNumberFormatsToKeys(keys: Set<string>): void {
    for (const key of keys) {
      const cell = this._internalData.get(key);
      if (cell) {
        this._applyNumberFormatToCell(key, cell);
      }
    }
  }

  /** Apply number formatting to a single cell using rawValue for robustness */
  private _applyNumberFormatToCell(key: string, cell: CellData): void {
    applyDisplay(this._formulaEngine, key, cell);
  }

  // ─── Cell Access ────────────────────────────────────

  private _getCell(row: number, col: number): CellData | undefined {
    return this._internalData.get(cellKey(row, col));
  }

  /** The text a cell shows the reader (localised; `displayValue` stays canonical). */
  private _getCellDisplay(row: number, col: number): string {
    const key = cellKey(row, col);
    return this._shownText(key, this._internalData.get(key));
  }

  // ─── Localisation ───────────────────────────────────

  private _l10nMemo: { locale: string | undefined; strings: SpreadsheetStringsOverride | undefined; value: Localization } | null =
    null;

  /** The resolved localisation: locale, messages, and whether a locale was set at all. */
  private get _l10n(): Localization {
    const memo = this._l10nMemo;
    if (memo && memo.locale === this.locale && memo.strings === this.strings) return memo.value;
    const value = resolveLocalization(this.locale, this.strings);
    this._l10nMemo = { locale: this.locale, strings: this.strings, value };
    return value;
  }

  /** The reader's locale; null when none is set, so text is canonical as before localisation. */
  private get _loc(): LocaleDefinition | null {
    const l10n = this._l10n;
    return l10n.explicit ? l10n.locale : null;
  }

  /** One of the grid's own messages, in the grid's language. */
  private _t(key: keyof GridStrings, params?: MessageParams): string {
    const l10n = this._l10n;
    return l10n.t(l10n.strings.grid[key], params);
  }

  /** A message about co-editing (`collab` namespace), in the grid's language. */
  private _tc(key: keyof CollabStrings, params?: MessageParams): string {
    const l10n = this._l10n;
    return l10n.t(l10n.strings.collab[key], params);
  }

  /**
   * What `cell` shows the reader: its canonical `displayValue`, or with a
   * locale, its numbers, dates and values in that locale (`1.234,5`, `%15`).
   * Every place that shows a cell's value to the user goes through here.
   */
  private _shownText(key: string, cell: CellData | undefined, sheet?: string): string {
    if (!cell) return '';
    const locale = this._loc;
    if (cell.displayValue === '' || (!locale && !hasTextFormat(cell))) return cell.displayValue;
    return displayText(this._formulaEngine, key, cell, sheet, { locale: locale ?? undefined });
  }

  /** A canonical number as the reader writes it, ungrouped (`1.5` → tr `1,5`). */
  private _localNumber(text: string): string {
    const locale = this._loc;
    return locale ? text.replace('.', locale.number.decimal) : text;
  }

  /** A text order for user sorts and the filter menu: the reader's collator, or the browser's without a locale. */
  private _userTextOrder(): Intl.Collator | undefined {
    const locale = this._loc;
    if (!locale) return undefined;
    if (this._collator?.tag !== locale.tag) {
      this._collator = { tag: locale.tag, collator: new Intl.Collator(locale.tag, { sensitivity: 'accent' }) };
    }
    return this._collator.collator;
  }

  private _collator: { tag: string; collator: Intl.Collator } | null = null;
  /** `locale` or `strings` changed: `locale-change` is fired after the update */
  private _localeChanged = false;

  /**
   * The text a cell shows, as the reader sees it (`getData()` and
   * `displayValue` stay canonical): `1.234,5` for a number in `tr-TR`.
   *
   * @param cellId - Cell key (`"row:col"`) on the shown sheet
   */
  getShownText(cellId: string): string {
    return this._shownText(cellId, this._internalData.get(cellId));
  }

  /**
   * A canonical formula as the reader writes it: `=SUM(A1,1.5)` is
   * `=SUM(A1;1,5)` in `tr-TR`. Unchanged without a locale or in en-US.
   */
  toLocalFormula(formula: string): string {
    const locale = this._loc;
    return locale ? localizeFormula(formula, locale) : formula;
  }

  /**
   * Formula text written in the reader's locale as the canonical formula to
   * store: `=SUM(A1;1,5)` is `=SUM(A1,1.5)` in `tr-TR`. Never throws.
   */
  toCanonicalFormula(text: string): string {
    const locale = this._loc;
    return locale ? canonicalizeFormula(text, locale).text : text;
  }

  private _getActiveCellKey(): string {
    const { row, col } = this._selection.activeCell;
    return cellKey(row, col);
  }

  private _getActiveCellRef(): string {
    return coordToRef(this._selection.activeCell);
  }

  private _applyRawValueByString(
    key: string, rawValue: string, state: SheetState = this._activeState, target = this._sheetCells(state)
  ): void {
    const existing = this._sheetCells(state).get(key);
    if (rawValue === '') {
      if (existing && keepsEmptyCell(existing)) {
        target.set(key, { rawValue: '', displayValue: '', type: 'text', ...keptCellFlags(existing) });
      } else {
        target.delete(key);
      }
      return;
    }
    const sheet = this._isShown(state) ? undefined : state.name;
    // Leave the previous result for the engine's change comparison. A formula
    // must not run (even for number formatting) until all its inputs are in place.
    const formula = rawValue.startsWith('=');
    // A key would invalidate the live cell during staging. Recalculation removes
    // old dependencies and cached results when the literal is committed.
    const result = formula ? existing : this._formulaEngine.evaluate(rawValue);
    const cell: CellData = {
      rawValue,
      displayValue: result?.displayValue ?? '',
      type: result?.type ?? 'text',
      ...(existing && keptCellFlags(existing)),
    };
    // The engine compares plain results. A formatted number (e.g. the year
    // "2023") may match the new plain result even though its display must change.
    if (formula && cell.type === 'number' && cell.format?.numberFormat) cell.displayValue = '';
    if (!formula) applyDisplay(this._formulaEngine, key, cell, sheet);
    target.set(key, cell);
  }

  private _snapshotSelection(): SelectionSnapshot {
    return {
      anchor: { ...this._selection.anchor },
      head: { ...this._selection.head },
      active: this._selection.activeOverride,
    };
  }

  private _restoreSelection(snapshot: SelectionSnapshot, beforeNotify?: () => void, focus = true): void {
    this._selection.setSelection(snapshot.anchor, snapshot.head, snapshot.active);
    const active = this._selection.activeCell;
    if (this._isRowHidden(active.row)) {
      // The active cell must be on a visible row (it holds the focus)
      const cell = { row: this._nearestVisibleRow(active.row), col: active.col };
      this._selection.setSelection(cell, cell, null);
    }
    beforeNotify?.();
    this._dispatchSelectionChange();
    // A change made from outside (a toolbar, the page's own buttons) leaves the focus there
    if (focus) this._focusCellUnlessOutside();
  }

  /**
   * The element that has the keyboard focus, if it is outside this component:
   * a toolbar button, a control of the page. Null when the focus is in the
   * grid (or one of its parts) or nowhere.
   */
  private _focusedOutside(): HTMLElement | null {
    let active = document.activeElement as HTMLElement | null;
    while (active?.shadowRoot?.activeElement) active = active.shadowRoot.activeElement as HTMLElement;
    if (!active || active === document.body || active === document.documentElement) return null;
    return this._isInside(active) ? null : active;
  }

  /** Whether a node is part of this component, through any number of shadow roots. */
  private _isInside(node: Node | null): boolean {
    for (let n = node; n; n = n.parentNode ?? (n as ShadowRoot).host ?? null) {
      if (n === this) return true;
    }
    return false;
  }

  /** Focus the active cell after the update, unless the focus is (or is going) outside the grid. */
  private _focusCellUnlessOutside(): void {
    this.updateComplete.then(() => {
      if (!this._focusLeaving && !this._focusedOutside()) this._focusActiveCell();
    });
  }

  /**
   * After a dialog closes: focus what opened it, if that was outside the grid
   * (a toolbar button), otherwise the active cell.
   */
  private _returnFocus(): void {
    const opener = this._dialogOpener;
    this._dialogOpener = null;
    this.updateComplete.then(() => {
      if (opener?.isConnected) opener.focus();
      else this._focusActiveCell();
    });
  }

  private _buildCommandBatch(
    updates: Array<{ id: string; value: string }>,
    operation: DataChangeOperation,
    selectionBefore: SelectionSnapshot,
    selectionAfter: SelectionSnapshot
  ): CommandBatch | null {
    const deltas: CellDelta[] = [];

    for (const update of updates) {
      const before = this._internalData.get(update.id)?.rawValue ?? '';
      const after = update.value;
      if (before !== after) {
        deltas.push({ id: update.id, before, after });
      }
    }

    if (deltas.length === 0) {
      return null;
    }

    return {
      deltas,
      selectionBefore,
      selectionAfter,
      operation,
    };
  }

  /**
   * Build a batch that writes values and, optionally, formats. Cells whose
   * value and format would both be unchanged are skipped.
   */
  private _buildCellBatch(
    updates: CellUpdate[],
    operation: DataChangeOperation,
    selection: SelectionSnapshot
  ): CommandBatch | null {
    const deltas: CellDelta[] = [];
    for (const update of updates) {
      const existing = this._internalData.get(update.id);
      const before = existing?.rawValue ?? '';
      const delta: CellDelta = { id: update.id, before, after: update.value };
      if (update.format !== undefined) {
        const formatAfter = update.format && Object.keys(update.format).length > 0
          ? { ...update.format }
          : undefined;
        if (!formatsEqual(existing?.format, formatAfter)) {
          delta.formatBefore = existing?.format ? { ...existing.format } : undefined;
          delta.formatAfter = formatAfter;
        }
      }
      if (before !== update.value || 'formatAfter' in delta) {
        deltas.push(delta);
      }
    }
    if (deltas.length === 0) return null;
    return { deltas, selectionBefore: selection, selectionAfter: selection, operation };
  }

  /**
   * Execute and record a user batch. Large batches are applied in chunks
   * across animation frames so the UI stays responsive.
   */
  private async _runUserBatch(batch: CommandBatch): Promise<void> {
    if (batch.deltas.length <= Y11nSpreadsheet.PASTE_CHUNK_SIZE) {
      this._executeUserBatch(batch);
      return;
    }
    return this._whilePending(this._runProgressive(batch));
  }

  private async _runProgressive(whole: CommandBatch): Promise<void> {
    const { rest, steps } = this._divertEdit(whole);
    const batch = rest ?? { ...whole, deltas: [] };
    let done = false;
    this._pasteInProgress = true;
    batch.sheetId = this._activeSheetId;
    const generation = this._generationOf(batch.sheetId);
    const count = this._transactionCount;
    try {
      if (await this._applyBatchProgressive(batch)) {
        this._tagBatch(batch, count);
        if (rest) this._pushHistory(batch, generation);
        done = true;
      }
    } finally {
      this._pasteInProgress = false;
      if (done) this._afterUserEdit(rest, steps);
      // Remote changes that arrived meanwhile
      this._flushRemoteQueue();
      // A formula bar commit made meanwhile
      const waiting = this._barCommitAfterPaste;
      this._barCommitAfterPaste = null;
      if (waiting && !this._applyFormulaBarCommit(waiting)) {
        this.shadowRoot?.querySelector<Y11nFormulaBar>('y11n-formula-bar')?.resetDraft();
      }
    }
  }

  /**
   * Record a batch for undo, unless the data was replaced (which clears the
   * history) since `generation` was captured, before the batch was applied.
   */
  private _pushHistory(batch: CommandBatch, generation: number): void {
    batch.sheetId ??= this._activeSheetId;
    if (generation !== this._generationOf(batch.sheetId)) return;
    this._undoStack.push(batch);
    this._redoStack = [];
    if (this._undoStack.length > this._maxHistory) {
      this._undoStack.shift();
    }
    // `history-change` is fired from updated()
    this.requestUpdate();
  }

  private _finalizeBatch(
    batch: CommandBatch,
    source: ChangeSource,
    valueSide: 'before' | 'after'
  ): void {
    // Both recalculate and selection-change listeners must see the final selection and results.
    const selection = valueSide === 'after' ? batch.selectionAfter : batch.selectionBefore;
    this._restoreSelection(selection, () => this._recalcAffected(batch.deltas.map((d) => d.id)));
    const state = this._activeState;
    if (this._emitsFor(state, source)) {
      const other = valueSide === 'after' ? 'before' : 'after';
      this._emit(this._cellOps(batch, valueSide, state), source, this._cellOps(batch, other, state));
    }

    const shouldEmitDataChange = source !== 'user' || batch.operation !== 'edit';
    if (shouldEmitDataChange) {
      this._dispatchDataChange({
        updates: batch.deltas.map((delta) => ({ id: delta.id, value: delta[valueSide] })),
        source,
        operation: batch.operation,
      });
    }

    this.requestUpdate();
  }

  /** The `setCells` operation that writes one side of a batch's cell deltas (none when nothing is written). */
  private _cellOps(batch: CommandBatch, side: 'before' | 'after', state: SheetState): Operation[] {
    const formatKey = side === 'after' ? 'formatAfter' : 'formatBefore';
    const writes = new Map<string, CellWrite>();
    for (const delta of batch.deltas) {
      const write: CellWrite = { key: delta.id };
      if (delta.before !== delta.after) write.value = delta[side];
      // Where the grid writes a format (`_applyBatch()` / `_revertBatch()`), the whole of it
      if (formatKey in delta) {
        const format = delta[formatKey];
        write.format = format && Object.keys(format).length > 0 ? (JSON.parse(JSON.stringify(format)) as CellFormat) : null;
      }
      if (write.value === undefined && write.format === undefined) continue;
      // A key written twice: as the grid applies them, in order
      writes.set(delta.id, { ...writes.get(delta.id), ...write });
    }
    return writes.size > 0 ? [{ type: 'setCells', sheet: state.uid, cells: [...writes.values()] }] : [];
  }

  /** Whether a change of a sheet is emitted: not a remote one, and not one of a local sheet's content. */
  private _emitsFor(state: SheetState, source: string): boolean {
    return source !== 'remote' && !state.local;
  }

  /** Fire `operation` for a change made here (never for a remote one). */
  private _emit(ops: Operation[], source: TransactionSource, inverse?: Operation[]): void {
    // While a command runs, what its operations change goes out as one transaction afterwards
    if (ops.length === 0 || source === 'remote' || this._heldEvents) return;
    if (this._writtenSince) for (const field of writtenFields(ops).keys()) this._writtenSince.add(field);
    if (this._swallowEmit) {
      this._swallowEmit = false;
      return;
    }
    const transaction: Transaction = {
      id: `${this._clientId}:${++this._transactionCount}`,
      ops,
      sequenced: ops.some(isSequenced),
      source,
      applied: true,
    };
    const detail: OperationDetail = { transaction };
    if (inverse && inverse.length > 0 && !transaction.sequenced) {
      detail.inverse = inverse;
      this._inverses.set(transaction.id, inverse);
      // Kept for a refusal, which comes soon after or not at all
      if (this._inverses.size > 500) this._inverses.delete(this._inverses.keys().next().value!);
    }
    this.dispatchEvent(new CustomEvent<OperationDetail>('operation', { detail, bubbles: true, composed: true }));
  }

  /**
   * Emit a row/column change or a sort, followed by what replaying it with
   * `applyOperations()` on the workbook as it was would not give the same way:
   * cells an undone deletion brings back, widths of columns it restores,
   * formulas it restores where a replayed change leaves `#REF!`. So another
   * grid always ends up with what this one has.
   */
  private _emitStructural(before: Workbook, op: Operation, source: TransactionSource): void {
    const ops: Operation[] = [op];
    const replayed = applyOperations(before, { id: 'local:0', ops: [op], sequenced: true, source, applied: true });
    ops.push(...diffWorkbooks(replayed, this._workbookSnapshot()));
    this._emit(ops, source);
  }

  /** Whether a batch only changes the view (column widths, the filter, conditional formats), not the data. */
  private _isViewBatch(batch: CommandBatch): boolean {
    return !!batch.widths || ((!!batch.filter || !!batch.conditional) && !batch.structure);
  }

  private _applyBatch(batch: CommandBatch, source: ChangeSource): void {
    // Column widths and filters are views, not data: they must not make pending writes look stale
    if (!this._isViewBatch(batch)) this._mutationCount++;
    if (batch.structure) {
      this._applyStructureBatch(batch, 'after', source);
      return;
    }
    if (batch.sort) {
      this._applySortBatch(batch, 'after', source);
      return;
    }
    if (batch.widths) {
      this._applyWidthBatch(batch, 'after', source);
      return;
    }
    if (batch.filter) {
      this._applyFilterBatch(batch, 'after', source);
      return;
    }
    if (batch.conditional) {
      this._applyConditionalBatch(batch, 'after', source);
      return;
    }
    for (const delta of batch.deltas) {
      this._applyRawValueByString(delta.id, delta.after);
      if ('formatAfter' in delta) {
        this._applyCellFormat(delta.id, delta.formatAfter);
      }
    }
    this._lastSyncedDataRef = this.data;
    this._finalizeBatch(batch, source, 'after');
  }

  private _revertBatch(batch: CommandBatch): void {
    if (!this._isViewBatch(batch)) this._mutationCount++;
    if (batch.structure) {
      this._applyStructureBatch(batch, 'before', 'undo');
      return;
    }
    if (batch.sort) {
      this._applySortBatch(batch, 'before', 'undo');
      return;
    }
    if (batch.widths) {
      this._applyWidthBatch(batch, 'before', 'undo');
      return;
    }
    if (batch.filter) {
      this._applyFilterBatch(batch, 'before', 'undo');
      return;
    }
    if (batch.conditional) {
      this._applyConditionalBatch(batch, 'before', 'undo');
      return;
    }
    for (const delta of batch.deltas) {
      this._applyRawValueByString(delta.id, delta.before);
      if ('formatBefore' in delta) {
        this._applyCellFormat(delta.id, delta.formatBefore);
      }
    }
    this._lastSyncedDataRef = this.data;
    this._finalizeBatch(batch, 'undo', 'before');
  }

  /** Low-level: set or remove format on a cell */
  private _applyCellFormat(
    cellId: string, format: CellFormat | undefined, state: SheetState = this._activeState, data = this._sheetCells(state)
  ): void {
    let cell = data.get(cellId);
    if (!cell) {
      // Create an empty cell to hold the format
      cell = { rawValue: '', displayValue: '', type: 'text' };
      data.set(cellId, cell);
    }
    if (format && Object.keys(format).length > 0) {
      cell.format = format;
    } else {
      delete cell.format;
      // Remove empty cells
      if (cell.rawValue === '' && !keepsEmptyCell(cell) && cell.spilledFrom === undefined) {
        data.delete(cellId);
        return;
      }
    }
    // A numeric result never has an empty plain display. Force recalculation
    // to reapply a changed format without masking a change from number to text.
    if (cell.rawValue.startsWith('=') && cell.type === 'number') {
      cell.displayValue = '';
    } else if (cell.type === 'number') {
      cell.displayValue = displayText(this._formulaEngine, cellId, cell, this._isShown(state) ? undefined : state.name);
    }
  }

  private _executeUserBatch(batch: CommandBatch): void {
    const { rest, steps } = this._divertEdit(batch);
    if (rest) this._commitBatch(rest, 'user');
    this._afterUserEdit(rest, steps);
  }

  /** Take what needs a command of its own (a table's header) out of a user's batch. */
  private _divertEdit(batch: CommandBatch): { rest: CommandBatch | null; steps: Step[] } {
    const edit: UserEdit = { sheet: this._activeState.uid, deltas: batch.deltas, operation: batch.operation };
    const steps = this._extensions.divert(edit);
    const rest = steps.length === 0 && edit.deltas === batch.deltas ? batch : { ...batch, deltas: edit.deltas };
    return { rest: rest.deltas.length > 0 ? rest : null, steps };
  }

  /** The commands a user's batch turned into, and those that follow from it (a table grows). */
  private _afterUserEdit(rest: CommandBatch | null, diverted: Step[]): void {
    this._runSteps(diverted, true);
    if (rest) this._runSteps(this._extensions.committed({ sheet: this._activeState.uid, deltas: rest.deltas, operation: rest.operation }));
  }

  /**
   * Record a batch for undo, then apply it. Recording first keeps the history
   * in order when a listener of the events fired while applying makes a
   * change of its own (say, re-sorting on every `data-change`): that change
   * is recorded after this one, so undo reverts them in the right order. If a
   * listener replaces the data instead, the history is cleared with it.
   */
  private _commitBatch(batch: CommandBatch, source: ChangeSource): void {
    this._pushHistory(batch, this._generationOf(batch.sheetId ?? this._activeSheetId));
    const count = this._transactionCount;
    this._applyBatch(batch, source);
    this._tagBatch(batch, count);
  }

  private _commitRawValue(
    key: string,
    newValue: string,
    options: { validate?: boolean; format?: CellFormat | null } = {}
  ): boolean {
    const oldCell = this._internalData.get(key);
    const oldValue = oldCell?.rawValue ?? '';
    const selection = this._snapshotSelection();
    const batch =
      options.format !== undefined
        ? this._buildCellBatch([{ id: key, value: newValue, format: options.format }], 'edit', selection)
        : newValue === oldValue
          ? null
          : this._buildCommandBatch([{ id: key, value: newValue }], 'edit', selection, selection);

    const vetted = batch && this._vetUserBatch(batch, options);
    if (!vetted) return false;
    this._executeUserBatch(vetted);
    // Unchanged when it became a proposal that waits for the server
    const value = this._internalData.get(key)?.rawValue ?? '';
    if (value !== oldValue || options.format !== undefined) this._dispatchCellChange({ cellId: key, value, oldValue });
    return true;
  }

  // ─── Read-only cells, validation, before-change ─────

  /**
   * Whether the user cannot change a cell of the sheet being shown: it is
   * marked read-only (`CellData.readOnly`), or its sheet is protected and the
   * cell, stored or not, is not `unlocked`. Every user change to cells asks
   * this; programmatic calls don't.
   */
  private _isCellLocked(key: string): boolean {
    return this._isLockedOn(this._activeState, key);
  }

  /** `_isCellLocked()` for any sheet. */
  private _isLockedOn(state: SheetState, key: string): boolean {
    const cell = this._sheetCells(state).get(key);
    return cell?.readOnly === true || (state.protection !== null && cell?.unlocked !== true);
  }

  /** A sheet's cells: the component's own map for the sheet being shown. */
  private _sheetCells(state: SheetState): GridData {
    return state.id === this._activeSheetId ? this._internalData : state.data;
  }

  /**
   * Refuse a user action because the sheet being shown is protected, saying
   * so: `Cannot insert rows: Sheet1 is protected`. False when it is not.
   */
  private _refuseOnProtectedSheet(what: keyof GridStrings): boolean {
    const state = this._activeState;
    if (state.protection === null) return false;
    this._modeAnnouncement = this._t('refusedSheetProtected', { refusal: this._t(what), sheet: state.name });
    return true;
  }

  /**
   * Whether undoing or redoing a batch would change what its sheet's
   * protection locks: a locked cell, rows or columns, the conditional-format
   * rules, or a filter that is not allowed. Says so when it does.
   */
  private _refuseHistoryStep(batch: CommandBatch, what: 'undo' | 'redo'): boolean {
    const state = this._protectedSheetOf(batch);
    if (!state) return false;
    this._modeAnnouncement = this._t('refusedSheetProtected', {
      refusal: this._t(what === 'undo' ? 'cannotUndo' : 'cannotRedo'),
      sheet: state.name,
    });
    return true;
  }

  /** The sheet whose protection keeps a batch from being undone or redone, or null when nothing does. */
  private _protectedSheetOf(batch: CommandBatch): SheetState | null {
    const state = batch.sheetId === undefined ? this._activeState : this._sheets.find((s) => s.id === batch.sheetId);
    const protection = state?.protection;
    if (!state || !protection) return null;
    const locked = (id: string) => this._isLockedOn(state, id);
    const allowed =
      !batch.structure &&
      !batch.commands &&
      !batch.conditional &&
      (!batch.filter || protection.allowFilter !== false) &&
      !batch.sort?.cells.some((c) => locked(c.id)) &&
      !batch.deltas.some((d) => locked(d.id));
    return allowed ? null : state;
  }

  /**
   * On a protected sheet: whether the selection has a cell the user can
   * change, leaving out rows hidden by the filter (which user changes skip).
   * Only stored cells can be unlocked, so a selection larger than the stored
   * cells is checked through those.
   */
  private _selectionHasUnlockedCell(): boolean {
    const { start, end } = this._selection.range;
    const area = (end.row - start.row + 1) * (end.col - start.col + 1);
    if (area > this._internalData.size) {
      for (const [key, cell] of this._internalData) {
        if (cell.unlocked !== true || cell.readOnly) continue;
        const { row, col } = parseKey(key);
        if (row >= start.row && row <= end.row && col >= start.col && col <= end.col && !this._isRowHidden(row)) {
          return true;
        }
      }
      return false;
    }
    for (const r of this._visibleRowsBetween(start.row, end.row)) {
      for (let c = start.col; c <= end.col; c++) {
        if (!this._isCellLocked(cellKey(r, c))) return true;
      }
    }
    return false;
  }

  /** Refuse a user filter change on a protected sheet that does not allow filtering, saying so. */
  private _refuseFilter(): boolean {
    return this._activeState.protection?.allowFilter === false && this._refuseOnProtectedSheet('cannotFilter');
  }

  /** What to say when the user tries to change a locked cell. */
  private _lockedCellMessage(key: string): string {
    const ref = coordToRef(parseKey(key));
    const state = this._activeState;
    return state.protection !== null && !this._internalData.get(key)?.readOnly
      ? this._t('cellLocked', { ref, sheet: state.name })
      : this._t('cellReadOnly', { ref });
  }

  /**
   * Whether a protected sheet being shown has a cell the user can change, for
   * the grid's `aria-readonly`. Cached: it scans the stored cells.
   */
  private _hasUnlockedCell(): boolean {
    const key = `${this._activeSheetId}:${this._mutationCount}:${this._protectionRevision}`;
    if (this._unlockedCache?.key !== key) {
      let value = false;
      for (const cell of this._internalData.values()) {
        if (cell.unlocked === true && !cell.readOnly) {
          value = true;
          break;
        }
      }
      this._unlockedCache = { key, value };
    }
    return this._unlockedCache.value;
  }

  /** After a sheet's protection or unlocked cells changed: an edit of a cell that is now locked ends. */
  private _afterProtectionChange(state: SheetState): void {
    this._protectionRevision++;
    if (
      this._isEditing &&
      this._editSheetId === state.id &&
      this._editingCellKey !== null &&
      this._isLockedOn(state, this._editingCellKey)
    ) {
      this._exitRefMode();
      this._cancelEdit();
    }
    if (state.id === this._activeSheetId && state.protection?.allowFilter === false) this._closeFilterMenu(false);
    this.requestUpdate();
  }

  private _dispatchProtectionChange(
    detail: Omit<ProtectionChangeDetail, 'structureProtected'>
  ): void {
    this.dispatchEvent(
      new CustomEvent<ProtectionChangeDetail>('protection-change', {
        detail: {
          ...detail,
          protection: detail.protection && { ...detail.protection },
          structureProtected: this._structureProtected,
        },
        bubbles: true,
        composed: true,
      })
    );
  }

  private _ruleAt(row: number, col: number): InputRule | undefined {
    if (!this._inputRules.length) return undefined;
    const sheet = this._activeState.uid;
    return this._inputRules.find(rule => {
      const { start, end } = rule.range;
      return rule.sheet === sheet && row >= start.row && row <= end.row && col >= start.col && col <= end.col;
    });
  }

  private _ruleFor(key: string): InputRule | null {
    if (!this._inputRules.length) return null;
    const { row, col } = parseKey(key);
    return this._ruleAt(row, col) ?? null;
  }

  /** Run the first matching range rule, then the host's validator. */
  private _validate(cellId: string, value: string, rule = this._ruleFor(cellId)): string | null {
    if (value === '') return null;
    if (rule) {
      const message = ruleError(rule, value, this._l10n);
      if (message) return message;
    }
    if (!this.validateCell) return null;
    try {
      const result = this.validateCell(cellId, value);
      return typeof result === 'string' && result !== '' ? result : null;
    } catch (err) {
      console.error('y11n-spreadsheet: validateCell threw', err);
      return this._t('invalidValueFallback');
    }
  }

  private _announceSkipped(locked: number, errors: ValidationErrorDetail['errors']): void {
    const parts: string[] = [];
    const state = this._activeState;
    if (locked > 0 && state.protection !== null) {
      parts.push(this._t('skippedLocked', { count: locked, sheet: state.name }));
    } else if (locked > 0) {
      parts.push(this._t('skippedReadOnly', { count: locked }));
    }
    if (errors.length === 1) {
      parts.push(this._t('invalidValue', { message: errors[0].message }));
    } else if (errors.length > 1) {
      parts.push(this._t('valuesRejected', { count: errors.length, message: errors[0].message }));
    }
    if (parts.length > 0) this._modeAnnouncement = parts.join('. ');
  }

  /**
   * Prepare a user batch for applying: drop read-only cells and values that
   * validation rejects, then fire the cancelable `before-change` event
   * and apply the host's rewrites. Returns null when nothing is left to apply.
   */
  private _vetUserBatch(
    batch: CommandBatch,
    options: { validate?: boolean; validatedCell?: string } = {}
  ): CommandBatch | null {
    const { validate = true } = options;
    // Re-checked here because async operations (paste, cut) await the
    // clipboard between their initial checks and applying.
    if (this.readOnly || this._pasteInProgress) return null;
    // Validators and event listeners may change the grid; if they do, the
    // batch's before-values are stale and it must not be applied.
    const mutations = this._mutationCount;
    const stale = () => {
      if (!this._changedSince(mutations)) return false;
      this._modeAnnouncement = this._t('changeStale');
      return true;
    };
    let locked = 0;
    const errors: ValidationErrorDetail['errors'] = [];
    let deltas = batch.deltas.filter((d) => {
      if (this._isCellLocked(d.id)) {
        locked++;
        return false;
      }
      if (validate && d.id !== options.validatedCell && d.after !== '' && d.after !== d.before) {
        const rule = this._ruleFor(d.id);
        // An internal copy or fill can bring a plain number such as 0012.
        // Formula-shaped values are already in storage form. Never encode them twice.
        if (rule?.type === 'list' && !d.after.startsWith('=')) {
          d.after = rule.literals.get(d.after) ?? d.after;
        }
        const message = this._validate(d.id, d.after, rule);
        if (message) {
          errors.push({ cellId: d.id, value: d.after, message });
          return false;
        }
      }
      return true;
    });

    if (errors.length > 0) this._dispatchValidationError({ errors, operation: batch.operation });
    this._announceSkipped(locked, errors);
    if (stale() || deltas.length === 0) return null;

    if (batch.operation !== 'format') {
      const changes: ProposedChange[] = deltas.map((d) => ({
        cellId: d.id,
        value: d.after,
        oldValue: d.before,
      }));
      const detail: BeforeChangeDetail = { changes, operation: batch.operation };
      const event = new CustomEvent<BeforeChangeDetail>('before-change', {
        detail,
        bubbles: true,
        composed: true,
        cancelable: true,
      });
      if (!this.dispatchEvent(event)) {
        this._modeAnnouncement = this._t('changeCancelled');
        return null;
      }
      if (stale()) return null;
      // Apply the host's edits to the list: rewritten values and removed cells
      const finalValues = new Map<string, string>();
      for (const change of Array.isArray(detail.changes) ? detail.changes : []) {
        if (change && typeof change.cellId === 'string') {
          finalValues.set(change.cellId, String(change.value ?? ''));
        }
      }
      deltas = deltas.flatMap((d) => {
        const after = finalValues.get(d.id);
        if (after === undefined) return [];
        if (after === d.before && !('formatAfter' in d)) return [];
        return [{ ...d, after }];
      });
      if (deltas.length === 0) return null;
    }

    return { ...batch, deltas };
  }

  // ─── Row / Column Insertion and Deletion ────────────

  /**
   * Insert or delete rows/columns as one undoable step. Programmatic calls
   * throw a RangeError for out-of-range arguments; user-initiated ones are
   * pre-checked by the caller and can be vetoed via `before-structure-change`.
   */
  private _changeStructure(change: StructureChange, source: 'user' | 'programmatic', done?: () => void): boolean {
    const { axis, kind, index, count } = change;
    const size = axis === 'row' ? this.rows : this.cols;
    const noun = axis === 'row' ? 'row' : 'column';
    if (!Number.isInteger(index) || !Number.isInteger(count) || index < 0 || count < 1) {
      throw new RangeError(`${kind} ${noun}s: index must be a non-negative integer and count a positive integer`);
    }
    if (kind === 'insert' ? index > size : index + count > size) {
      throw new RangeError(`${kind} ${noun}s: ${index}+${count} is outside the grid (${size} ${noun}s)`);
    }
    if (kind === 'delete' && count >= size) {
      throw new RangeError(`delete ${noun}s: at least one ${noun} must remain`);
    }
    if (this._pasteInProgress) return false;
    // Import a pending data assignment first, so the edit commits into it
    this._syncPendingData();
    if (this._isEditing) this._commitEdit();

    if (source === 'user') {
      if (this.readOnly) return false;
      if (this._refuseOnProtectedSheet(structureRefusal(kind, axis))) return false;
      if (kind === 'delete' && this._hasLockedCellIn(change)) {
        this._modeAnnouncement = this._t(axis === 'row' ? 'deleteRowsReadOnly' : 'deleteColumnsReadOnly');
        return false;
      }
      if (kind === 'delete' && axis === 'row' && this._visibleRowsBetween(index, index + count - 1).length < count) {
        // Deleting would also delete rows the user can't see
        this._modeAnnouncement = this._t('deleteHiddenRows');
        return false;
      }
      const refusal = this._extensions.refuseStructure(change);
      if (refusal) {
        this._modeAnnouncement = refusal;
        return false;
      }
      const detail: StructureChangeDetail = { ...change, source };
      const event = new CustomEvent<StructureChangeDetail>('before-structure-change', {
        detail,
        bubbles: true,
        composed: true,
        cancelable: true,
      });
      const mutations = this._mutationCount;
      if (!this.dispatchEvent(event)) return false;
      // A listener changed (or replaced) the grid: the checks above no longer hold
      if (this._changedSince(mutations)) return false;
    }

    if (source === 'user' && this.collaborative) {
      // Sequenced: applied when the server confirms it (`confirmTransaction()`)
      return this._propose({ kind: 'structure', sheet: this._activeSheetId, change: { axis, kind, index, count }, done });
    }
    this._commitBatch(this._structureBatch(change, this._activeState, this._snapshotSelection()), source);
    if (source === 'user') this._afterStructure(change, done);
    return true;
  }

  /** After the user's row or column change: say it, and let what is on the sheet follow (a table fills its new rows). */
  private _afterStructure(change: StructureChange, done?: () => void): void {
    this._announceStructure(change);
    this._runSteps(this._extensions.restructured(change));
    done?.();
  }

  /** "Inserted rows 3 to 4", after the user's row or column change. */
  private _announceStructure(change: StructureChange): void {
    const { axis, kind, index, count } = change;
    const label = (i: number) => (axis === 'row' ? String(i + 1) : colToLetter(i));
    const key = `${kind === 'insert' ? 'inserted' : 'deleted'}${axis === 'row' ? 'Row' : 'Column'}${count === 1 ? '' : 's'}` as const;
    this._modeAnnouncement = this._t(key, { first: label(index), last: label(index + count - 1) });
  }

  /** The batch that inserts or deletes rows or columns of a sheet, shown or not. */
  private _structureBatch(change: StructureChange, state: SheetState, selectionBefore: SelectionSnapshot): CommandBatch {
    const { axis, kind, count } = change;
    const rowsBefore = this._sheetRows(state);
    const colsBefore = this._sheetCols(state);
    const delta = kind === 'insert' ? count : -count;
    const rowsAfter = axis === 'row' ? rowsBefore + delta : rowsBefore;
    const colsAfter = axis === 'col' ? colsBefore + delta : colsBefore;
    const batch: CommandBatch = {
      deltas: [],
      selectionBefore,
      selectionAfter: this._remapSelection(selectionBefore, rowsBefore, colsBefore, rowsAfter, colsAfter),
      operation: STRUCTURE_OPERATIONS[`${kind}:${axis}`],
      structure: {
        change,
        cells: this._computeStructureCells(change, state),
        rowsBefore,
        colsBefore,
        rowsAfter,
        colsAfter,
        colWidths: this._computeStructureWidths(change, state),
      },
    };
    const filter = this._sheetFilter(state);
    if (filter) batch.filter = { before: filter, after: filterAfterStructureChange(filter, change) };
    const rules = this._sheetRules(state);
    const rulesAfter = adjustRulesForStructureChange(rules, change, state.name);
    if (rulesAfter !== rules) batch.conditional = { before: rules, after: rulesAfter };
    this._addCrossSheetStructure(batch.structure!, state);
    const objects = batch.structure!.objects?.find((o) => o.sheetId === state.id);
    if (filter && batch.filter?.after && objects) {
      const range = filterOnTable(filter.range, objects.before.tables, objects.after.tables);
      if (range) batch.filter.after = { ...batch.filter.after, range };
    }
    if (objects) {
      const { cells } = batch.structure!;
      const now = this._sheetCells(state);
      const after = (row: number, col: number) => storedCell(now.get(cellKey(row, col - (col >= change.index ? change.count : 0))));
      for (const { row, col, rawValue } of insertedHeaders(objects.after.tables, change, after)) {
        const id = cellKey(row, col);
        const cell: CellData = { rawValue, displayValue: '', type: 'text' };
        const known = cells.find((c) => c.id === id);
        if (known) known.after = cell;
        else cells.push({ id, before: undefined, after: cell });
      }
    }
    return batch;
  }

  /** Custom column widths after a column insertion or deletion: they move with their columns. */
  private _computeStructureWidths(change: StructureChange, state: SheetState): StructureBatch['colWidths'] {
    const widths = this._sheetWidths(state);
    if (change.axis !== 'col' || widths.size === 0) return undefined;
    return { before: new Map(widths), after: widthsAfterStructureChange(widths, change) };
  }

  private _hasLockedCellIn(change: StructureChange): boolean {
    for (const [key, cell] of this._internalData) {
      if (!cell.readOnly) continue;
      const { row, col } = parseKey(key);
      const p = change.axis === 'row' ? row : col;
      if (p >= change.index && p < change.index + change.count) return true;
    }
    return false;
  }

  /** Before/after state of every cell a row/column insertion or deletion changes. */
  private _computeStructureCells(change: StructureChange, state: SheetState): StructureCellDelta[] {
    const { axis, kind, index, count } = change;
    const data = this._sheetCells(state);
    const next: GridData = new Map();
    for (const [key, shown] of data) {
      // Spilled values don't move: their formula does, and spills again
      const cell = storedCell(shown);
      if (!cell) continue;
      const { row, col } = parseKey(key);
      const p = axis === 'row' ? row : col;
      let moved = p;
      if (kind === 'insert') {
        if (p >= index) moved = p + count;
      } else if (p >= index + count) {
        moved = p - count;
      } else if (p >= index) {
        continue; // deleted
      }
      const copy = cloneCell(cell);
      copy.rawValue = adjustFormulaForStructureChange(cell.rawValue, change, { formulaSheet: state.name });
      next.set(axis === 'row' ? cellKey(moved, col) : cellKey(row, moved), copy);
    }

    const cells: StructureCellDelta[] = [];
    for (const id of new Set([...data.keys(), ...next.keys()])) {
      const before = storedCell(data.get(id));
      const after = next.get(id);
      if (!before && !after) continue;
      // What a deletion destroys is recorded also where what moves there is equal: undo has to put it back
      const { row, col } = parseKey(id);
      const destroyed = kind === 'delete' && shiftIndex(axis === 'row' ? row : col, change) === null;
      if (
        !destroyed &&
        before &&
        after &&
        before.rawValue === after.rawValue &&
        formatsEqual(before.format, after.format) &&
        !!before.readOnly === !!after.readOnly &&
        before.unlocked === after.unlocked
      ) {
        continue;
      }
      cells.push({ id, before: before && cloneCell(before), after });
    }
    return cells;
  }

  /**
   * Selection after a structure change: the same cells by position, clamped
   * to the new size. A selection of whole rows (or columns) stays whole.
   */
  private _remapSelection(
    snapshot: SelectionSnapshot,
    rowsBefore: number,
    colsBefore: number,
    rowsAfter: number,
    colsAfter: number
  ): SelectionSnapshot {
    const minCol = Math.min(snapshot.anchor.col, snapshot.head.col);
    const maxCol = Math.max(snapshot.anchor.col, snapshot.head.col);
    const minRow = Math.min(snapshot.anchor.row, snapshot.head.row);
    const maxRow = Math.max(snapshot.anchor.row, snapshot.head.row);
    const fullWidth = minCol === 0 && maxCol === colsBefore - 1;
    const fullHeight = minRow === 0 && maxRow === rowsBefore - 1;
    const remap = (c: CellCoord): CellCoord => ({
      row: fullHeight && c.row === rowsBefore - 1 ? rowsAfter - 1 : Math.min(c.row, rowsAfter - 1),
      col: fullWidth && c.col === colsBefore - 1 ? colsAfter - 1 : Math.min(c.col, colsAfter - 1),
    });
    return {
      anchor: remap(snapshot.anchor),
      head: remap(snapshot.head),
      active: snapshot.active
        ? { row: Math.min(snapshot.active.row, rowsAfter - 1), col: Math.min(snapshot.active.col, colsAfter - 1) }
        : null,
    };
  }

  private _applyStructureBatch(
    batch: CommandBatch,
    side: 'before' | 'after',
    source: ChangeSource,
    state: SheetState = this._activeState
  ): void {
    const shown = this._isShown(state);
    // The workbook before, to make what is emitted exact (`_emitStructural()`)
    const workbookBefore = this._emitsFor(state, source) ? this._workbookSnapshot() : null;
    const structure = batch.structure!;
    const data = this._sheetCells(state);
    for (const cell of structure.cells) {
      const value = side === 'after' ? cell.after : cell.before;
      if (value) {
        data.set(cell.id, cloneCell(value));
      } else {
        data.delete(cell.id);
      }
    }
    if (shown) this._structureRevision++;
    let movedWidths: ColumnResizeDetail['columns'] = [];
    if (structure.colWidths) {
      const from = side === 'after' ? structure.colWidths.before : structure.colWidths.after;
      const to = side === 'after' ? structure.colWidths.after : structure.colWidths.before;
      this._setSheetWidths(state, new Map(to));
      // Columns whose width changed as widths moved with their columns
      const cols = [...new Set([...from.keys(), ...to.keys()])].sort((a, b) => a - b);
      movedWidths = cols
        .filter((c) => from.get(c) !== to.get(c))
        .map((c) => ({ col: c, width: to.get(c) ?? this._cellSize.width }));
    }
    // The change as applied now: undo applies the inverse
    const { change } = structure;
    const applied: StructureChange =
      side === 'after' ? change : { ...change, kind: change.kind === 'insert' ? 'delete' : 'insert' };
    const frozenBefore = this._sheetFrozen(state);
    const frozenNext = frozenAfterStructureChange(applied.axis === 'row' ? frozenBefore.rows : frozenBefore.cols, applied);
    // A remote change moves the selection from where it is
    const selection = this._sheetSelection(state);
    const rowsWere = this._sheetRows(state);
    const colsWere = this._sheetCols(state);
    const rows = side === 'after' ? structure.rowsAfter : structure.rowsBefore;
    const cols = side === 'after' ? structure.colsAfter : structure.colsBefore;
    this._setSheetSize(state, rows, cols);
    // Store the effective counts, so a clamped value can't come back later
    const frozenRows = Math.min(applied.axis === 'row' ? frozenNext : frozenBefore.rows, rows - 1);
    const frozenCols = Math.min(applied.axis === 'col' ? frozenNext : frozenBefore.cols, cols - 1);
    this._setSheetFrozen(state, frozenRows, frozenCols);
    const frozen =
      frozenRows !== frozenBefore.rows || frozenCols !== frozenBefore.cols ? { rows: frozenRows, cols: frozenCols } : null;
    let filterMoved = false;
    if (batch.filter) {
      this._setSheetFilter(state, side === 'after' ? batch.filter.after : batch.filter.before);
      filterMoved = !this._filtersEqual(batch.filter.before, batch.filter.after);
      if (shown && this._filterMenu) this._closeFilterMenu(false);
    }
    if (batch.conditional) {
      this._setSheetRules(state, side === 'after' ? batch.conditional.after : batch.conditional.before);
    }
    if (shown) {
      this._selection.setBounds(rows, cols);
      this._lastSyncedDataRef = this.data;
    }

    // Formulas on other sheets and defined names that refer to this sheet move with it
    // Only where the formula is still the one this change wrote (or found)
    const from = side === 'after' ? 'before' : 'after';
    for (const other of structure.others ?? []) {
      const sheet = this._sheets.find((s) => s.id === other.sheetId);
      const cell = sheet && this._sheetCells(sheet).get(other.id);
      if (cell && cell.rawValue === other[from]) cell.rawValue = other[side];
    }
    for (const rules of structure.otherRules ?? []) {
      const sheet = this._sheets.find((s) => s.id === rules.sheetId);
      if (sheet && this._sheetRules(sheet) === rules[from]) this._setSheetRules(sheet, rules[side]);
    }
    for (const objects of structure.objects ?? []) {
      const sheet = this._sheets.find((s) => s.id === objects.sheetId);
      if (sheet && sheet.objects === objects[from]) this._setSheetObjects(sheet, objects[side], source);
    }
    if (structure.names) {
      const current = new Map(this._formulaEngine.getNames().map((n) => [foldCase(n.name), n]));
      for (const moved of structure.names) {
        const name = current.get(foldCase(moved.name));
        if (name && name.formula === moved[from] && name.sheet === moved.sheet) {
          this._formulaEngine.setNameFormula(name.name, moved[side]);
        }
      }
    }

    // Every reference may have moved, so rebuild the dependency graph.
    if (shown) {
      this._formulaEngine.setData(data);
    } else {
      this._formulaEngine.setData(data, state.name);
      this._formulaEngine.setSheetSize(rows, cols, state.name);
    }
    this._recalcAll();
    if (source === 'remote') this._followStructure(state, selection, applied, rowsWere, colsWere);
    else this._restoreSelection(side === 'after' ? batch.selectionAfter : batch.selectionBefore);
    if (workbookBefore) {
      const { axis, kind, index, count } = applied;
      this._emitStructural(workbookBefore, { type: 'structure', sheet: state.uid, axis, kind, index, count }, source);
    }

    if (!shown) {
      // The events below describe the sheet being shown
      if (structure.names) this._dispatchNamesChange(source);
      this.requestUpdate();
      return;
    }
    this._dispatchDataChange({
      updates: structure.cells.map((cell) => ({
        id: cell.id,
        value: (side === 'after' ? cell.after : cell.before)?.rawValue ?? '',
      })),
      source,
      operation: batch.operation,
    });
    this._dispatchStructureChange({ ...change, kind: applied.kind, source });
    if (frozen) this._dispatchFreezeChange({ ...frozen, source });
    if (filterMoved) this._dispatchFilterChange(this._filterDetail(this._filter, source));
    if (batch.conditional) this._dispatchConditionalChange(source);
    if (structure.names) this._dispatchNamesChange(source);
    if (movedWidths.length > 0) {
      // So hosts that save widths on column-resize see them move
      this.dispatchEvent(
        new CustomEvent<ColumnResizeDetail>('column-resize', {
          detail: { columns: movedWidths, source },
          bubbles: true,
          composed: true,
        })
      );
    }
    this.requestUpdate();
  }

  /**
   * After a remote row/column change: the selection moves with the cells it
   * was on (a deleted one goes to the row or column that took its place), and
   * a selection of whole rows or columns stays whole. The focus is left alone.
   */
  private _followStructure(
    state: SheetState,
    snapshot: SelectionSnapshot,
    change: StructureChange,
    rowsBefore: number,
    colsBefore: number
  ): void {
    const isRow = change.axis === 'row';
    const size = isRow ? this._sheetRows(state) : this._sheetCols(state);
    const sizeBefore = isRow ? rowsBefore : colsBefore;
    const ends = [snapshot.anchor, snapshot.head].map((c) => (isRow ? c.row : c.col));
    const whole = Math.min(...ends) === 0 && Math.max(...ends) === sizeBefore - 1;
    const move = (p: number) => Math.max(0, Math.min(shiftIndex(p, change) ?? change.index, size - 1));
    const at = (c: CellCoord, end: boolean): CellCoord => {
      const p = isRow ? c.row : c.col;
      const q = end && whole ? (p === 0 ? 0 : size - 1) : move(p);
      return isRow ? { row: q, col: c.col } : { row: c.row, col: q };
    };
    const next: SelectionSnapshot = {
      anchor: at(snapshot.anchor, true),
      head: at(snapshot.head, true),
      active: snapshot.active && at(snapshot.active, false),
    };
    if (!this._isShown(state)) {
      state.selection = next;
      return;
    }
    if (JSON.stringify(next) === JSON.stringify(snapshot)) return;
    this._selection.setSelection(next.anchor, next.head, next.active);
    const active = this._selection.activeCell;
    if (this._isRowHidden(active.row)) {
      const cell = { row: this._nearestVisibleRow(active.row), col: active.col };
      this._selection.setSelection(cell, cell, null);
    }
    this._dispatchSelectionChange();
  }

  // ─── Sorting ────────────────────────────────────────

  private _sortRange(spec: Omit<SortDetail, 'source'>, source: 'user' | 'programmatic'): boolean {
    if (this._pasteInProgress) return false;
    this._syncPendingData();
    if (this._isEditing) this._commitEdit();
    if (source === 'user' && this.readOnly) return false;

    const { range, hasHeader } = spec;
    const first = range.start.row + (hasHeader ? 1 : 0);
    // Rows hidden by the filter stay where they are: only the visible rows are sorted
    const targets = this._visibleRowsBetween(first, range.end.row);
    const skipped = range.end.row - first + 1 - targets.length;
    const order = this._computeSortOrder(targets, spec.keys);
    const moved = order.filter((src, i) => src !== targets[i]);
    if (moved.length === 0) {
      if (source === 'user') this._modeAnnouncement = this._t('alreadySorted');
      return false;
    }

    if (source === 'user') {
      const locked = moved.some((row) => {
        for (let c = range.start.col; c <= range.end.col; c++) {
          if (this._isCellLocked(cellKey(row, c))) return true;
        }
        return false;
      });
      if (locked) {
        const state = this._activeState;
        this._modeAnnouncement =
          state.protection !== null
            ? this._t('sortLockedProtected', { sheet: state.name })
            : this._t('sortReadOnly');
        return false;
      }
      // A copy, so a listener that mutates the detail can't change what is sorted
      const detail: SortDetail = {
        range: { start: { ...range.start }, end: { ...range.end } },
        keys: spec.keys.map((k) => ({ ...k })),
        hasHeader,
        source,
      };
      const event = new CustomEvent<SortDetail>('before-sort', {
        detail,
        bubbles: true,
        composed: true,
        cancelable: true,
      });
      const mutations = this._mutationCount;
      if (!this.dispatchEvent(event)) {
        this._modeAnnouncement = this._t('sortCancelled');
        return false;
      }
      if (this._changedSince(mutations)) {
        this._modeAnnouncement = this._t('sortStale');
        return false;
      }
    }

    if (source === 'user' && this.collaborative) {
      const detail = { range: { start: { ...range.start }, end: { ...range.end } }, keys: spec.keys.map((k) => ({ ...k })), hasHeader };
      return this._propose({ kind: 'sort', sheet: this._activeSheetId, spec: detail, targets, order });
    }
    const cells = this._computeSortCells(order, targets, range.start.col, range.end.col, this._activeState);
    const selection = this._snapshotSelection();
    const batch: CommandBatch = {
      deltas: [],
      selectionBefore: selection,
      selectionAfter: selection,
      operation: 'sort',
      sort: {
        detail: {
          range: { start: { ...range.start }, end: { ...range.end } },
          keys: spec.keys.map((k) => ({ ...k })),
          hasHeader,
        },
        cells,
        targets,
        order,
      },
    };
    this._commitBatch(batch, source);
    if (source === 'user') this._announceSort(spec, skipped);
    return true;
  }

  /** "Sorted A2:C9 by B, descending", after the user's sort. */
  private _announceSort(spec: Omit<SortDetail, 'source'>, skipped: number): void {
    const { range, hasHeader } = spec;
    const first = range.start.row + (hasHeader ? 1 : 0);
    const sortedRef = `${coordToRef({ row: first, col: range.start.col })}:${coordToRef(range.end)}`;
    const by = spec.keys
      .map((k) => this._t(k.direction === 'descending' ? 'sortKeyDescending' : 'sortKeyAscending', { col: colToLetter(k.col) }))
      .join(this._t('sortKeysSeparator'));
    const header = hasHeader ? this._t('sortHeaderKept', { row: range.start.row + 1 }) : '';
    const hidden = skipped > 0 ? this._t('sortHiddenNotMoved', { count: skipped }) : '';
    if (header && hidden) {
      this._modeAnnouncement = this._t('sortedWithHeaderAndHidden', { range: sortedRef, keys: by, header, hidden });
    } else if (header) {
      this._modeAnnouncement = this._t('sortedWithHeader', { range: sortedRef, keys: by, header });
    } else if (hidden) {
      this._modeAnnouncement = this._t('sortedWithHidden', { range: sortedRef, keys: by, hidden });
    } else {
      this._modeAnnouncement = this._t('sorted', { range: sortedRef, keys: by });
    }
  }

  /** Source row for each of the `targets` rows, in sorted order (stable). */
  private _computeSortOrder(targets: number[], keys: SortDetail['keys']): number[] {
    const rows: Array<{ row: number; values: SortValue[] }> = [];
    for (const row of targets) {
      rows.push({
        row,
        values: keys.map((k) => {
          const key = cellKey(row, k.col);
          return sortValueOf(this._internalData.get(key), (cell) => this._sortNumber(key, cell));
        }),
      });
    }
    // Array.prototype.sort is stable (ES2019). Text in the reader's order (their locale's collator)
    const order = this._userTextOrder();
    rows.sort((a, b) => {
      for (let i = 0; i < keys.length; i++) {
        const result = compareSortValues(a.values[i], b.values[i], keys[i].direction, order);
        if (result !== 0) return result;
      }
      return 0;
    });
    return rows.map((r) => r.row);
  }

  /** The number behind a number cell, whose display may be formatted. */
  private _sortNumber(key: string, cell: CellData): number {
    return numberFormatOf(this._formulaEngine, key, cell) ? plainNumber(this._formulaEngine, key, cell) : Number(cell.displayValue);
  }

  /** Before/after state of every cell in columns `c0..c1` that the sort changes. */
  private _computeSortCells(
    order: number[],
    targets: number[],
    c0: number,
    c1: number,
    state: SheetState
  ): StructureCellDelta[] {
    const data = this._sheetCells(state);
    const cells: StructureCellDelta[] = [];
    order.forEach((src, i) => {
      const target = targets[i];
      if (src === target) return;
      for (let c = c0; c <= c1; c++) {
        const id = cellKey(target, c);
        const before = storedCell(data.get(id));
        const source = storedCell(data.get(cellKey(src, c)));
        let after: CellData | undefined;
        if (source) {
          after = cloneCell(source);
          after.rawValue = this._shiftFormula(source.rawValue, target - src, 0);
        }
        if (
          before &&
          after &&
          before.rawValue === after.rawValue &&
          formatsEqual(before.format, after.format) &&
          !!before.readOnly === !!after.readOnly &&
          before.unlocked === after.unlocked
        ) {
          continue;
        }
        if (!before && !after) continue;
        cells.push({ id, before: before && cloneCell(before), after });
      }
    });
    return cells;
  }

  private _applySortBatch(
    batch: CommandBatch,
    side: 'before' | 'after',
    source: ChangeSource,
    state: SheetState = this._activeState
  ): void {
    const shown = this._isShown(state);
    const workbookBefore = this._emitsFor(state, source) ? this._workbookSnapshot() : null;
    const sort = batch.sort!;
    const data = this._sheetCells(state);
    for (const cell of sort.cells) {
      const value = side === 'after' ? cell.after : cell.before;
      if (value) {
        data.set(cell.id, cloneCell(value));
      } else {
        data.delete(cell.id);
      }
    }

    const ids = sort.cells.map((cell) => cell.id);
    if (shown) {
      this._lastSyncedDataRef = this.data;
      this._formulaEngine.updateData(this._internalData, ids);
      this._recalcAffected(ids);
      this._applyNumberFormatsToKeys(new Set(ids));
      // A remote sort moves content under the selection, which stays where it is
      if (source !== 'remote') this._restoreSelection(side === 'after' ? batch.selectionAfter : batch.selectionBefore);
    } else {
      this._formulaEngine.updateData(data, ids, state.name);
      this._recalcAffectedOn(state, ids);
    }
    if (workbookBefore) {
      const { targets, order } = sort;
      let rows = order;
      if (side === 'before') {
        // Undone: each row's content goes back where it came from
        const back = new Map(order.map((src, i) => [src, targets[i]]));
        rows = targets.map((t) => back.get(t)!);
      }
      const { range, keys, hasHeader } = sort.detail;
      this._emitStructural(
        workbookBefore,
        { type: 'sort', sheet: state.uid, range: JSON.parse(JSON.stringify(range)), keys: keys.map((k) => ({ ...k })), hasHeader, targets: [...targets], order: [...rows] },
        source
      );
    }
    if (!shown) {
      this.requestUpdate();
      return;
    }

    this._dispatchDataChange({
      updates: sort.cells.map((cell) => ({
        id: cell.id,
        value: (side === 'after' ? cell.after : cell.before)?.rawValue ?? '',
      })),
      source,
      operation: 'sort',
    });
    const { range, keys, hasHeader } = sort.detail;
    this._dispatchSortChange({
      range: { start: { ...range.start }, end: { ...range.end } },
      keys: keys.map((k) => ({ ...k })),
      hasHeader,
      source,
    });
    this.requestUpdate();
  }

  /**
   * The block of data around a cell, like Excel's current region: grown
   * while any cell bordering it (diagonals included) is filled. Null when the
   * block is a single empty cell.
   */
  private _currentRegion(row: number, col: number): SelectionRange | null {
    return currentRegion(row, col, this.rows, this.cols, (r, c) => this._isCellFilled(r, c));
  }

  /**
   * A selection trimmed to its last filled row and column, so sorting whole
   * columns doesn't move blank rows around. Keeps the active cell's column
   * (the sort key) inside. Null when the selection has no data.
   */
  private _clipToData(range: SelectionRange, active: CellCoord): SelectionRange | null {
    let lastRow = -1;
    let lastCol = -1;
    for (const [key, cell] of this._internalData) {
      if (!hasContent(cell)) continue;
      const { row, col } = parseKey(key);
      if (row < range.start.row || row > range.end.row || col < range.start.col || col > range.end.col) continue;
      if (row > lastRow) lastRow = row;
      if (col > lastCol) lastCol = col;
    }
    if (lastRow < 0) return null;
    return {
      start: { ...range.start },
      end: { row: lastRow, col: Math.max(lastCol, active.col) },
    };
  }

  /**
   * Whether the range's first row looks like column headers: every cell is
   * non-empty text, and either some column has non-text data below it or
   * the first row is bold while the second isn't.
   */
  private _looksLikeHeader(range: SelectionRange): boolean {
    const { start, end } = range;
    if (end.row <= start.row) return false;
    for (let c = start.col; c <= end.col; c++) {
      const cell = this._internalData.get(cellKey(start.row, c));
      if (!hasContent(cell) || cell.type !== 'text') return false;
    }
    for (const [key, cell] of this._internalData) {
      if (!hasContent(cell) || cell.type === 'text') continue;
      const { row, col } = parseKey(key);
      if (row > start.row && row <= end.row && col >= start.col && col <= end.col) return true;
    }
    const bold = (row: number) => {
      for (let c = start.col; c <= end.col; c++) {
        if (!this._internalData.get(cellKey(row, c))?.format?.bold) return false;
      }
      return true;
    };
    return bold(start.row) && !bold(start.row + 1);
  }

  // ─── Filtering ──────────────────────────────────────

  /** Normalize a range given to an API method; throws if it isn't inside the grid. */
  private _normalizeRange(range: SelectionRange, method: string, rows = this.rows, cols = this.cols): SelectionRange {
    const start = range?.start;
    const end = range?.end;
    const isIndex = (n: unknown): n is number => Number.isInteger(n) && (n as number) >= 0;
    if (!start || !end || ![start.row, start.col, end.row, end.col].every(isIndex)) {
      throw new RangeError(`${method}: range must have non-negative integer start and end coordinates`);
    }
    const normalized: SelectionRange = {
      start: { row: Math.min(start.row, end.row), col: Math.min(start.col, end.col) },
      end: { row: Math.max(start.row, end.row), col: Math.max(start.col, end.col) },
    };
    if (normalized.end.row >= rows || normalized.end.col >= cols) {
      throw new RangeError(`${method}: the range is outside the grid (${rows} rows, ${cols} columns)`);
    }
    return normalized;
  }

  /**
   * Whether a row meets every column's criteria, optionally leaving one
   * column out. A cell that holds several values matches when any one of
   * them is kept, so a list can be filtered by its items.
   */
  private _rowMatches(
    row: number,
    criteria: Map<number, Set<string>>,
    ignoreCol = -1,
    data: GridData = this._internalData
  ): boolean {
    for (const [col, values] of criteria) {
      if (col === ignoreCol) continue;
      if (!filterCellMatches(data.get(cellKey(row, col)), values)) return false;
    }
    return true;
  }

  private _evaluateFilter(
    range: SelectionRange,
    criteria: Map<number, Set<string>>,
    data: GridData = this._internalData,
    rows = this.rows
  ): FilterState {
    const hidden = filteredRows(data, rows, range, criteria);
    return { range: { start: { ...range.start }, end: { ...range.end } }, criteria, hidden };
  }

  /**
   * A filter range grown down over rows of data added right below it, as
   * Excel does when the user changes or reapplies a filter.
   */
  private _extendFilterRange(range: SelectionRange): SelectionRange {
    // A table's filter covers the table, whatever is below it
    if (this._extensions.dataRegion(range.start)) return range;
    const filled = (r: number) => {
      for (let c = range.start.col; c <= range.end.col; c++) if (this._isCellFilled(r, c)) return true;
      return false;
    };
    let end = range.end.row;
    while (end + 1 < this.rows && filled(end + 1)) end++;
    return { start: { ...range.start }, end: { row: end, col: range.end.col } };
  }

  private _filterInfo(filter: FilterState): FilterInfo {
    return {
      range: { start: { ...filter.range.start }, end: { ...filter.range.end } },
      columns: [...filter.criteria.keys()]
        .sort((a, b) => a - b)
        .map((col) => ({ col, values: [...filter.criteria.get(col)!] })),
      hiddenRows: [...filter.hidden].sort((a, b) => a - b),
    };
  }

  private _filterDetail(filter: FilterState | null, source: FilterChangeDetail['source']): FilterChangeDetail {
    if (!filter) return { range: null, columns: [], hiddenRows: [], source };
    return { ...this._filterInfo(filter), source };
  }

  private _filtersEqual(a: FilterState | null, b: FilterState | null): boolean {
    if (a === b) return true;
    if (!a || !b) return false;
    const sameSet = (x: Set<unknown>, y: Set<unknown>) => x.size === y.size && [...x].every((v) => y.has(v));
    const ra = a.range;
    const rb = b.range;
    return (
      ra.start.row === rb.start.row &&
      ra.start.col === rb.start.col &&
      ra.end.row === rb.end.row &&
      ra.end.col === rb.end.col &&
      a.criteria.size === b.criteria.size &&
      [...a.criteria].every(([col, values]) => b.criteria.has(col) && sameSet(values, b.criteria.get(col)!)) &&
      sameSet(a.hidden, b.hidden)
    );
  }

  /**
   * Change the filter as one undoable step. User changes can be vetoed via
   * `before-filter`. Allowed in read-only mode: filtering changes the view,
   * not the data.
   */
  private _commitFilter(
    next: FilterState | null,
    source: 'user' | 'programmatic'
  ): 'applied' | 'unchanged' | 'cancelled' | 'refused' {
    if (this._pasteInProgress) return 'unchanged';
    this._syncPendingData();
    if (this._isEditing) this._commitEdit();
    if (source === 'user' && this._refuseFilter()) return 'refused';
    const before = this._filter;
    if (this._filtersEqual(before, next)) return 'unchanged';

    if (source === 'user') {
      const event = new CustomEvent<FilterChangeDetail>('before-filter', {
        detail: this._filterDetail(next, source),
        bubbles: true,
        composed: true,
        cancelable: true,
      });
      const mutations = this._mutationCount;
      const revision = this._filterRevision;
      if (!this.dispatchEvent(event)) return 'cancelled';
      // A listener changed the grid or the filter: `next` was worked out from stale state
      if (this._changedSince(mutations) || revision !== this._filterRevision) return 'cancelled';
    }

    const selectionBefore = this._snapshotSelection();
    let selectionAfter = selectionBefore;
    const active = this._selection.activeCell;
    if (next?.hidden.has(active.row)) {
      // The active cell's row is about to hide: move to the nearest visible row
      const cell = { row: this._nearestVisibleRow(active.row, next.hidden), col: active.col };
      selectionAfter = { anchor: { ...cell }, head: { ...cell }, active: null };
    }
    this._commitBatch(
      // `operation` is never reported for filter batches: they fire filter-change, not data-change
      { deltas: [], selectionBefore, selectionAfter, operation: 'format', filter: { before, after: next } },
      source
    );
    return 'applied';
  }

  /** Announce a user filter change; returns whether it was applied. */
  private _announceFilterCommit(result: ReturnType<Y11nSpreadsheet['_commitFilter']>, applied?: string): boolean {
    if (result === 'refused') {
      // Already said why
    } else if (result === 'cancelled') {
      this._modeAnnouncement = this._t('filterCancelled');
    } else if (result === 'unchanged') {
      this._modeAnnouncement = this._t('filterUnchanged');
    } else {
      const summary = applied ?? this._filterSummary();
      this._modeAnnouncement = this._formulaEngine.hasBusyCells
        ? this._t('filterWithCalculationStopped', { summary, stopped: this._t('calculationStopped') })
        : summary;
    }
    return result === 'applied';
  }

  /** "Showing 12 of 40 rows", for the current filter's data rows. */
  private _filterSummary(): string {
    const filter = this._filter;
    if (!filter) return this._t('filterRemoved');
    const total = Math.max(0, Math.min(filter.range.end.row, this.rows - 1) - filter.range.start.row);
    const shown = total - filter.hidden.size;
    return this._t(filter.criteria.size === 0 ? 'filterShowingAll' : 'filterShowing', { shown, total });
  }

  private _applyFilterBatch(batch: CommandBatch, side: 'before' | 'after', source: ChangeSource): void {
    const hadFocus = this._gridHasFocus();
    const previous = this._filter;
    this._setSheetFilter(this._activeState, side === 'after' ? batch.filter!.after : batch.filter!.before);
    let changes: Map<string, Set<string>> | undefined;
    if (previous?.hidden.size || this._filter?.hidden.size || this._formulaEngine.hasBusyCells) {
      // Conditional rules and defined names can call SUBTOTAL even when no stored formula does.
      this._contentChanged([]);
      this._nameRanges = null;
      if (this._budgeted(() => this._formulaEngine.recalculateFilters([this._activeState.name]))) {
        this._formatChangedCells();
        changes = this._formulaEngine.changes;
      }
    }
    if (this._filterMenu) this._closeFilterMenu(false);
    const selection = side === 'after' ? batch.selectionAfter : batch.selectionBefore;
    if (source === 'undo' || source === 'redo') {
      this._restoreSelection(selection);
    } else if (this._isRowHidden(this._selection.activeCell.row)) {
      // Don't move the selection (or focus) unless the active cell was hidden
      this._selection.setSelection(selection.anchor, selection.head, selection.active);
      this._dispatchSelectionChange();
      if (hadFocus) this.updateComplete.then(() => this._focusActiveCell());
    }
    // Both selection and recalculation listeners must see a visible active cell and the new totals.
    if (changes) this._emitRecalculate(changes);
    this.requestUpdate();
    this.updateComplete.then(() => {
      // Fewer rows can shrink the scroll range under the current position
      const gridEl = this._grid;
      if (gridEl && gridEl.scrollTop !== this._scrollTop) this._scrollTop = gridEl.scrollTop;
      if (source === 'user') {
        const { row, col } = this._selection.activeCell;
        this._ensureCellVisible(row, col);
      }
    });
    this._dispatchFilterChange(this._filterDetail(this._filter, source));
  }

  private _dispatchFilterChange(detail: FilterChangeDetail): void {
    this.dispatchEvent(new CustomEvent<FilterChangeDetail>('filter-change', { detail, bubbles: true, composed: true }));
  }

  /** Whether focus is on something inside the grid (a cell). */
  private _gridHasFocus(): boolean {
    const active = this.shadowRoot?.activeElement as HTMLElement | null | undefined;
    return !!active && !!this._grid?.contains(active);
  }

  // ─── Filter Menu ────────────────────────────────────

  /**
   * The distinct displayed values the menu lists for a column: from the data
   * rows that pass the other columns' criteria, in ascending sort order with
   * blanks last.
   */
  private _filterMenuValues(col: number): { values: string[]; labels: Map<string, string> } {
    const filter = this._filter!;
    const locale = this._loc;
    // What the values show the reader; the values themselves (criteria) stay canonical
    const labels = new Map<string, string>();
    const range = this._extendFilterRange(filter.range);
    // One cell per distinct value, to sort the values by
    const cells = new Map<string, SortValue>();
    for (let r = range.start.row + 1; r <= range.end.row; r++) {
      if (!this._rowMatches(r, filter.criteria, col)) continue;
      const key = cellKey(r, col);
      const cell = this._internalData.get(key);
      if (cell?.array) {
        // A cell that holds several values lists each of them
        for (const item of arrayScalars(cell.array)) {
          const text = arrayItemText(item);
          if (cells.has(text)) continue;
          if (locale) labels.set(text, localArrayItemText(item, locale));
          cells.set(
            text,
            text === ''
              ? { kind: 'blank' }
              : typeof item === 'number'
                ? { kind: 'number', value: item }
                : typeof item === 'boolean'
                  ? { kind: 'boolean', value: item }
                  : { kind: 'text', value: text }
          );
        }
        continue;
      }
      const value = cell?.displayValue ?? '';
      if (!cells.has(value)) {
        cells.set(value, value === '' ? { kind: 'blank' } : this._cfValue(key));
        if (locale && value !== '') labels.set(value, this._shownText(key, cell));
      }
    }
    const entries = [...cells].map(([value, sort]) => ({ value, sort }));
    const order = this._userTextOrder();
    entries.sort(
      (a, b) => compareSortValues(a.sort, b.sort, 'ascending', order) || (a.value < b.value ? -1 : a.value > b.value ? 1 : 0)
    );
    return { values: entries.map((e) => e.value), labels };
  }

  /** The values checked when the menu opens: those the criteria keep, or all. */
  private _checkedForCriteria(values: string[], criteria: Set<string> | undefined): Set<string> {
    return new Set(criteria ? values.filter((v) => criteria.has(v)) : values);
  }

  // ─── Spilled values ─────────────────────────────────

  /**
   * The range a formula's array result spills over, when the cell at
   * (row, col) is part of one: the formula's own cell or a cell showing one
   * of its values.
   */
  private _spillRangeAt(row: number, col: number): SelectionRange | null {
    const cell = this._getCell(row, col);
    if (!cell) return null;
    let anchor: CellCoord = { row, col };
    let spill = cell.spill;
    if (cell.spilledFrom !== undefined) {
      anchor = parseKey(cell.spilledFrom);
      spill = this._internalData.get(cell.spilledFrom)?.spill;
    }
    if (!spill) return null;
    return { start: anchor, end: { row: anchor.row + spill.rows - 1, col: anchor.col + spill.cols - 1 } };
  }

  /** Classes that outline the spill range the active cell belongs to. */
  private _spillClasses(row: number, col: number): string {
    const spill = this._activeSpill;
    if (!spill || row < spill.start.row || row > spill.end.row || col < spill.start.col || col > spill.end.col) {
      return '';
    }
    return (
      'in-spill' +
      (row === spill.start.row ? ' spill-top' : '') +
      (row === spill.end.row ? ' spill-bottom' : '') +
      (col === spill.start.col ? ' spill-left' : '') +
      (col === spill.end.col ? ' spill-right' : '')
    );
  }

  // ─── Lists and arrays in cells ──────────────────────

  /** Ctrl+J: turn the selected cells into lists, or back into text when they all are lists. */
  private _toggleListsInSelection(): void {
    if (this.readOnly || this._pasteInProgress) return;
    const range = this._selection.range;
    let lists = 0;
    let others = 0;
    for (const r of this._visibleRowsBetween(range.start.row, range.end.row)) {
      for (let c = range.start.col; c <= range.end.col; c++) {
        const raw = this._internalData.get(cellKey(r, c))?.rawValue ?? '';
        if (raw === '') continue;
        if (listItemsOf(raw)) lists++;
        else if (!raw.startsWith('=')) others++;
      }
    }
    if (lists === 0 && others === 0) {
      // Nothing to convert: type the items of a new list
      this._startEditing('');
      if (this._isEditing) {
        this._editListMode = true;
        this._modeAnnouncement = this._t('editingList', { ref: coordToRef(this._selection.activeCell) });
      }
      return;
    }
    this._convertLists(range, others > 0, 'user');
  }

  /**
   * Convert the cells of a range between text and lists. Returns how many
   * cells changed. Formulas are left alone.
   */
  private _convertLists(range: SelectionRange, toList: boolean, source: 'user' | 'programmatic'): number {
    this._syncPendingData();
    if (this._isEditing) this._commitEdit();
    if (source === 'user' && this.readOnly) return 0;
    const updates: Array<{ id: string; value: string }> = [];
    for (const r of this._visibleRowsBetween(range.start.row, Math.min(range.end.row, this.rows - 1))) {
      for (let c = range.start.col; c <= Math.min(range.end.col, this.cols - 1); c++) {
        const id = cellKey(r, c);
        const raw = this._internalData.get(id)?.rawValue ?? '';
        if (raw === '') continue;
        const items = listItemsOf(raw);
        if (toList) {
          if (items || raw.startsWith('=')) continue;
          const parsed = parseListText(raw);
          if (parsed.length > 0) updates.push({ id, value: listToFormula(parsed) });
        } else if (items) {
          updates.push({ id, value: listToText(items) });
        }
      }
    }
    const selection = this._snapshotSelection();
    let batch = this._buildCommandBatch(updates, 'edit', selection, selection);
    if (batch && source === 'user') batch = this._vetUserBatch(batch);
    if (!batch) {
      if (source === 'user') this._modeAnnouncement = this._t(toList ? 'noTextToList' : 'noListsToText');
      return 0;
    }
    if (source === 'user') this._executeUserBatch(batch);
    else this._commitBatch(batch, source);
    const count = batch.deltas.length;
    if (source === 'user') {
      this._modeAnnouncement = this._t(toList ? 'turnedIntoLists' : 'turnedIntoText', { count });
    }
    this.dispatchEvent(
      new CustomEvent<ListConversionDetail>('list-change', {
        detail: { cellIds: batch.deltas.map((d) => d.id), toList, source },
        bubbles: true,
        composed: true,
      })
    );
    return count;
  }

  // ─── Single-choice validation ────────────────────────────

  private _validationHint(rule: InputRule, row: number, col: number): string {
    if (rule.type === 'number') return numberInstruction(rule, this._l10n);
    const otherPopup = this._isFilterHeader(row, col) || !!this._getCell(row, col)?.array;
    return this._t('validationShortcut', { keys: otherPopup ? 'Alt+Shift+L' : 'Alt+Down' });
  }

  private _activeValidationHint(): string {
    const { row, col } = this._selection.activeCell;
    const rule = this._ruleAt(row, col);
    return rule && !this.readOnly && !this._isCellLocked(cellKey(row, col))
      ? this._validationHint(rule, row, col) : '';
  }

  private _handleChoicePointerDown(e: PointerEvent): void {
    if (e.button !== 0) return;
    e.preventDefault();
    e.stopPropagation();
    const key = (e.currentTarget as HTMLElement).closest<HTMLElement>('.ls-cell')!.dataset.key!;
    if (this._choicePicker?.key === key) {
      this._closeChoicePicker(true);
      return;
    }
    if (!this._readyForCommand()) return;
    const coord = parseKey(key);
    this._selection.setSelection(coord, coord, null);
    this._dispatchSelectionChange();
    this._openChoicePicker();
  }

  private _openChoicePicker(): void {
    const key = this._getActiveCellKey();
    const rule = this._ruleFor(key);
    if (this.readOnly) {
      this._modeAnnouncement = this._t('readOnly');
      return;
    }
    if (rule?.type !== 'list' || !this._canStartEdit(key)) return;
    this._closeFilterMenu(false);
    this.closeCellValues(false);
    this._modeAnnouncement = '';
    this._choicePicker = { key, rule, revision: this._structureRevision };
    document.addEventListener('pointerdown', this._dismissChoicePicker);
    this.updateComplete.then(() => this.renderRoot.querySelector<HTMLSelectElement>('#validation-choices')?.focus());
  }

  private _dismissChoicePicker = (event: PointerEvent): void => {
    const dialog = this.renderRoot.querySelector('.ls-choice-picker');
    if (dialog && !event.composedPath().includes(dialog)) this._closeChoicePicker(false);
  };

  /** A host can replace rules, protect a sheet or move the selection while the popup is open. */
  private _choiceCurrent(): boolean {
    const picker = this._choicePicker;
    return !!picker && !this.readOnly && !this._isEditing && !this._pasteInProgress &&
      picker.revision === this._structureRevision && picker.key === this._getActiveCellKey() &&
      !this._isCellLocked(picker.key) && picker.rule === this._ruleFor(picker.key);
  }

  private _closeChoicePicker(focusCell: boolean): void {
    if (!this._choicePicker) return;
    document.removeEventListener('pointerdown', this._dismissChoicePicker);
    this._choicePicker = null;
    if (focusCell && !this._isEditing) this._focusCellUnlessOutside();
  }

  private _applyChoice(): void {
    const picker = this._choicePicker;
    if (!picker) return;
    const choice = this.renderRoot.querySelector<HTMLSelectElement>('#validation-choices')?.value;
    const value = choice && this._choiceCurrent() && picker.rule.literals.get(choice);
    this._closeChoicePicker(true);
    if (value) this._commitRawValue(picker.key, value);
  }

  private _handleChoiceKeydown(e: KeyboardEvent): void {
    e.stopPropagation();
    if (e.key === 'Escape') {
      e.preventDefault();
      this._closeChoicePicker(true);
    } else if (e.key === 'Enter' && e.target instanceof HTMLSelectElement) {
      e.preventDefault();
      this._applyChoice();
    } else if (e.key === 'Tab') {
      const dialog = e.currentTarget as HTMLElement;
      const first = dialog.querySelector('select')!;
      const last = dialog.querySelector<HTMLButtonElement>('button:last-child')!;
      if (e.target === (e.shiftKey ? first : last)) {
        e.preventDefault();
        (e.shiftKey ? last : first).focus();
      }
    }
  }

  private _renderChoicePicker(key: string, rule: ChoiceRule) {
    const { row, col } = parseKey(key);
    const raw = this._internalData.get(key)?.rawValue;
    const selected = Math.max(0, rule.values.findIndex(label => rule.literals.get(label) === raw));
    return html`
      <div
        class="ls-choice-picker"
        role="dialog"
        aria-modal="true"
        aria-labelledby="validation-title"
        style=${inlineStyle(this._getFilterMenuStyle(col, row))}
        @keydown=${this._handleChoiceKeydown}
      >
        <label id="validation-title" for="validation-choices">${this._t('validationTitle', { ref: coordToRef({ row, col }) })}</label>
        <select id="validation-choices" size=${Math.max(2, Math.min(8, rule.values.length))} @dblclick=${this._applyChoice}>
          ${rule.values.map((label, i) => html`<option value=${label} .selected=${selected === i}>${label}</option>`)}
        </select>
        <div class="ls-filter-row ls-filter-buttons">
          <button type="button" class="ls-filter-ok" @click=${this._applyChoice}>${this._t('ok')}</button>
          <button type="button" class="ls-filter-action" @click=${() => this._closeChoicePicker(true)}>${this._t('cancel')}</button>
        </div>
      </div>
    `;
  }

  private _handleArrayButtonPointerDown(e: PointerEvent): void {
    if (e.button !== 0) return;
    if (this._endEditElsewhere()) {
      e.preventDefault();
      e.stopPropagation();
      return;
    }
    const cellEl = (e.currentTarget as HTMLElement).closest<HTMLElement>('.ls-cell');
    if (!cellEl) return;
    e.preventDefault();
    e.stopPropagation();
    const key = cellEl.dataset.key!;
    if (this._arrayCard?.key === key) {
      this.closeCellValues(true);
      return;
    }
    if (this._isEditing) this._commitEdit();
    const coord = parseKey(key);
    this._selection.setSelection(coord, coord, null);
    this._dispatchSelectionChange();
    void this.showCellValues(key);
  }

  private _handleArrayCardKeydown(e: KeyboardEvent): void {
    e.stopPropagation();
    if (e.key === 'Escape') {
      e.preventDefault();
      this.closeCellValues(true);
    } else if (e.key === 'Backspace' && this._arrayCard && this._arrayCard.path.length > 0) {
      e.preventDefault();
      this._arrayCardGo(this._arrayCard.path.slice(0, -1));
    } else if (e.key === 'Tab') {
      // Modal: keep focus inside
      const card = e.currentTarget as HTMLElement;
      const focusables = [...card.querySelectorAll<HTMLElement>('button, [tabindex="0"]')];
      const first = focusables[0];
      const last = focusables[focusables.length - 1];
      const current = this.shadowRoot?.activeElement;
      if (e.shiftKey && current === first) {
        e.preventDefault();
        last?.focus();
      } else if (!e.shiftKey && current === last) {
        e.preventDefault();
        first?.focus();
      }
    }
  }

  /** Show another level of the values popup (into a nested array, or back out). */
  private _arrayCardGo(path: number[]): void {
    if (!this._arrayCard) return;
    this._arrayCard = { key: this._arrayCard.key, path };
    this.updateComplete.then(() => this.renderRoot.querySelector<HTMLElement>('.ls-array-card-body')?.focus());
  }

  private _renderArrayCard(card: { key: string; path: number[] }) {
    const root = this._internalData.get(card.key)?.array;
    if (!root) return nothing;
    let array = root;
    const trail: string[] = [];
    for (const index of card.path) {
      const item = array.values[index];
      if (item === null || typeof item !== 'object') break;
      trail.push(this._t('valuesItem', { index: index + 1 }));
      array = item;
    }
    const { row, col } = parseKey(card.key);
    const ref = coordToRef({ row, col });
    const title = [ref, ...trail].join(' › ');
    const isList = array.cols === 1 || array.rows === 1;
    const maxRows = Y11nSpreadsheet.ARRAY_CARD_MAX_ROWS;
    const maxCols = Y11nSpreadsheet.ARRAY_CARD_MAX_COLS;
    const total = array.rows * array.cols;
    const item = (index: number) => {
      const value = array.values[index];
      if (value !== null && typeof value === 'object') {
        return html`<button
          type="button"
          class="ls-array-nested"
          @click="${() => this._arrayCardGo([...card.path.slice(0, trail.length), index])}"
        >${describeArray(value, this._l10n)}: ${this._loc ? localArrayText(value, this._loc) : arrayText(value)}</button>`;
      }
      return value === null
        ? html`<span class="ls-array-blank">${this._t('blankValue')}</span>`
        : this._loc
          ? localArrayItemText(value, this._loc)
          : arrayItemText(value);
    };

    let body;
    let more = 0;
    if (isList) {
      const shown = Math.min(total, maxRows);
      more = total - shown;
      body = html`<ol class="ls-array-list">
        ${Array.from({ length: shown }, (_, i) => html`<li>${item(i)}</li>`)}
      </ol>`;
    } else {
      const shownRows = Math.min(array.rows, maxRows);
      const shownCols = Math.min(array.cols, maxCols);
      more = total - shownRows * shownCols;
      body = html`<table class="ls-array-table">
        <thead>
          <tr>
            <td></td>
            ${Array.from({ length: shownCols }, (_, c) => html`<th scope="col">${c + 1}</th>`)}
          </tr>
        </thead>
        <tbody>
          ${Array.from(
            { length: shownRows },
            (_, r) => html`<tr>
              <th scope="row">${r + 1}</th>
              ${Array.from({ length: shownCols }, (_, c) => html`<td>${item(r * array.cols + c)}</td>`)}
            </tr>`
          )}
        </tbody>
      </table>`;
    }

    return html`
      <div
        class="ls-array-card"
        role="dialog"
        aria-modal="true"
        aria-label="${this._t('valuesIn', { title })}"
        style=${inlineStyle(this._getFilterMenuStyle(col, row))}
        @keydown="${this._handleArrayCardKeydown}"
      >
        <div class="ls-array-card-head">
          ${trail.length > 0
            ? html`<button
                type="button"
                class="ls-array-back"
                @click="${() => this._arrayCardGo(card.path.slice(0, trail.length - 1))}"
              >${this._t('valuesBack')}</button>`
            : nothing}
          <span class="ls-array-card-title" id="array-card-title"
            >${this._t('valuesTitle', { title, description: describeArray(array, this._l10n) })}</span
          >
          <button type="button" class="ls-array-close" aria-label="${this._t('close')}" @click="${() => this.closeCellValues(true)}">×</button>
        </div>
        <div class="ls-array-card-body" tabindex="0" role="group" aria-labelledby="array-card-title">
          ${body}
          ${more > 0 ? html`<p class="ls-array-more">${this._t('valuesMore', { count: more })}</p>` : nothing}
        </div>
      </div>
    `;
  }

  /** The menu's values that match its search text (case-insensitive). */
  private _filterMenuMatches(menu: FilterMenuState): string[] {
    const locale = this._loc;
    const lower = (text: string) => (locale ? text.toLocaleLowerCase(locale.tag) : text.toLowerCase());
    const needle = lower(menu.search.trim());
    if (!needle) return menu.values;
    return menu.values.filter((v) => lower(this._filterValueLabel(v)).includes(needle));
  }

  private _filterValueLabel(value: string): string {
    return value === '' ? this._t('blanks') : this._filterMenu?.labels?.get(value) ?? value;
  }

  private _closeFilterMenu(focusCell: boolean): void {
    this._filterMenuCleanup?.();
    this._filterMenuCleanup = null;
    if (!this._filterMenu) return;
    this._filterMenu = null;
    if (focusCell) this.updateComplete.then(() => this._focusActiveCell());
  }

  /** OK: filter the column to the checked values (with a search, only the checked matches). */
  private _applyFilterMenu(): void {
    const menu = this._filterMenu;
    const filter = this._filter;
    if (!menu || !filter) return;
    const matches = this._filterMenuMatches(menu);
    const keep = matches.filter((v) => menu.checked.has(v));
    if (keep.length === 0) return;
    const criteria = new Map(filter.criteria);
    if (!menu.search.trim() && keep.length === menu.values.length) criteria.delete(menu.col);
    else criteria.set(menu.col, new Set(keep));
    this._closeFilterMenu(true);
    const next = this._evaluateFilter(this._extendFilterRange(filter.range), criteria);
    this._announceFilterCommit(this._commitFilter(next, 'user'));
  }

  private _clearColumnFromFilterMenu(): void {
    const menu = this._filterMenu;
    const filter = this._filter;
    if (!menu || !filter) return;
    const criteria = new Map(filter.criteria);
    criteria.delete(menu.col);
    this._closeFilterMenu(true);
    const next = this._evaluateFilter(this._extendFilterRange(filter.range), criteria);
    this._announceFilterCommit(this._commitFilter(next, 'user'));
  }

  private _sortFromFilterMenu(direction: SortDirection): void {
    const menu = this._filterMenu;
    const filter = this._filter;
    if (!menu || !filter || this.readOnly) return;
    this._closeFilterMenu(true);
    this._sortRange({ range: filter.range, keys: [{ col: menu.col, direction }], hasHeader: true }, 'user');
  }

  /** Ctrl+Alt+L: re-filter the rows with the current criteria. */
  private _reapplyUserFilter(): void {
    const filter = this._filter;
    if (!filter) {
      this._modeAnnouncement = this._t('noFilterToReapply');
      return;
    }
    const next = this._evaluateFilter(this._extendFilterRange(filter.range), filter.criteria);
    this._announceFilterCommit(this._commitFilter(next, 'user'));
  }

  private _updateFilterMenu(changes: Partial<FilterMenuState>): void {
    if (this._filterMenu) this._filterMenu = { ...this._filterMenu, ...changes };
  }

  private _handleFilterSearchInput(e: Event): void {
    const menu = this._filterMenu;
    if (!menu) return;
    const search = (e.target as HTMLInputElement).value;
    const next = { ...menu, search, focus: 0 };
    // As in Excel: searching checks every match; clearing the search goes back to the criteria
    next.checked = search.trim()
      ? new Set(this._filterMenuMatches(next))
      : this._checkedForCriteria(menu.values, this._filter?.criteria.get(menu.col));
    this._filterMenu = next;
  }

  private _toggleFilterValue(value: string): void {
    const menu = this._filterMenu;
    if (!menu) return;
    const checked = new Set(menu.checked);
    if (checked.has(value)) checked.delete(value);
    else checked.add(value);
    this._updateFilterMenu({ checked });
  }

  private _toggleAllFilterValues(): void {
    const menu = this._filterMenu;
    if (!menu) return;
    const matches = this._filterMenuMatches(menu);
    const all = matches.every((v) => menu.checked.has(v));
    const checked = new Set(menu.checked);
    for (const v of matches) {
      if (all) checked.delete(v);
      else checked.add(v);
    }
    this._updateFilterMenu({ checked });
  }

  private _handleFilterMenuKeydown(e: KeyboardEvent): void {
    const menu = this._filterMenu;
    if (!menu) return;
    // Keep keys from reaching the page while the menu has focus
    e.stopPropagation();
    const target = e.target as HTMLElement;
    const menuEl = e.currentTarget as HTMLElement;

    if (e.key === 'Escape') {
      e.preventDefault();
      this._closeFilterMenu(true);
      this._modeAnnouncement = this._t('filterMenuClosed');
      return;
    }
    if (e.key === 'Tab') {
      // Keep focus inside the menu (it is modal)
      const focusables = [...menuEl.querySelectorAll<HTMLElement>('button, input')].filter(
        (el) => !(el as HTMLButtonElement).disabled && el.tabIndex >= 0
      );
      const first = focusables[0];
      const last = focusables[focusables.length - 1];
      const current = this.shadowRoot?.activeElement;
      if (e.shiftKey && current === first) {
        e.preventDefault();
        last?.focus();
      } else if (!e.shiftKey && current === last) {
        e.preventDefault();
        first?.focus();
      }
      return;
    }

    const shown = Math.min(this._filterMenuMatches(menu).length, Y11nSpreadsheet.FILTER_MENU_MAX_VALUES);
    const inList = target.dataset.filterItem !== undefined;
    const fromSearch = target.id === 'filter-search' && e.key === 'ArrowDown';
    if (fromSearch || (inList && ['ArrowDown', 'ArrowUp', 'Home', 'End'].includes(e.key))) {
      e.preventDefault();
      let focus = menu.focus;
      if (!fromSearch) {
        if (e.key === 'ArrowDown') focus = Math.min(shown, focus + 1);
        else if (e.key === 'ArrowUp') focus = Math.max(0, focus - 1);
        else if (e.key === 'Home') focus = 0;
        else focus = shown;
      }
      this._updateFilterMenu({ focus });
      this.updateComplete.then(() => {
        this.renderRoot.querySelector<HTMLElement>(`[data-filter-item="${focus}"]`)?.focus();
      });
      return;
    }
    // Enter anywhere but on a button means OK, as in Excel
    if (e.key === 'Enter' && target.tagName !== 'BUTTON') {
      e.preventDefault();
      this._applyFilterMenu();
    }
  }

  private _handleFilterButtonPointerDown(e: PointerEvent): void {
    if (e.button !== 0) return;
    if (this._endEditElsewhere()) {
      e.preventDefault();
      e.stopPropagation();
      return;
    }
    // Keep the cell underneath from starting a selection, and the
    // outside-click listener from closing the menu this button toggles
    e.preventDefault();
    e.stopPropagation();
    const col = parseInt((e.currentTarget as HTMLElement).dataset.filterCol!, 10);
    if (this._filterMenu?.col === col) {
      this._closeFilterMenu(true);
      return;
    }
    void this.openFilterMenu(col);
  }

  /** Whether cell (row, col) is a header cell of the filter, with a filter button. */
  private _isFilterHeader(row: number, col: number): boolean {
    const range = this._filter?.range;
    return !!range && row === range.start.row && col >= range.start.col && col <= range.end.col;
  }

  /** What cells show changed: those given, or any. Charts and conditional formats are worked out again. */
  private _contentChanged(keys?: Iterable<string>): void {
    this._cf.invalidate(keys);
    this._contentRevision++;
  }

  // ─── Row Geometry (hidden rows) ─────────────────────

  /** Whether the filter hides a row. */
  private _isRowHidden(row: number): boolean {
    return this._filter !== null && this._filter.hidden.has(row);
  }

  /** The rows not hidden by the filter, ascending, or null when no row is hidden. */
  private _visibleRowList(): Int32Array | null {
    const hidden = this._filter?.hidden;
    if (!hidden || hidden.size === 0) return null;
    const key = `${this.rows}|${this._filterRevision}`;
    if (this._rowLayout?.key !== key) {
      const visible: number[] = [];
      for (let r = 0; r < this.rows; r++) if (!hidden.has(r)) visible.push(r);
      this._rowLayout = { key, visible: Int32Array.from(visible) };
    }
    return this._rowLayout.visible;
  }

  /** Number of visible rows before `row`: its position in the laid-out grid. */
  private _visibleIndex(row: number): number {
    const visible = this._visibleRowList();
    const r = Math.max(0, Math.min(row, this.rows));
    return visible ? lowerBound(visible, r) : r;
  }

  /** Top offset in px of a row within the data area; hidden rows take no height. */
  private _rowTop(row: number): number {
    return this._visibleIndex(row) * this._cellSize.height;
  }

  /** The visible rows from `from` to `to` (inclusive), ascending. */
  private _visibleRowsBetween(from: number, to: number): number[] {
    const rows: number[] = [];
    for (let r = Math.max(0, from); r <= Math.min(to, this.rows - 1); r++) {
      if (!this._isRowHidden(r)) rows.push(r);
    }
    return rows;
  }

  /** The visible rows of a range, or undefined when none of them is hidden. */
  private _visibleRowsIn(range: SelectionRange): number[] | undefined {
    if (!this._filter || this._filter.hidden.size === 0) return undefined;
    const rows = this._visibleRowsBetween(range.start.row, range.end.row);
    return rows.length === range.end.row - range.start.row + 1 ? undefined : rows;
  }

  /** `row` if it is visible, else the nearest visible row below it, else above it. */
  private _nearestVisibleRow(row: number, hidden: Set<number> | undefined = this._filter?.hidden): number {
    if (!hidden?.has(row)) return row;
    for (let r = row + 1; r < this.rows; r++) if (!hidden.has(r)) return r;
    for (let r = row - 1; r >= 0; r--) if (!hidden.has(r)) return r;
    return row;
  }

  /** `row` if it is visible, else the nearest visible row in direction `dir` (falling back to the other way). */
  private _visibleRowToward(row: number, dir: 1 | -1): number {
    for (let r = row; r >= 0 && r < this.rows; r += dir) if (!this._isRowHidden(r)) return r;
    return this._nearestVisibleRow(row);
  }

  // ─── Frozen Panes ───────────────────────────────────

  /** Frozen rows in effect: the property clamped so at least one row scrolls. */
  private get _frozenRowCount(): number {
    const n = Math.floor(Number(this.frozenRows));
    return Number.isFinite(n) ? Math.max(0, Math.min(n, this.rows - 1)) : 0;
  }

  private get _frozenColCount(): number {
    const n = Math.floor(Number(this.frozenCols));
    return Number.isFinite(n) ? Math.max(0, Math.min(n, this.cols - 1)) : 0;
  }

  /** Height in px of the frozen rows (those not hidden by a filter), below the column header. */
  private get _frozenHeight(): number {
    return this._rowTop(this._frozenRowCount);
  }

  /** Width in px of the frozen columns, right of the row header. */
  private get _frozenWidth(): number {
    return this._colLeft(this._frozenColCount);
  }

  private _setFrozen(
    rows: number,
    cols: number,
    source: FreezeChangeDetail['source'],
    state: SheetState = this._activeState
  ): boolean {
    const r = Math.max(0, Math.min(rows, this._sheetRows(state) - 1));
    const c = Math.max(0, Math.min(cols, this._sheetCols(state) - 1));
    const was = this._sheetFrozen(state);
    if (r !== was.rows || c !== was.cols) {
      if (this._emitsFor(state, source)) {
        this._emit([{ type: 'setFrozen', sheet: state.uid, rows: r, cols: c }], source, [
          { type: 'setFrozen', sheet: state.uid, rows: was.rows, cols: was.cols },
        ]);
      }
    }
    if (!this._isShown(state)) {
      state.frozenRows = r;
      state.frozenCols = c;
      return r !== was.rows || c !== was.cols;
    }
    if (r === this._frozenRowCount && c === this._frozenColCount) {
      // Normalize an out-of-range property value without an event
      this.frozenRows = r;
      this.frozenCols = c;
      return false;
    }
    this.frozenRows = r;
    this.frozenCols = c;
    // The frozen rows/columns now cover the start of the viewport, which may
    // hide the active cell: scroll it clear (without moving focus), after the
    // render applies the new scroll padding its snap position depends on.
    // A co-editor's change leaves the view alone.
    if (source !== 'remote') {
      this.updateComplete.then(() => {
        const { row, col } = this._selection.activeCell;
        this._ensureCellVisible(row, col);
      });
    }
    this._dispatchFreezeChange({ rows: r, cols: c, source });
    return true;
  }

  private _dispatchFreezeChange(detail: FreezeChangeDetail): void {
    this.dispatchEvent(new CustomEvent<FreezeChangeDetail>('freeze-change', { detail, bubbles: true, composed: true }));
  }

  /** Alt+Shift+F: unfreeze, or freeze the rows above and columns left of the active cell. */
  private _toggleFreeze(): void {
    if (this._frozenRowCount > 0 || this._frozenColCount > 0) {
      this._freezeAsUser(0, 0);
      return;
    }
    const { row, col } = this._selection.activeCell;
    this._freezeAsUser(row, col);
  }

  /**
   * Freeze `row` rows and `col` columns as the user (0, 0 unfreezes): refused
   * when the frozen area would not leave room to scroll, and announced.
   */
  private _freezeAsUser(rows: number, cols: number): boolean {
    const row = Math.max(0, Math.min(rows, this.rows - 1));
    const col = Math.max(0, Math.min(cols, this.cols - 1));
    if (row === 0 && col === 0) {
      if (this._frozenRowCount === 0 && this._frozenColCount === 0) {
        this._modeAnnouncement = this._t('nothingToFreeze');
        return false;
      }
      this._setFrozen(0, 0, 'user');
      this._modeAnnouncement = this._t('panesUnfrozen');
      return true;
    }
    const gridEl = this._grid;
    const h = this._cellSize.height;
    // Leave at least two rows (one column) of scrolling area, when the grid has a size
    if (
      gridEl?.clientHeight &&
      (this._rowTop(row) > gridEl.clientHeight - 3 * h ||
        this._colLeft(col) > gridEl.clientWidth - Y11nSpreadsheet.ROW_HEADER_WIDTH - this._colWidth(col))
    ) {
      this._modeAnnouncement = this._t('freezeNoRoom');
      return false;
    }
    const changed = this._setFrozen(row, col, 'user');
    const rowsText = this._t('frozenRows', { count: row });
    const colsText = this._t('frozenColumns', { count: col, last: colToLetter(col - 1) });
    this._modeAnnouncement =
      row > 0 && col > 0
        ? this._t('frozeBoth', { rows: rowsText, cols: colsText })
        : this._t('froze', { what: row > 0 ? rowsText : colsText });
    return changed;
  }


  /**
   * The grid's scroll padding: the sticky header row and frozen rows at the
   * top, the row header and frozen columns at the left. Scroll snapping then
   * aligns a row just below the frozen area (its snap position is exactly
   * where `_ensureCellVisible` scrolls a row to), and the browser's own
   * focus scrolling keeps cells out from under the sticky parts.
   */
  private _scrollPadding(): Record<string, string> {
    return {
      'scroll-padding-top': `calc(var(--_cell-height) * ${1 + this._visibleIndex(this._frozenRowCount)})`,
      'scroll-padding-left': this._stickyLeft(this._frozenColCount),
    };
  }

  /** CSS for a frozen row's sticky top offset: below the header and the (visible) frozen rows above it. */
  private _stickyTop(row: number): string {
    return `calc(var(--_cell-height) * ${this._visibleIndex(row) + 1})`;
  }

  /** Classes marking a cell or header as frozen (pass -1 for a header's other axis). */
  private _frozenClasses(row: number, col: number): string {
    const fr = this._frozenRowCount;
    const fc = this._frozenColCount;
    const classes: string[] = [];
    // Headers pass -1 for the other axis, which must never match an edge
    if (row >= 0 && row < fr) classes.push('frozen-row');
    // The freeze line goes under the last frozen row a filter leaves visible
    if (row >= 0 && row < fr && row === this._visibleRowToward(fr - 1, -1)) classes.push('frozen-row-edge');
    if (col >= 0 && col < fc) classes.push('frozen-col');
    if (col >= 0 && col === fc - 1) classes.push('frozen-col-edge');
    return classes.join(' ');
  }

  /**
   * CSS for a frozen column's sticky left offset: the row header plus the
   * widths of the columns before it, with default-width columns kept as
   * `var(--_cell-width)` so the offset follows the CSS variable exactly.
   */
  private _stickyLeft(col: number): string {
    let px = 0;
    let defaults = 0;
    for (let c = 0; c < col; c++) {
      const custom = this._resizePreview?.cols.includes(c) ? this._resizePreview.width : this._colWidths.get(c);
      if (custom === undefined) defaults++;
      else px += custom;
    }
    return `calc(var(--_row-header-width) + ${px}px + ${defaults} * var(--_cell-width))`;
  }

  // ─── Column Widths ──────────────────────────────────

  private _colWidth(col: number): number {
    if (this._resizePreview?.cols.includes(col)) return this._resizePreview.width;
    return this._colWidths.get(col) ?? this._cellSize.width;
  }

  /** Left offset of every column within the data area, plus the total width at `[cols]`. */
  private _colOffsets(): Float64Array {
    const key = `${this.cols}|${this._cellSize.width}|${this._colWidthsRevision}`;
    if (this._colLayout?.key !== key) {
      const offsets = new Float64Array(this.cols + 1);
      for (let c = 0; c < this.cols; c++) offsets[c + 1] = offsets[c] + this._colWidth(c);
      this._colLayout = { key, offsets };
    }
    return this._colLayout.offsets;
  }

  private _colLeft(col: number): number {
    return this._colOffsets()[Math.max(0, Math.min(col, this.cols))];
  }

  /** The column at `x` px into the data area (clamped to the grid). */
  private _colAt(x: number): number {
    const offsets = this._colOffsets();
    let lo = 0;
    let hi = this.cols - 1;
    while (lo < hi) {
      const mid = (lo + hi + 1) >> 1;
      if (offsets[mid] <= x) lo = mid;
      else hi = mid - 1;
    }
    return lo;
  }

  /** `grid-template-columns`, with runs of default-width columns kept as `repeat()`. */
  private _gridTemplateColumns(): string {
    const parts = ['var(--_row-header-width)'];
    let run = 0;
    const flush = () => {
      if (run > 0) parts.push(run === 1 ? 'var(--_cell-width)' : `repeat(${run}, var(--_cell-width))`);
      run = 0;
    };
    for (let c = 0; c < this.cols; c++) {
      const custom = this._resizePreview?.cols.includes(c) ? this._resizePreview.width : this._colWidths.get(c);
      if (custom === undefined) {
        run++;
      } else {
        flush();
        parts.push(`${custom}px`);
      }
    }
    flush();
    return parts.join(' ');
  }

  private _clampWidth(width: number): number {
    return Math.round(Math.min(Y11nSpreadsheet.MAX_COL_WIDTH, Math.max(Y11nSpreadsheet.MIN_COL_WIDTH, width)));
  }

  /**
   * Resize columns as one undoable step. User resizes (allowed in read-only
   * mode: widths are presentation, not data) can be vetoed via
   * `before-column-resize`. Returns whether anything changed.
   */
  private _resizeColumns(
    changes: Array<{ col: number; width: number | null }>,
    source: 'user' | 'programmatic'
  ): 'applied' | 'unchanged' | 'cancelled' {
    const deltas: WidthDelta[] = [];
    const seen = new Set<number>();
    for (const { col, width } of changes) {
      if (seen.has(col)) continue;
      seen.add(col);
      const before = this._colWidths.get(col) ?? null;
      const after = width === null ? null : this._clampWidth(width);
      if (after !== before) deltas.push({ col, before, after });
    }
    if (deltas.length === 0) return 'unchanged';

    if (source === 'user') {
      const detail: ColumnResizeDetail = { columns: this._resizedColumns(deltas, 'after'), source };
      const event = new CustomEvent<ColumnResizeDetail>('before-column-resize', {
        detail,
        bubbles: true,
        composed: true,
        cancelable: true,
      });
      if (!this.dispatchEvent(event)) return 'cancelled';
    }

    const selection = this._snapshotSelection();
    this._commitBatch(
      // `operation` is never reported for width batches: they fire column-resize, not data-change
      { deltas: [], selectionBefore: selection, selectionAfter: selection, operation: 'format', widths: deltas },
      source
    );
    return 'applied';
  }

  /** Effective widths of the columns in `deltas` on one side of the change. */
  private _resizedColumns(deltas: WidthDelta[], side: 'before' | 'after'): ColumnResizeDetail['columns'] {
    return deltas.map((d) => ({ col: d.col, width: d[side] ?? this._cellSize.width }));
  }

  private _applyWidthBatch(
    batch: CommandBatch,
    side: 'before' | 'after',
    source: ChangeSource,
    state: SheetState = this._activeState
  ): void {
    const deltas = batch.widths!;
    const shown = this._isShown(state);
    const { row, col } = this._selection.activeCell;
    const activeInView = shown && this._isCellInView(row, col);
    const widths = this._sheetWidths(state);
    for (const delta of deltas) {
      const width = delta[side];
      if (width === null) widths.delete(delta.col);
      else widths.set(delta.col, width);
    }
    if (this._emitsFor(state, source)) {
      const other = side === 'after' ? 'before' : 'after';
      const op = (s: 'before' | 'after'): Operation => ({
        type: 'setColumnWidths',
        sheet: state.uid,
        columns: deltas.map((d) => ({ col: d.col, width: d[s] })),
      });
      this._emit([op(side)], source, [op(other)]);
    }
    if (!shown) return;
    this._colWidthsRevision++;
    // The selection is unchanged, so don't restore it (which would move focus,
    // e.g. when a page restores saved widths). If the active cell was in view,
    // keep it there: widening its column can push it off-screen. Scroll after
    // the render, once the grid has its new width (requested first, so
    // updateComplete waits for that render).
    this.requestUpdate();
    this.updateComplete.then(() => {
      if (activeInView && source !== 'programmatic' && source !== 'remote') this._ensureCellVisible(row, col);
      // Narrower columns can shrink the scroll range under the current position
      const gridEl = this._grid;
      if (gridEl && gridEl.scrollLeft !== this._scrollLeft) this._scrollLeft = gridEl.scrollLeft;
    });
    this.dispatchEvent(
      new CustomEvent<ColumnResizeDetail>('column-resize', {
        detail: { columns: this._resizedColumns(deltas, side), source },
        bubbles: true,
        composed: true,
      })
    );
  }

  /** Whether any part of a cell is inside the scrolled data viewport. */
  private _isCellInView(row: number, col: number): boolean {
    const gridEl = this._grid;
    if (!gridEl) return false;
    const left = this._colLeft(col);
    const right = left + this._colWidth(col);
    const top = this._rowTop(row);
    const viewWidth = gridEl.clientWidth - Y11nSpreadsheet.ROW_HEADER_WIDTH;
    const viewHeight = gridEl.clientHeight - this._cellSize.height;
    // Frozen cells are always in view; the others scroll beside the frozen area
    const inX =
      col < this._frozenColCount ||
      (right > this._scrollLeft + this._frozenWidth && left < this._scrollLeft + viewWidth);
    const inY =
      row < this._frozenRowCount ||
      (top + this._cellSize.height > this._scrollTop + this._frozenHeight && top < this._scrollTop + viewHeight);
    return inX && inY;
  }

  /** The columns a resize of `col` applies to: all selected whole columns, if `col` is one of them. */
  private _columnsToResize(col: number): number[] {
    const { start, end } = this._selection.range;
    const wholeColumns = start.row === 0 && end.row === this.rows - 1;
    if (wholeColumns && col >= start.col && col <= end.col) {
      return Array.from({ length: end.col - start.col + 1 }, (_, i) => start.col + i);
    }
    return [col];
  }

  /** Alt+Shift+Left/Right: resize the selected columns from the active column's width. */
  private _resizeSelectedColumns(delta: number): void {
    const { start, end } = this._selection.range;
    const active = this._selection.activeCell.col;
    const width = this._clampWidth(this._colWidth(active) + delta);
    const cols = Array.from({ length: end.col - start.col + 1 }, (_, i) => start.col + i);
    this._announceWidths(cols, this._resizeColumns(cols.map((col) => ({ col, width })), 'user'));
  }

  /** Alt+Shift+0 and header-border double-click: fit columns to their content. */
  private _autoFitUserColumns(cols: number[]): void {
    this._announceWidths(cols, this._resizeColumns(this._fitWidths(cols), 'user'));
  }

  /** Announce the widths after a user resize (also when they didn't change, e.g. at the minimum). */
  private _announceWidths(cols: number[], result: ReturnType<Y11nSpreadsheet['_resizeColumns']>): void {
    if (result === 'cancelled') {
      this._modeAnnouncement = this._t('resizeCancelled');
      return;
    }
    const first = colToLetter(cols[0]);
    const last = colToLetter(cols[cols.length - 1]);
    const widths = new Set(cols.map((c) => Math.round(this._colWidth(c))));
    const single = cols.length === 1;
    this._modeAnnouncement =
      widths.size === 1
        ? this._t(single ? 'columnWidth' : 'columnsWidth', { col: first, first, last, width: [...widths][0] })
        : this._t(single ? 'columnFitted' : 'columnsFitted', { col: first, first, last });
  }

  /**
   * Measure requested columns in one pass over stored cells, including those
   * outside the rendered window. Empty columns revert to their default width.
   */
  private _fitWidths(cols: number[]): Array<{ col: number; width: number | null }> {
    if (!cols.length) return [];
    const widest = new Map<number, number>();
    for (const col of cols) widest.set(col, 0);
    const host = getComputedStyle(this);
    const family = host.fontFamily || 'sans-serif';
    const baseSize = parseFloat(host.fontSize) || 13;
    if (this._measureCanvas === undefined) {
      try {
        this._measureCanvas = document.createElement('canvas').getContext('2d');
      } catch {
        this._measureCanvas = null;
      }
    }
    const ctx = this._measureCanvas;
    for (const [key, cell] of this._internalData) {
      if (!cell.displayValue) continue;
      const pos = parseKey(key);
      const current = widest.get(pos.col);
      if (current === undefined || pos.row >= this.rows) continue;
      const fmt = cell.format;
      const size = fmt?.fontSize ?? baseSize;
      const shown = this._shownText(key, cell);
      let width: number;
      if (ctx) {
        ctx.font = `${fmt?.italic ? 'italic ' : ''}${fmt?.bold ? 'bold ' : ''}${size}px ${family}`;
        width = ctx.measureText(shown).width;
      } else {
        width = shown.length * size * 0.6; // no canvas (e.g. a test DOM): estimate
      }
      if (width > current) widest.set(pos.col, width);
    }
    // Cell padding (2 x 4px), right border, and a little room so text isn't cut off
    return Array.from(widest, ([col, width]) => ({
      col,
      width: width === 0 ? null : this._clampWidth(Math.ceil(width) + 15),
    }));
  }

  /** Pointer drag on a column header's right border: resize with a live preview. */
  private _handleResizerPointerDown(e: PointerEvent): void {
    if (e.button !== 0) return;
    if (this._endEditElsewhere()) {
      e.preventDefault();
      e.stopPropagation();
      return;
    }
    const handle = e.currentTarget as HTMLElement;
    const col = parseInt(handle.dataset.resizeCol!, 10);
    e.preventDefault();
    e.stopPropagation();
    if (this._isEditing) this._commitEdit();

    const cols = this._columnsToResize(col);
    const startX = e.clientX;
    const startWidth = this._colWidth(col);
    const controller = new AbortController();
    const { signal } = controller;
    const setPreview = (preview: typeof this._resizePreview) => {
      this._resizePreview = preview;
      this._colWidthsRevision++;
      this.requestUpdate();
    };

    const onMove = (ev: PointerEvent) => {
      setPreview({ cols, width: this._clampWidth(startWidth + ev.clientX - startX) });
    };
    const finish = (commit: boolean) => {
      controller.abort();
      const width = this._resizePreview?.width;
      setPreview(null);
      if (commit && width !== undefined) {
        this._announceWidths(cols, this._resizeColumns(cols.map((c) => ({ col: c, width })), 'user'));
      }
    };
    this._followGesture(controller, () => finish(false));
    document.addEventListener('pointermove', onMove, { signal });
    document.addEventListener('pointerup', () => finish(true), { signal });
    document.addEventListener('pointercancel', () => finish(false), { signal });
    // Escape cancels the drag, restoring the width
    document.addEventListener(
      'keydown',
      (ev) => {
        if (ev.key !== 'Escape') return;
        ev.preventDefault();
        ev.stopPropagation();
        finish(false);
      },
      { signal, capture: true }
    );
    window.addEventListener('blur', () => finish(false), { signal });
  }

  private _handleResizerDblClick(e: MouseEvent): void {
    e.preventDefault();
    e.stopPropagation();
    if (this._endEditElsewhere()) return;
    const col = parseInt((e.currentTarget as HTMLElement).dataset.resizeCol!, 10);
    this._autoFitUserColumns(this._columnsToResize(col));
  }

  private _undo(): boolean {
    if (this.readOnly || this._pasteInProgress) return false;

    const last = this._undoStack[this._undoStack.length - 1];
    // Left on the stack: it can be undone once the protection allows it again
    if (last && this._refuseHistoryStep(last, 'undo')) return false;
    const batch = this._undoStack.pop();
    if (!batch) return false;
    this.requestUpdate();
    // A change made on another sheet is undone there, in view
    if (!this._showSheetOf(batch, 'undo')) return false;

    if (batch.structure || batch.sort) {
      // Rows, columns and sorts are sequenced: in collaborative mode, a proposal
      if (this.collaborative) return this._propose({ kind: 'history', step: 'undo', batch });
      // Recorded before reverting, for the same reason as in _commitBatch
      this._redoStack.push(batch);
      this._applyStructuralStep(batch, 'undo');
      return true;
    }
    if (batch.commands) return this._stepCommand(batch, 'undo');
    // Only what is still as the change left it (others may have changed it since)
    const { batch: reverted, stale } = this._staleChecked(batch, 'undo');
    if (!reverted) {
      this._modeAnnouncement = this._staleMessage('undo', stale, true);
      return false;
    }
    // Recorded before reverting, for the same reason as in _commitBatch: a
    // change a listener makes while it reverts clears the redo stack
    this._redoStack.push(reverted);
    const count = this._transactionCount;
    this._revertBatch(reverted);
    this._tagBatch(reverted, count);
    this._dispatchFormatChangeForBatch(reverted, 'undo');
    if (stale.cells > 0) this._modeAnnouncement = this._staleMessage('undo', stale, false);
    return true;
  }

  private _redo(): boolean {
    if (this.readOnly || this._pasteInProgress) return false;

    const last = this._redoStack[this._redoStack.length - 1];
    if (last && this._refuseHistoryStep(last, 'redo')) return false;
    const batch = this._redoStack.pop();
    if (!batch) return false;
    this.requestUpdate();
    if (!this._showSheetOf(batch, 'redo')) return false;

    if (batch.structure || batch.sort) {
      if (this.collaborative) return this._propose({ kind: 'history', step: 'redo', batch });
      this._applyStructuralStep(batch, 'redo');
      return true;
    }
    if (batch.commands) return this._stepCommand(batch, 'redo');
    const { batch: redone, stale } = this._staleChecked(batch, 'redo');
    if (!redone) {
      this._modeAnnouncement = this._staleMessage('redo', stale, true);
      return false;
    }
    // Recorded before applying (see _commitBatch)
    this._undoStack.push(redone);
    if (this._undoStack.length > this._maxHistory) {
      this._undoStack.shift();
    }
    const count = this._transactionCount;
    this._applyBatch(redone, 'redo');
    this._tagBatch(redone, count);
    this._dispatchFormatChangeForBatch(redone, 'redo');
    if (stale.cells > 0) this._modeAnnouncement = this._staleMessage('redo', stale, false);
    return true;
  }

  // ─── Undo with others editing ───────────────────────

  /**
   * The part of a cell, width or rule batch that undo (or redo) may still
   * write: each field (a cell's value, its format, a column's width, the
   * rules) only where it still holds what the batch left there, so a change
   * someone made since is never overwritten. Null when nothing is left. The
   * batch returned holds only that part: it is what redo (or undo) gets.
   */
  private _staleChecked(
    batch: CommandBatch,
    step: 'undo' | 'redo'
  ): { batch: CommandBatch | null; stale: StaleSummary } {
    const state = this._sheets.find((s) => s.id === batch.sheetId) ?? this._activeState;
    return staleCheckedBatch(
      batch,
      step,
      this._sheetCells(state),
      this._sheetWidths(state),
      this._sheetRules(state),
      this._remoteWriters.get(state.id)
    );
  }

  /** What to say when undo or redo left out cells others changed since. */
  private _staleMessage(step: 'undo' | 'redo', stale: StaleSummary, nothing: boolean): string {
    return formatStaleMessage(step, stale, nothing, this._l10n);
  }

  /**
   * Undo or redo a row/column change or a sort as others may have edited
   * since: the change (or its inverse) is applied to the cells as they are
   * now, so a co-editor's writes move with their rows, and an undo then puts
   * back what the change destroyed (deleted cells, formulas it turned into
   * `#REF!`, rules, widths) only where it is still as the change left it.
   * Undo puts the batch on the redo stack; redo records the change made now.
   */
  private _applyStructuralStep(batch: CommandBatch, step: 'undo' | 'redo'): void {
    const { batch: fresh } = this._structuralStep(batch, step);
    if (step === 'redo') {
      this._undoStack.push(fresh);
      if (this._undoStack.length > this._maxHistory) this._undoStack.shift();
    }
    this._mutationCount++;
    const state = this._sheets.find((s) => s.id === batch.sheetId) ?? this._activeState;
    fresh.sheetId = state.id;
    if (fresh.structure) this._applyStructureBatch(fresh, 'after', step, state);
    else this._applySortBatch(fresh, 'after', step, state);
  }

  /**
   * The batch that undoes (or redoes) a structure or sort batch now, and the
   * operations it is replayed with elsewhere: the structural operation, then
   * the writes it needs beyond it (what an undo puts back).
   */
  private _structuralStep(batch: CommandBatch, step: 'undo' | 'redo'): { batch: CommandBatch; ops: Operation[] } {
    const state = this._sheets.find((s) => s.id === batch.sheetId) ?? this._activeState;
    const selection = this._sheetSelection(state);
    const target = step === 'undo' ? batch.selectionBefore : batch.selectionAfter;
    if (batch.sort) {
      const { targets, order, detail } = batch.sort;
      let rows = order;
      if (step === 'undo') {
        // Each row's content goes back where it came from
        const back = new Map(order.map((src, i) => [src, targets[i]]));
        rows = targets.map((t) => back.get(t)!);
      }
      const { start, end } = detail.range;
      const fresh: CommandBatch = {
        deltas: [],
        selectionBefore: selection,
        selectionAfter: target,
        operation: 'sort',
        sort: {
          detail: { range: { start: { ...start }, end: { ...end } }, keys: detail.keys.map((k) => ({ ...k })), hasHeader: detail.hasHeader },
          cells: this._computeSortCells(rows, targets, start.col, end.col, state),
          targets: [...targets],
          order: rows,
        },
      };
      const op: Operation = {
        type: 'sort',
        sheet: state.uid,
        range: { start: { ...start }, end: { ...end } },
        keys: detail.keys.map((k) => ({ ...k })),
        hasHeader: detail.hasHeader,
        targets: [...targets],
        order: [...rows],
      };
      const writes: CellWrite[] = [];
      if (step === 'undo') {
        // Where each row's content is now: the row the sort moved it to
        const to = new Map(order.map((src, i) => [src, targets[i]]));
        this._restoreOver(fresh.sort!.cells, batch.sort.cells, state, writes, (row, col, before) => {
          const now = to.get(row) ?? row;
          return { key: cellKey(now, col), raw: this._shiftFormula(before.rawValue, now - row, 0) };
        });
      }
      return { batch: fresh, ops: writes.length > 0 ? [op, { type: 'setCells', sheet: state.uid, cells: writes }] : [op] };
    }

    const structure = batch.structure!;
    const { change } = structure;
    const applied: StructureChange =
      step === 'redo' ? { ...change } : { ...change, kind: change.kind === 'insert' ? 'delete' : 'insert' };
    const fresh = this._structureBatch(applied, state, selection);
    fresh.selectionAfter = target;
    const ops: Operation[] = [{ type: 'structure', sheet: state.uid, ...applied }];
    if (step === 'redo') return { batch: fresh, ops };

    // What the change destroyed, put back where it is still as the change left it
    const writes: CellWrite[] = [];
    this._restoreOver(fresh.structure!.cells, structure.cells, state, writes, (row, col, before) => {
      const p = shiftIndex(change.axis === 'row' ? row : col, change);
      if (p === null) return null;
      return {
        key: change.axis === 'row' ? cellKey(p, col) : cellKey(row, p),
        raw: adjustFormulaForStructureChange(before.rawValue, change, { formulaSheet: state.name }),
      };
    });
    if (writes.length > 0) ops.push({ type: 'setCells', sheet: state.uid, cells: writes });

    const freshStructure = fresh.structure!;
    // Formulas on other sheets that the change rewrote (into #REF!, say)
    const otherWrites = new Map<number, CellWrite[]>();
    for (const other of structure.others ?? []) {
      const sheet = this._sheets.find((s) => s.id === other.sheetId);
      const cell = sheet && this._sheetCells(sheet).get(other.id);
      if (!sheet || !cell || cell.rawValue !== other.after) continue;
      const others = (freshStructure.others ??= []);
      const entry = others.find((o) => o.sheetId === other.sheetId && o.id === other.id);
      if (entry) entry.after = other.before;
      else others.push({ sheetId: other.sheetId, id: other.id, before: cell.rawValue, after: other.before });
      const list = otherWrites.get(sheet.id) ?? [];
      list.push({ key: other.id, value: other.before });
      otherWrites.set(sheet.id, list);
    }
    for (const [sheetId, cells] of otherWrites) {
      ops.push({ type: 'setCells', sheet: this._sheets.find((s) => s.id === sheetId)!.uid, cells });
    }
    // Defined names it rewrote
    if (structure.names) {
      const current = new Map(this._formulaEngine.getNames().map((n) => [foldCase(n.name), n]));
      for (const moved of structure.names) {
        const name = current.get(foldCase(moved.name));
        if (!name || name.formula !== moved.after || name.sheet !== moved.sheet) continue;
        const names = (freshStructure.names ??= []);
        const entry = names.find((n) => foldCase(n.name) === foldCase(moved.name));
        if (entry) entry.after = moved.before;
        else names.push({ name: name.name, sheet: name.sheet, before: name.formula, after: moved.before });
        const sheet = name.sheet ? this._findSheet(name.sheet) : undefined;
        ops.push({ type: 'setName', name: name.name, refersTo: moved.before, sheet: sheet?.uid ?? null });
      }
    }
    // Rules of other sheets and of this one
    for (const rules of structure.otherRules ?? []) {
      const sheet = this._sheets.find((s) => s.id === rules.sheetId);
      if (!sheet || !conditionalRulesEqual(this._sheetRules(sheet), rules.after)) continue;
      const list = (freshStructure.otherRules ??= []);
      const entry = list.find((r) => r.sheetId === rules.sheetId);
      if (entry) entry.after = rules.before;
      else list.push({ sheetId: rules.sheetId, before: rules.after, after: rules.before });
      ops.push({ type: 'setConditionalFormats', sheet: sheet.uid, rules: rules.before.map(cloneConditionalRule) });
    }
    if (batch.conditional && conditionalRulesEqual(this._sheetRules(state), batch.conditional.after)) {
      fresh.conditional = { before: batch.conditional.after, after: batch.conditional.before };
      ops.push({ type: 'setConditionalFormats', sheet: state.uid, rules: batch.conditional.before.map(cloneConditionalRule) });
    }
    // Tables, pivots, charts and sparklines it moved, cut or dropped
    for (const recorded of structure.objects ?? []) {
      const sheet = this._sheets.find((s) => s.id === recorded.sheetId);
      if (!sheet) continue;
      const list = (freshStructure.objects ??= []);
      const entry = list.find((o) => o.sheetId === recorded.sheetId);
      const replayed = entry?.after ?? sheet.objects;
      const restored = restoreObjects(sheet.objects, replayed, recorded);
      if (restored === replayed) continue;
      if (entry) entry.after = restored;
      else list.push({ sheetId: sheet.id, before: sheet.objects, after: restored });
      ops.push(...diffObjects(sheet.uid, sheet.name, (key) => storedCell(this._sheetCells(sheet).get(key)), replayed, restored));
    }
    // Column widths, where they are as the change left them
    if (structure.colWidths && sameWidths(this._sheetWidths(state), structure.colWidths.after)) {
      const replayed = freshStructure.colWidths?.after ?? new Map(this._sheetWidths(state));
      const restored = new Map(structure.colWidths.before);
      freshStructure.colWidths = { before: new Map(this._sheetWidths(state)), after: restored };
      const columns = [...new Set([...replayed.keys(), ...restored.keys()])]
        .filter((c) => replayed.get(c) !== restored.get(c))
        .sort((a, b) => a - b)
        .map((col) => ({ col, width: restored.get(col) ?? null }));
      if (columns.length > 0) ops.push({ type: 'setColumnWidths', sheet: state.uid, columns });
    }
    // The filter is this viewer's own: back as it was, if it is as the change left it
    if (batch.filter && this._filtersEqual(this._sheetFilter(state), batch.filter.after)) {
      fresh.filter = { before: this._sheetFilter(state), after: batch.filter.before };
    }
    return { batch: fresh, ops };
  }

  /**
   * Put back, in a fresh structure or sort batch (`cells`, keyed by where
   * they end up), the cells an earlier change replaced (`recorded`, as they
   * were before it): each field (value, format) only where the cell the
   * change left (found through `now`, which gives its key and what its value
   * was turned into) still holds it. `now` returns null for a cell the change
   * deleted, which comes back whole. The writes this adds are appended to
   * `writes` (for the operations sent with it).
   */
  private _restoreOver(
    cells: StructureCellDelta[],
    recorded: StructureCellDelta[],
    state: SheetState,
    writes: CellWrite[],
    now: (row: number, col: number, before: CellData) => { key: string; raw: string } | null
  ): void {
    restoreOverCells(cells, recorded, this._sheetCells(state), writes, now);
  }

  /**
   * After a co-editor's row/column change or sort on a sheet: the history of
   * that sheet down to the newest local row/column change or sort there
   * follows the cells (keys move, writes to deleted cells go, formulas are
   * rewritten as the stored ones were); that batch and everything older on
   * the sheet are dropped, as their snapshots no longer fit, and so is the
   * sheet's redo history. Formulas other sheets' batches hold that refer to
   * the sheet are rewritten too, so they still match what is stored.
   */
  private _transformHistory(state: SheetState, over: { change: StructureChange } | { sort: { targets: number[]; order: number[]; range: SelectionRange } }, rulesBefore: readonly ConditionalFormatRule[]): void {
    const sid = state.id;
    let newest = -1;
    this._undoStack.forEach((b, i) => {
      if (b.sheetId === sid && (b.structure || b.sort)) newest = i;
    });
    const rulesAfter = this._sheetRules(state);
    const { sort } = over as { sort?: Omit<SortOperation, 'type' | 'sheet'> };
    const by = 'change' in over ? { sheet: state.uid, change: over.change } : ({ type: 'sort', sheet: state.uid, ...sort } as SortOperation);
    const follow = (commands: OperationsBatch) => followBatch(commands, by, this._sheetNames);
    const kept: CommandBatch[] = [];
    this._undoStack.forEach((b, i) => {
      if (b.commands) {
        if (i <= newest && (b.sheetId === sid || JSON.stringify(b.commands).includes(state.uid))) return;
        const commands = follow(b.commands);
        if (commands) kept.push({ ...b, commands });
        return;
      }
      if (b.sheetId === sid) {
        if (i <= newest) return;
        const moved = this._transformBatch(b, state, over, rulesBefore, rulesAfter);
        if (moved) kept.push(moved);
        return;
      }
      kept.push('change' in over ? this._rewriteBatchFormulas(b, state.name, over.change) : b);
    });
    this._undoStack = kept;
    this._redoStack = this._redoStack
      .filter((b) => b.sheetId !== sid)
      .flatMap((b) => {
        if (b.commands) {
          const commands = follow(b.commands);
          return commands ? [{ ...b, commands }] : [];
        }
        return ['change' in over ? this._rewriteBatchFormulas(b, state.name, over.change) : b];
      });
    this._remoteWriters.delete(sid);
    this.requestUpdate();
  }

  /** A cell, width or rule batch of the changed sheet, moved with its cells (null when nothing is left). */
  private _transformBatch(
    batch: CommandBatch,
    state: SheetState,
    over: { change: StructureChange } | { sort: { targets: number[]; order: number[]; range: SelectionRange } },
    rulesBefore: readonly ConditionalFormatRule[],
    rulesAfter: readonly ConditionalFormatRule[]
  ): CommandBatch | null {
    return transformBatchOverRemote(
      batch,
      state.name,
      this._sheetRows(state),
      this._sheetCols(state),
      over,
      rulesBefore,
      rulesAfter,
      (raw, dr, dc) => this._shiftFormula(raw, dr, dc)
    );
  }

  /** A batch of another sheet, its formulas that refer to `sheet` rewritten for a row/column change there. */
  private _rewriteBatchFormulas(batch: CommandBatch, sheet: string, change: StructureChange): CommandBatch {
    const own = this._sheets.find((s) => s.id === batch.sheetId)?.name;
    return rewriteBatchFormulas(batch, own, sheet, change);
  }

  /** Dispatch format-change for any batch that contains format deltas.
   *  NOTE: The event carries the format from the first delta only. For heterogeneous
   *  batches (e.g., paste with varied per-cell formatting), this is an approximation —
   *  the cellIds are accurate but the format may not represent every cell. Consumers
   *  that need per-cell accuracy should read cell data directly. */
  private _dispatchFormatChangeForBatch(batch: CommandBatch, source: 'undo' | 'redo'): void {
    const formatDeltas = batch.deltas.filter(
      (d) => d.formatBefore !== undefined || d.formatAfter !== undefined
    );
    if (formatDeltas.length === 0) return;

    const cellIds = formatDeltas.map((d) => d.id);
    // For undo, the applied format is formatBefore; for redo, formatAfter
    const format: CellFormat = source === 'undo'
      ? (formatDeltas[0].formatBefore ?? {})
      : (formatDeltas[0].formatAfter ?? {});
    this._dispatchFormatChange({ cellIds, format, source });
  }

  // ─── Editing ────────────────────────────────────────

  /** Both opening a choice picker and typing begin a cancelable user edit. */
  private _canStartEdit(key: string): boolean {
    if (this.readOnly || this._isEditing || this._pasteInProgress) return false;
    if (this._isCellLocked(key)) {
      this._modeAnnouncement = this._lockedCellMessage(key);
      return false;
    }

    const cell = this._internalData.get(key);
    const detail: CellEditStartDetail = { cellId: key, value: cell?.rawValue ?? '' };
    const event = new CustomEvent<CellEditStartDetail>('cell-edit-start', {
      detail,
      bubbles: true,
      composed: true,
      cancelable: true,
    });
    return this.dispatchEvent(event);
  }

  private _startEditing(initialValue?: string): void {
    const key = this._getActiveCellKey();
    if (!this._canStartEdit(key)) return;
    const cell = this._internalData.get(key);
    this._editingCellKey = key;
    this._editSheetId = this._activeSheetId;
    // Editing a list edits its items; typing over it replaces it
    this._editListMode = initialValue === undefined && listItemsOf(cell?.rawValue ?? '') !== null;
    this._editValue = initialValue ?? this._editTextFor(cell);
    this._validationMessage = '';
    this._isEditing = true;
    this._editorNeedsCursorReset = true;
    this._modeAnnouncement = this._t('editing', { ref: coordToRef(this._selection.activeCell) });
  }

  /**
   * Commit the inline edit. Returns false if validation rejected the
   * value: with `onInvalid: 'keep'` (keyboard commits) the editor stays open
   * and shows the message; with `'cancel'` (focus moving away) the edit is
   * discarded and the message announced.
   */
  private _commitEdit(onInvalid: 'keep' | 'cancel' = 'cancel'): boolean {
    if (!this._isEditing || !this._editingCellKey) return true;
    if (this._pasteInProgress && onInvalid === 'keep') {
      // A key that commits (Enter, Tab) keeps the editor open, as for a rejected value: the write would be refused
      this._modeAnnouncement = this._t('editWaitsForPaste');
      return false;
    }
    this._returnToEditSheet();

    const key = this._editingCellKey;
    const { value: newValue, format, problem } = this._interpretInput(key, this._editValue, this._editListMode);
    if (problem) return this._refuseEditText(problem, onInvalid);
    if (!this._checkEditValue(key, newValue, onInvalid)) return false;

    this._isEditing = false;
    this._editingCellKey = null;
    this._validationMessage = '';
    this._modeAnnouncement = this._t('editCommitted');

    this._commitRawValue(key, newValue, { validate: false, format });

    // Return focus to the grid, unless the edit ended because the focus went
    // to something outside it
    this._focusCellUnlessOutside();
    return true;
  }

  /**
   * Refuse typed text that cannot be stored as meant (a formula with the
   * locale's decimal separator where an argument separator belongs): the
   * editor stays open with the message, or on a blur the edit is cancelled
   * with it announced, as a rejected value is.
   */
  private _refuseEditText(message: string, onInvalid: 'keep' | 'cancel'): false {
    if (onInvalid === 'keep') {
      this._validationMessage = message;
      this._modeAnnouncement = message;
    } else {
      this._cancelEdit(message);
    }
    return false;
  }

  /**
   * Validate the value being edited in `key`. On rejection, fires
   * `validation-error` and either keeps the editor open with the message or
   * cancels the edit. Unchanged values are not validated.
   */
  private _checkEditValue(key: string, value: string, onInvalid: 'keep' | 'cancel'): boolean {
    if (value === (this._internalData.get(key)?.rawValue ?? '')) return true;
    const message = this._validate(key, value);
    if (!message) return true;
    this._dispatchValidationError({ errors: [{ cellId: key, value, message }], operation: 'edit' });
    if (onInvalid === 'keep') {
      this._validationMessage = message;
      this._modeAnnouncement = this._t('invalidValue', { message });
    } else {
      this._cancelEdit(this._t('invalidValueCancelled', { message }));
    }
    return false;
  }

  /**
   * How typed input is stored in `key`: `15%`, `$1,200`, `2026-01-05` and
   * the like become a number, and the cell gets the number format the input
   * implies, unless it already has a number format of that type (so a custom
   * date pattern survives typing a new date). A plain number typed into a
   * percent cell is a percentage, as with Excel's automatic percent entry:
   * `13` and `0.13` both store 0.13 (numbers of 1 or more are divided by 100).
   * With `raw-input`, or for anything else, the value is stored as typed and
   * `format` is undefined.
   *
   * Text becomes a list (several values in the cell) when `asList` is set
   * (a list's items were edited, or Ctrl+J), and when comma-separated text is
   * typed right below a list, as Excel continues a column of lists.
   */
  private _interpretInput(
    key: string,
    value: string,
    asList = false
  ): { value: string; format?: CellFormat; problem?: string } {
    const read = this._readInput(key, value, asList);
    return read.value.startsWith('=') ? { ...read, value: this._extensions.interpret(read.value, parseKey(key)) } : read;
  }

  private _readInput(
    key: string,
    value: string,
    asList: boolean
  ): { value: string; format?: CellFormat; problem?: string } {
    // A listed label is text even when it resembles a date, number, formula or multi-item list.
    const rule = this._ruleFor(key);
    if (rule?.type === 'list') return { value: choiceInput(rule, value) };
    const locale = this._loc;
    if (locale) {
      // Committing exactly the text the edit started from keeps the stored
      // value, so a no-op edit never rewrites an odd canonical formula
      const existing = this._internalData.get(key);
      if (existing && existing.rawValue !== '' && value === this._editTextFor(existing, key)) return { value: existing.rawValue };
    }
    const separator = locale ? locale.listSeparator.trim() : ',';
    const decimal = locale ? locale.number.decimal : '.';
    const listText = value.trim();
    if (listText !== '' && !listText.startsWith('=')) {
      let list = asList;
      if (!list && !this.rawInput && looksLikeList(listText, separator, decimal)) {
        const { row, col } = parseKey(key);
        list = row > 0 && listItemsOf(this._internalData.get(cellKey(row - 1, col))?.rawValue ?? '') !== null;
      }
      if (list) {
        const items = parseListText(listText, separator, decimal);
        if (items.length > 0) return { value: listToFormula(items) };
      }
    }
    if (locale && value.startsWith('=')) {
      const { text, problems } = canonicalizeFormula(value, locale);
      if (problems.length > 0) {
        return {
          value: text,
          problem: this._l10n.t(this._l10n.strings.grid.strayDecimalSeparator, { separator: locale.formula.argSep }),
        };
      }
      return { value: text };
    }
    if (this.rawInput) {
      // A locale still writes plain numbers canonically; only format inference is off
      if (!locale) return { value };
      const parsed = parseLocalInput(value, locale);
      return { value: parsed && !parsed.numberFormat ? parsed.value : value };
    }
    const existing = this._internalData.get(key)?.format;
    const text = value.trim();
    const plain = locale ? text.replace(locale.number.decimal, '.') : text;
    const plainOk = locale
      ? !text.includes(locale.number.group) && /^[+-]?(\d+\.?\d*|\.\d+)$/.test(plain)
      : /^[+-]?(\d+\.?\d*|\.\d+)$/.test(text);
    const kind = numberFormatKind(existing?.numberFormat);
    if (kind === 'percent' && plainOk) {
      return { value: Math.abs(Number(plain)) >= 1 ? String(parseFloat(`${plain}e-2`)) : String(Number(plain)) };
    }
    if (locale) {
      const parsed = parseLocalInput(value, locale);
      if (!parsed) return { value };
      if (!parsed.numberFormat || kind === parsed.numberFormat.type) return { value: parsed.value };
      return { value: parsed.value, format: { ...existing, numberFormat: parsed.numberFormat } };
    }
    const parsed = parseInput(value);
    if (!parsed) return { value };
    if (kind === parsed.numberFormat.type) return { value: parsed.value };
    return { value: parsed.value, format: { ...existing, numberFormat: parsed.numberFormat } };
  }

  /**
   * The text the inline editor starts with for a cell. Percent and date
   * cells holding a plain number are edited as displayed (`15%`,
   * `2026-01-05`), as in Excel, when that text reads back as the same number;
   * everything else is edited as its raw value. With a locale, the raw value
   * is written as the reader writes it: numbers with its decimal separator,
   * formulas in its syntax (`=SUM(A1;1,5)`), lists with its separator, and a
   * text formula kept only to stay text (`="1.5"`) as the text itself.
   */
  private _editTextFor(cell: CellData | undefined, key = this._getActiveCellKey()): string {
    const raw = cell?.rawValue ?? '';
    // The literal that keeps one choice as text can itself name a different choice.
    const rule = this._ruleFor(key);
    if (rule?.type === 'list') {
      const label = rule.labelsByLiteral.get(raw);
      if (label !== undefined) return label;
    }
    const locale = this._loc;
    // A list is edited as its items: Ann, Bob
    const items = listItemsOf(raw);
    if (items) {
      return locale ? listToText(items, locale.listSeparator.trim(), locale.number.decimal) : listToText(items);
    }
    if (locale) {
      if (raw.startsWith('=')) {
        // `="1.5"`: text that only a formula keeps from reading as a number
        const kept = /^="([^"]*)"$/.exec(raw);
        if (kept && parseLocalInput(kept[1], locale)?.value === raw) return kept[1];
        return localizeFormula(raw, locale);
      }
      if (!CANONICAL_NUMBER_TEXT.test(raw)) return raw;
      const local = raw.replace('.', locale.number.decimal);
      if (this.rawInput || cell?.type !== 'number') return local;
      const shown = this._editedNumber(cell);
      if (shown === null) return local;
      const parsed = parseLocalInput(shown, locale);
      return parsed?.numberFormat && Math.abs(Number(parsed.value) - Number(raw)) < 1e-9 ? shown : local;
    }
    if (this.rawInput || cell?.type !== 'number' || raw.startsWith('=')) return raw;
    const shown = this._editedNumber(cell);
    const parsed = shown === null ? null : parseInput(shown);
    return parsed && Math.abs(Number(parsed.value) - Number(raw)) < 1e-9 ? shown! : raw;
  }

  /** A percent or date literal as it is edited: as displayed, and with a custom code in full. Null for other numbers. */
  private _editedNumber(cell: CellData): string | null {
    const format = cell.format?.numberFormat;
    if (format?.type === 'percent' || format?.type === 'date') return this._shownText('', cell);
    if (format?.type !== 'custom') return null;
    const locale = this._loc ?? undefined;
    const plain = editingFormat(format, Number(cell.rawValue), locale);
    return plain ? formatNumber(Number(cell.rawValue), plain, locale) : null;
  }

  private _cancelEdit(announcement?: string): void {
    this._returnToEditSheet();
    this._isEditing = false;
    this._editingCellKey = null;
    this._validationMessage = '';
    this._modeAnnouncement = announcement ?? this._t('editCancelled');
    this.updateComplete.then(() => this._focusActiveCell());
  }

  // ─── Reference Selection ────────────────────────────

  /**
   * Check if the cursor is at a position in the formula where a cell reference
   * can be inserted (after =, +, -, *, /, &, (, ,, or comparison operators).
   */
  private _isRefPositionInFormula(): boolean {
    if (!this._editValue.startsWith('=')) return false;

    const cursorPos = this._editor?.selectionStart ?? this._editValue.length;
    const before = this._editValue.substring(0, cursorPos).trimEnd();
    if (before === '=') return true;

    const lastChar = before[before.length - 1];
    const locale = this._loc;
    if (locale) {
      // The locale's separators (tr `;` and `\`), not `,`, which is its decimal separator
      const { argSep, arrayCol, arrayRow } = locale.formula;
      return ['+', '-', '*', '/', '^', '&', '(', ':', '{', '<', '>', '=', '@', argSep, arrayCol, arrayRow].includes(lastChar);
    }
    return ['+', '-', '*', '/', '^', '&', '(', ',', ':', ';', '{', '<', '>', '=', '@'].includes(lastChar);
  }

  /**
   * Handle an arrow key press during formula editing to insert or move
   * a cell reference.
   */
  private _handleRefArrow(key: string): void {
    const dRow = key === 'ArrowDown' ? 1 : key === 'ArrowUp' ? -1 : 0;
    const dCol = key === 'ArrowRight' ? 1 : key === 'ArrowLeft' ? -1 : 0;

    if (!this._refMode) {
      // Enter reference mode - start from the editing cell and move
      const { row, col } = this._selection.activeCell;
      const clamped = this._selection.clamp({ row: this._selection.stepRows(row, dRow), col: col + dCol });
      this._refCursorRow = clamped.row;
      this._refCursorCol = clamped.col;
      this._refMode = true;
      this._modeAnnouncement = this._t('refMode', { ref: coordToRef({ row: this._refCursorRow, col: this._refCursorCol }) });

      const cursorPos = this._editor?.selectionStart ?? this._editValue.length;
      this._refInsertStart = cursorPos;
      const ref = this._refText({ row: this._refCursorRow, col: this._refCursorCol });
      this._editValue =
        this._editValue.substring(0, cursorPos) +
        ref +
        this._editValue.substring(cursorPos);
      this._refInsertEnd = cursorPos + ref.length;
    } else {
      // Already in reference mode - move the reference cursor
      const moved = this._selection.clamp({
        row: this._selection.stepRows(this._refCursorRow, dRow),
        col: this._refCursorCol + dCol,
      });
      this._refCursorRow = moved.row;
      this._refCursorCol = moved.col;

      const ref = this._refText({ row: this._refCursorRow, col: this._refCursorCol });
      this._modeAnnouncement = this._t('selecting', { ref });
      this._editValue =
        this._editValue.substring(0, this._refInsertStart) +
        ref +
        this._editValue.substring(this._refInsertEnd);
      this._refInsertEnd = this._refInsertStart + ref.length;
    }

    this._ensureCellVisible(this._refCursorRow, this._refCursorCol);
  }

  /** Whether the cell being edited is on another sheet than the one shown (a reference is being picked there). */
  private get _editingElsewhere(): boolean {
    return this._isEditing && this._editSheetId !== this._activeSheetId;
  }

  /** Show the sheet of the cell being edited again, before the edit ends. */
  private _returnToEditSheet(): void {
    if (!this._editingElsewhere) return;
    const state = this._sheets.find((s) => s.id === this._editSheetId);
    if (state) this._switchSheetView(state, 'user');
  }

  /**
   * The text of a reference picked while editing a formula: `B2`, `B2:C4`,
   * and with the sheet's name when it is picked on another sheet.
   */
  private _refText(a: CellCoord, b: CellCoord = a): string {
    const start = { row: Math.min(a.row, b.row), col: Math.min(a.col, b.col) };
    const end = { row: Math.max(a.row, b.row), col: Math.max(a.col, b.col) };
    const from = this._editingElsewhere || !this._editingCellKey ? null : parseKey(this._editingCellKey);
    const named = this._extensions.reference({ start, end }, from);
    if (named) return named;
    const cells =
      start.row === end.row && start.col === end.col ? coordToRef(start) : `${coordToRef(start)}:${coordToRef(end)}`;
    return (this._editingElsewhere ? sheetPrefix(this._activeState.name) : '') + cells;
  }

  /** Put a picked reference into the formula at the caret, replacing the one being picked. */
  private _insertReference(ref: string): void {
    if (!this._refMode) {
      // Selected text is replaced, as typing would replace it
      const cursorPos = this._editor?.selectionStart ?? this._editValue.length;
      this._refInsertStart = cursorPos;
      this._refInsertEnd = Math.max(cursorPos, this._editor?.selectionEnd ?? cursorPos);
      this._refMode = true;
    }
    this._editValue =
      this._editValue.substring(0, this._refInsertStart) + ref + this._editValue.substring(this._refInsertEnd);
    this._refInsertEnd = this._refInsertStart + ref.length;
  }

  /**
   * A click (or drag) on cells while a formula is being typed where a
   * reference fits: the cell or range goes into the formula.
   */
  private _pickReferenceWithPointer(row: number, col: number, e: PointerEvent): void {
    e.preventDefault();
    this._refPickPointer = true;
    const anchor = { row, col };
    const pick = (head: CellCoord) => {
      this._refCursorRow = head.row;
      this._refCursorCol = head.col;
      const ref = this._refText(anchor, head);
      this._insertReference(ref);
      this._modeAnnouncement = this._t('selecting', { ref });
    };
    pick(anchor);

    const controller = new AbortController();
    const { signal } = controller;
    const onPointerMove = (ev: PointerEvent) => {
      const el = this.shadowRoot?.elementFromPoint(ev.clientX, ev.clientY) as HTMLElement | null;
      const nearest = el?.closest?.('[data-row]') as HTMLElement | null;
      if (!nearest) return;
      const head = { row: parseInt(nearest.dataset.row!, 10), col: parseInt(nearest.dataset.col!, 10) };
      if (head.row !== this._refCursorRow || head.col !== this._refCursorCol) pick(head);
    };
    const onPointerUp = () => {
      controller.abort();
      this._refPickPointer = false;
      // Typing goes on after the reference
      this.updateComplete.then(() => {
        if (!this._isEditing) return;
        this._editor?.focus();
        this._editor?.setSelectionRange(this._refInsertEnd, this._refInsertEnd);
      });
    };
    this._followGesture(controller, onPointerUp, true);
    document.addEventListener('pointermove', onPointerMove, { signal });
    document.addEventListener('pointerup', onPointerUp, { signal });
    document.addEventListener('pointercancel', onPointerUp, { signal });
    window.addEventListener('blur', onPointerUp, { signal });
  }

  /**
   * For grid controls other than cells (headers, resize handles, filter
   * buttons): with a formula open whose cell is on another sheet, the click
   * ends the edit, which shows that sheet again, and does nothing else. What
   * was clicked belonged to the sheet that is no longer shown.
   */
  private _endEditElsewhere(): boolean {
    if (!this._editingElsewhere) return false;
    this._exitRefMode();
    this._commitEdit();
    return true;
  }

  /**
   * Before a user-level method acts on the selection (they are called from
   * toolbars, which do not take the focus from the editor): an edit in
   * progress is committed first, as a click in the grid would. Returns false
   * when the command must be dropped: the edit was open on another sheet
   * (ending it shows that sheet, and the selection there is not what the
   * user was looking at), or it could not be ended.
   */
  private _readyForCommand(): boolean {
    if (this._endEditElsewhere()) return false;
    this._syncPendingData();
    if (this._isEditing) {
      this._exitRefMode();
      this._commitEdit();
    }
    return !this._isEditing;
  }

  private _exitRefMode(): void {
    if (this._refMode) {
      this._modeAnnouncement = this._t('refModeEnded');
    }
    this._refMode = false;
  }

  /**
   * Cycle the cell reference at/before the cursor through reference modes:
   * A1 → $A$1 → A$1 → $A1 → A1
   */
  private _cycleReferenceMode(): void {
    const cursorPos = this._editor?.selectionStart ?? this._editValue.length;
    const text = this._editValue;

    // Find the reference at or just before the cursor
    const refPattern = /(?<![A-Z0-9_.$])(\$?)([A-Z]+)(\$?)(\d+)(?![A-Z0-9_.(])/gi;
    let match: RegExpExecArray | null;
    let bestMatch: RegExpExecArray | null = null;

    while ((match = refPattern.exec(text)) !== null) {
      const start = match.index;
      const end = start + match[0].length;
      // The ref contains or is immediately before the cursor
      if (start <= cursorPos && end >= cursorPos - 1) {
        bestMatch = match;
      }
    }

    if (!bestMatch) return;

    const [full, colDollar, colLetters, rowDollar, rowDigits] = bestMatch;
    const start = bestMatch.index;
    const hasColDollar = colDollar === '$';
    const hasRowDollar = rowDollar === '$';

    let newRef: string;
    if (!hasColDollar && !hasRowDollar) {
      // A1 → $A$1
      newRef = `$${colLetters}$${rowDigits}`;
    } else if (hasColDollar && hasRowDollar) {
      // $A$1 → A$1
      newRef = `${colLetters}$${rowDigits}`;
    } else if (!hasColDollar && hasRowDollar) {
      // A$1 → $A1
      newRef = `$${colLetters}${rowDigits}`;
    } else {
      // $A1 → A1
      newRef = `${colLetters}${rowDigits}`;
    }

    this._editValue = text.substring(0, start) + newRef + text.substring(start + full.length);
    // A reference that is being picked stays the one the next pick replaces
    if (this._refMode && start >= this._refInsertStart && start + full.length <= this._refInsertEnd) {
      this._refInsertEnd += newRef.length - full.length;
    }

    // Adjust cursor position to stay at the end of the reference
    const newCursorPos = start + newRef.length;
    this.updateComplete.then(() => {
      if (this._editor) {
        this._editor.setSelectionRange(newCursorPos, newCursorPos);
      }
    });
  }

  // ─── Focus Management ───────────────────────────────

  /**
   * Move the keyboard focus into the grid: to the active cell, or to the
   * editor while a cell is being edited.
   */
  override focus(options?: FocusOptions): void {
    if (!this.hasUpdated) {
      void this.updateComplete.then(() => this.focus(options));
      return;
    }
    if (this._isEditing && this._editor) this._editor.focus(options);
    else this._focusActiveCell();
  }

  private _focusActiveCell(): void {
    const { row, col } = this._selection.activeCell;
    this._ensureCellVisible(row, col);
    const cellEl = this.shadowRoot?.querySelector(
      `[data-row="${row}"][data-col="${col}"]`
    ) as HTMLElement | null;

    if (cellEl) {
      cellEl.focus();
    }
  }

  // ─── Keyboard Handling ──────────────────────────────

  private _handleGridKeydown(e: KeyboardEvent): void {
    if (this._isEditing) {
      this._handleEditorKeydown(e);
      return;
    }

    const shift = e.shiftKey;
    const ctrl = e.ctrlKey || e.metaKey;

    // Ctrl+Space selects columns, Shift+Space selects rows, both select all.
    // Checked before the printable-character branch, which would otherwise
    // treat Shift+Space as typing a space.
    if (e.key === ' ' && (ctrl || shift) && !e.altKey) {
      e.preventDefault();
      e.stopPropagation();
      this._selectWholeRowsOrColumns(ctrl, shift);
      return;
    }

    // Only stop propagation for keys we actually handle, so unhandled keys
    // (e.g. Tab) propagate normally and focus can leave the grid.
    // Start editing on printable character input. This must run before the
    // shortcut switch so plain letters like "a" or "c" aren't swallowed by the
    // Ctrl+letter cases. Count code points so emoji also start editing.
    if (!ctrl && !e.altKey && [...e.key].length === 1) {
      if (!this.readOnly) {
        e.preventDefault();
        e.stopPropagation();
        this._startEditing(e.key);
      }
      return;
    }

    // Ctrl+Shift+* selects the current region. Also accept the physical
    // shortcut on layouts where Shift+8 produces a different character.
    if (ctrl && !e.altKey && (e.key === '*' || (shift && e.code === 'Digit8') || e.code === 'NumpadMultiply')) {
      e.preventDefault();
      e.stopPropagation();
      const active = this._selection.activeCell;
      const region = this._currentRegion(active.row, active.col);
      this._selection.setSelection(region?.start ?? active, region?.end ?? active, active);
      this._dispatchSelectionChange();
      this._focusCellUnlessOutside();
      return;
    }

    // Insert/delete rows or columns: Ctrl+Shift+= / Ctrl+Alt+= / Ctrl+NumpadAdd
    // and Ctrl+- / Ctrl+Alt+- / Ctrl+NumpadSubtract.
    if (ctrl && this._handleStructureShortcut(e)) return;

    // Ctrl+Alt+D / Ctrl+Alt+R: fill series down / right (the fill handle's
    // keyboard equivalent). Matched by e.code because Option changes e.key on macOS.
    if (ctrl && e.altKey && !shift && (e.code === 'KeyD' || e.code === 'KeyR')) {
      e.preventDefault();
      e.stopPropagation();
      this._fillSeriesInSelection(e.code === 'KeyD' ? 'down' : 'right');
      return;
    }

    // Ctrl+Shift+L: add or remove a filter. Ctrl+Alt+L: reapply it. Views,
    // so allowed in read-only mode. Matched by e.code (Option changes e.key on macOS).
    if (ctrl && e.code === 'KeyL' && (shift !== e.altKey)) {
      e.preventDefault();
      e.stopPropagation();
      if (shift) this.toggleFilter();
      else this._reapplyUserFilter();
      return;
    }

    // Ctrl+PageDown / Ctrl+PageUp (or with Alt, where the browser keeps
    // Ctrl+Page keys for its own tabs): show the next / previous sheet
    if ((ctrl || e.altKey) && !shift && (e.key === 'PageDown' || e.key === 'PageUp') && this._sheets.length > 1) {
      e.preventDefault();
      e.stopPropagation();
      this._stepSheet(e.key === 'PageDown' ? 1 : -1);
      return;
    }

    // Ctrl+J: turn the selected cells into lists (several values in one
    // cell), or lists back into text. Matched by e.code (Option changes e.key on macOS).
    if (ctrl && !e.altKey && !shift && e.code === 'KeyJ') {
      e.preventDefault();
      e.stopPropagation();
      this._toggleListsInSelection();
      return;
    }

    // Keep Alt+Down on filter headers and multi-value cells. Alt+Shift+L
    // reaches a validation picker even when Alt+Down opens another popup.
    if (e.altKey && !ctrl && ((!shift && e.key === 'ArrowDown') || (shift && e.code === 'KeyL'))) {
      const { row, col } = this._selection.activeCell;
      if (!shift && this._isFilterHeader(row, col)) {
        e.preventDefault();
        e.stopPropagation();
        void this.openFilterMenu(col);
        return;
      }
      if (!shift && this._getCell(row, col)?.array) {
        e.preventDefault();
        e.stopPropagation();
        void this.showCellValues();
        return;
      }
      if (this._ruleAt(row, col)?.type === 'list') {
        e.preventDefault();
        e.stopPropagation();
        this._openChoicePicker();
        return;
      }
    }

    // Alt+Shift+F: freeze the rows above and columns left of the active cell,
    // or unfreeze. A view setting, so allowed in read-only mode.
    if (e.altKey && shift && !ctrl && e.code === 'KeyF') {
      e.preventDefault();
      e.stopPropagation();
      this._toggleFreeze();
      return;
    }

    // Alt+Shift+Left / Alt+Shift+Right: narrow / widen the selected columns.
    // Alt+Shift+0: fit them to their content. Allowed in read-only mode.
    if (e.altKey && shift && !ctrl && (e.key === 'ArrowLeft' || e.key === 'ArrowRight' || e.code === 'Digit0')) {
      e.preventDefault();
      e.stopPropagation();
      if (e.code === 'Digit0') {
        const { start, end } = this._selection.range;
        this._autoFitUserColumns(Array.from({ length: end.col - start.col + 1 }, (_, i) => start.col + i));
      } else {
        const step = Y11nSpreadsheet.COL_RESIZE_STEP;
        this._resizeSelectedColumns(e.key === 'ArrowLeft' ? -step : step);
      }
      return;
    }

    // Alt+Shift+Up / Alt+Shift+Down: sort ascending / descending by the
    // active cell's column
    if (e.altKey && shift && !ctrl && (e.key === 'ArrowUp' || e.key === 'ArrowDown')) {
      e.preventDefault();
      e.stopPropagation();
      this.sortSelection(e.key === 'ArrowUp' ? 'ascending' : 'descending');
      return;
    }

    if (this._handleQuickShortcut(e, ctrl, shift)) {
      e.preventDefault();
      e.stopPropagation();
      return;
    }

    let handled = true;

    // Normalize letter keys so shortcuts work with Caps Lock / Shift held.
    const key = ctrl && e.key.length === 1 ? e.key.toLowerCase() : e.key;

    switch (key) {
      case 'ArrowUp':
      case 'ArrowDown':
      case 'ArrowLeft':
      case 'ArrowRight': {
        e.preventDefault();
        const [dRow, dCol] = ARROW_DELTAS[key];
        if (ctrl) {
          // Jump to the edge of the data region (Ctrl/Cmd+Arrow); with Shift,
          // extend the selection from its head to that edge.
          const from = shift ? this._selection.head : this._selection.activeCell;
          const target = findDataEdge(
            from,
            dRow,
            dCol,
            this.rows,
            this.cols,
            (r, c) => this._isCellFilled(r, c),
            (r) => this._isRowHidden(r)
          );
          this._selection.moveTo(target.row, target.col, shift);
        } else {
          this._selection.move(dRow, dCol, shift);
        }
        this._dispatchSelectionChange();
        this.updateComplete.then(() => this._focusActiveCell());
        break;
      }

      case 'Enter':
        e.preventDefault();
        if (!this.readOnly) {
          this._startEditing();
        }
        break;

      case 'F2':
        e.preventDefault();
        if (!this.readOnly) {
          this._startEditing();
        }
        break;

      case 'Escape':
        e.preventDefault();
        this._pendingCut = null;
        this._selection.clearSelection();
        this._dispatchSelectionChange();
        break;

      case 'Delete':
      case 'Backspace':
        e.preventDefault();
        if (!this.readOnly) {
          this._clearSelectedCells();
        }
        break;

      case 'Home':
        e.preventDefault();
        if (ctrl) {
          // With frozen panes, the top-left of the scrolling area (as in Excel)
          this._selection.moveTo(this._visibleRowToward(this._frozenRowCount, 1), this._frozenColCount, shift);
        } else {
          this._selection.moveTo(this._selection.activeCell.row, 0, shift);
        }
        this._dispatchSelectionChange();
        this.updateComplete.then(() => this._focusActiveCell());
        break;

      case 'End':
        e.preventDefault();
        if (ctrl) {
          this._selection.moveTo(this._visibleRowToward(this.rows - 1, -1), this.cols - 1, shift);
        } else {
          this._selection.moveTo(this._selection.activeCell.row, this.cols - 1, shift);
        }
        this._dispatchSelectionChange();
        this.updateComplete.then(() => this._focusActiveCell());
        break;

      case 'PageDown': {
        e.preventDefault();
        const cellHeight = this._cellSize.height;
        const gridEl = this._grid;
        const viewHeight = gridEl?.clientHeight || cellHeight * Y11nSpreadsheet.INITIAL_VIEW_ROWS;
        const pageRows = Math.max(1, Math.floor((viewHeight - this._frozenHeight) / cellHeight) - 1);
        this._selection.move(pageRows, 0, shift);
        this._dispatchSelectionChange();
        this.updateComplete.then(() => this._focusActiveCell());
        break;
      }

      case 'PageUp': {
        e.preventDefault();
        const cellHeight = this._cellSize.height;
        const gridEl = this._grid;
        const viewHeight = gridEl?.clientHeight || cellHeight * Y11nSpreadsheet.INITIAL_VIEW_ROWS;
        const pageRows = Math.max(1, Math.floor((viewHeight - this._frozenHeight) / cellHeight) - 1);
        this._selection.move(-pageRows, 0, shift);
        this._dispatchSelectionChange();
        this.updateComplete.then(() => this._focusActiveCell());
        break;
      }

      case 'a':
        if (ctrl) {
          e.preventDefault();
          this._selection.selectAll();
          this._dispatchSelectionChange();
        } else {
          handled = false;
        }
        break;

      case 'c':
        if (ctrl) {
          e.preventDefault();
          this._handleCopy();
        } else {
          handled = false;
        }
        break;

      case 'x':
        if (ctrl) {
          e.preventDefault();
          this._handleCut();
        } else {
          handled = false;
        }
        break;

      case 'v':
        if (ctrl) {
          e.preventDefault();
          // Ctrl+Shift+V: paste values only
          void this._handlePaste({ mode: shift ? 'values' : 'all', transpose: false });
        } else {
          handled = false;
        }
        break;

      case 'b':
        if (ctrl) {
          e.preventDefault();
          this.toggleFormat('bold');
        } else {
          handled = false;
        }
        break;

      case 'i':
        if (ctrl) {
          e.preventDefault();
          this.toggleFormat('italic');
        } else {
          handled = false;
        }
        break;

      case 'u':
        if (ctrl) {
          e.preventDefault();
          this.toggleFormat('underline');
        } else {
          handled = false;
        }
        break;

      case 'f':
        if (ctrl && !shift) {
          e.preventDefault();
          void this.openFind();
        } else {
          handled = false;
        }
        break;

      case 'd':
        if (ctrl && !shift && !e.altKey) {
          e.preventDefault();
          this._fillSelection('down');
        } else {
          handled = false;
        }
        break;

      case 'r':
        if (ctrl && !shift && !e.altKey) {
          e.preventDefault();
          this._fillSelection('right');
        } else {
          handled = false;
        }
        break;

      case 'y':
        if (ctrl) {
          e.preventDefault();
          this._redo();
        } else {
          handled = false;
        }
        break;

      case 'z':
        if (ctrl) {
          e.preventDefault();
          if (shift) {
            this._redo();
          } else {
            this._undo();
          }
        } else {
          handled = false;
        }
        break;

      default:
        handled = false;
        break;
    }

    if (handled) {
      e.stopPropagation();
    }
  }

  /**
   * Excel shortcuts matched by `e.code`, since Shift and Option change
   * `e.key` (Shift+4 is `$`, Option+= is `≠` on macOS). Returns whether the
   * key was handled.
   *
   * - Alt+=: AutoSum
   * - Ctrl+; / Ctrl+Shift+;: enter today's date / the current time
   * - Ctrl+' / Ctrl+Shift+': edit with the formula / value of the cell above
   * - Ctrl+Shift+1/3/4/5/`: number, date, currency, percent, general format
   * - Alt+Shift+H: announce the active cell with row and column headings
   * - Alt+Shift+S: announce the selection's Sum, Average and Count
   * - Ctrl+Alt+V: open Paste Special
   * - Alt+Shift+C: open the conditional-format rule manager
   * - Alt+Shift+J: go to the next chart of the sheet
   * - Alt+Shift+N: the Insert menu (table, pivot table, chart, sparklines)
   * - Shift+F10 or the Menu key: the commands of the table or pivot table the active cell is in
   * - Alt+Shift+P: announce where the co-editors are
   */
  private _handleQuickShortcut(e: KeyboardEvent, ctrl: boolean, shift: boolean): boolean {
    const alt = e.altKey;
    if (alt && !ctrl && !shift && e.code === 'Equal') {
      this._autoSum();
      return true;
    }
    if (alt && shift && !ctrl && e.code === 'KeyH') {
      this.announceCellContext();
      return true;
    }
    if (alt && shift && !ctrl && e.code === 'KeyS') {
      this._announceSelectionSummary();
      return true;
    }
    if (ctrl && alt && !shift && e.code === 'KeyV') {
      void this.openPasteSpecial();
      return true;
    }
    if (alt && shift && !ctrl && e.code === 'KeyC') {
      void this.openConditionalFormatManager();
      return true;
    }
    if (alt && shift && !ctrl && e.code === 'KeyN') {
      this.openInsertMenu();
      return true;
    }
    if (shift && !ctrl && !alt && e.key === 'F10') return this._openCellMenu(this._selection.activeCell);
    if (e.key === 'ContextMenu' && !ctrl && !alt) return this._openCellMenu(this._selection.activeCell);
    if (this._extensions.key(e)) return true;
    if (alt && shift && !ctrl && e.code === 'KeyP') {
      this._announcePresence();
      return true;
    }
    // Alt+Shift+V: the values of a cell that holds several (also where Alt+Down opens a filter menu)
    if (alt && shift && !ctrl && e.code === 'KeyV') {
      void this.showCellValues();
      return true;
    }
    // Ctrl+F3: the name manager
    if (ctrl && !alt && !shift && e.key === 'F3') {
      void this.openNameManager();
      return true;
    }
    // Ctrl+G: go to a cell, range or name through the Name Box
    if (ctrl && !alt && !shift && e.code === 'KeyG') {
      this.focusNameBox();
      return true;
    }
    if (!ctrl || alt) return false;
    if (e.code === 'Semicolon') {
      if (!this.readOnly) this._startEditing(shift ? currentTimeText() : todayText(this._loc));
      return true;
    }
    if (e.code === 'Quote') {
      this._editFromCellAbove(shift ? 'value' : 'formula');
      return true;
    }
    if (!shift) return false;
    // A locale gives its own date pattern and currency (tr DD.MM.YYYY, ₺)
    const locale = this._loc;
    const formats: Record<string, [NumberFormatOptions | undefined, string]> = {
      Digit1: [{ type: 'number', decimals: 2, thousandsSep: true }, this._t('formatNumber')],
      Digit3: [{ type: 'date', datePattern: locale ? locale.date.pattern : 'YYYY-MM-DD' }, this._t('formatDate')],
      Digit4: [locale ? { type: 'currency', decimals: 2, currencySymbol: locale.currency.symbol } : { type: 'currency', decimals: 2 }, this._t('formatCurrency')],
      Digit5: [{ type: 'percent', decimals: 0 }, this._t('formatPercent')],
      Backquote: [undefined, this._t('formatGeneral')],
    };
    const entry = formats[e.code];
    if (!entry) return false;
    this._applyNumberFormatToSelection(entry[0], entry[1]);
    return true;
  }

  /** Ctrl+Shift+1/3/4/5/`: set (or, with undefined, remove) the selection's number format; `announcement` says which. */
  private _applyNumberFormatToSelection(numberFormat: NumberFormatOptions | undefined, announcement: string): void {
    if (this.readOnly || this._pasteInProgress) return;
    const { cellIds, locked } = this._selectionCellsToFormat();
    if (cellIds.length === 0) return;
    this._applyFormat(cellIds, { numberFormat }, 'user');
    if (locked === 0) this._modeAnnouncement = announcement;
  }

  /**
   * Ctrl+' / Ctrl+Shift+': start editing with the formula (raw value) or the
   * displayed value of the nearest visible cell above, as in Excel.
   */
  private _editFromCellAbove(what: 'formula' | 'value'): void {
    if (this.readOnly) return;
    const { row, col } = this._selection.activeCell;
    let above = row - 1;
    while (above >= 0 && this._isRowHidden(above)) above--;
    if (above < 0) return;
    const cell = this._getCell(above, col);
    this._startEditing(
      what === 'formula' ? this._editTextFor(cell) : this._loc ? this._shownText('', cell) : cell?.displayValue ?? ''
    );
  }

  /**
   * Alt+=: AutoSum. On a single cell, start editing a SUM of the numbers
   * directly above it (or, if there are none, to its left). On a range, write
   * a SUM under each column: in the selection's last row if that row is
   * empty, otherwise in the row below. A single-row range gets its sum to
   * the right instead.
   */
  private _autoSum(): void {
    if (this.readOnly || this._pasteInProgress) return;
    const { start, end } = this._selection.range;
    const isNumber = (r: number, c: number) => this._getCell(r, c)?.type === 'number';

    if (start.row === end.row && start.col === end.col) {
      const { row, col } = start;
      let top = row;
      for (let r = row - 1; r >= 0; r--) {
        if (this._isRowHidden(r)) continue;
        if (!isNumber(r, col)) break;
        top = r;
      }
      let ref = '';
      if (top < row) {
        ref = `${coordToRef({ row: top, col })}:${coordToRef({ row: row - 1, col })}`;
      } else {
        let left = col;
        while (left > 0 && isNumber(row, left - 1)) left--;
        if (left < col) ref = `${coordToRef({ row, col: left })}:${coordToRef({ row, col: col - 1 })}`;
      }
      this._startEditing(this.toLocalFormula(`=SUM(${ref})`));
      return;
    }

    const updates: CellUpdate[] = [];
    if (start.row !== end.row) {
      const rows = this._visibleRowsBetween(start.row, end.row);
      const last = rows[rows.length - 1];
      let lastEmpty = rows.length > 1;
      for (let c = start.col; c <= end.col && lastEmpty; c++) lastEmpty = !this._isCellFilled(last, c);
      const target = lastEmpty ? last : this._visibleRowToward(end.row + 1, 1);
      const sumEnd = lastEmpty ? rows[rows.length - 2] : end.row;
      if (!lastEmpty && (end.row + 1 >= this.rows || target <= end.row)) {
        this._modeAnnouncement = this._t('noRoomBelow');
        return;
      }
      for (let c = start.col; c <= end.col; c++) {
        updates.push({
          id: cellKey(target, c),
          value: `=SUM(${coordToRef({ row: start.row, col: c })}:${coordToRef({ row: sumEnd, col: c })})`,
        });
      }
    } else {
      const lastEmpty = !this._isCellFilled(start.row, end.col);
      const target = lastEmpty ? end.col : end.col + 1;
      if (target >= this.cols) {
        this._modeAnnouncement = this._t('noRoomRight');
        return;
      }
      const sumEnd = lastEmpty ? end.col - 1 : end.col;
      updates.push({
        id: cellKey(start.row, target),
        value: `=SUM(${coordToRef({ row: start.row, col: start.col })}:${coordToRef({ row: start.row, col: sumEnd })})`,
      });
    }
    const batch = this._buildCellBatch(updates, 'edit', this._snapshotSelection());
    const vetted = batch && this._vetUserBatch(batch);
    if (!vetted) return;
    this._modeAnnouncement = this._t('insertedSums', { count: vetted.deltas.length });
    void this._runUserBatch(vetted);
  }

  /**
   * Sum, Average and Count of the selection, as the status bar shows them:
   * Count is the number of non-empty cells; Sum and Average cover the number
   * cells (formula results included) and use the first one's number format.
   * Rows hidden by the filter are left out. Null for a single cell, or when
   * fewer than two cells are filled. Cached until the data or selection changes.
   */
  private _selectionSummary(): SelectionSummary | null {
    const { start, end } = this._selection.range;
    const cacheKey = `${start.row}:${start.col}:${end.row}:${end.col}:${this._mutationCount}:${this._filterRevision}:${this._loc?.tag ?? ''}`;
    if (this._summaryCache?.key === cacheKey) return this._summaryCache.value;

    let count = 0;
    let numbers = 0;
    let sum = 0;
    let format: NumberFormatOptions | undefined;
    let firstNumberKey: string | null = null;
    const visit = (key: string, cell: CellData) => {
      if (!hasContent(cell)) return;
      count++;
      if (cell.type !== 'number') return;
      const n = this._sortNumber(key, cell);
      if (!Number.isFinite(n)) return;
      numbers++;
      sum += n;
      if (firstNumberKey === null || compareKeys(key, firstNumberKey) < 0) {
        firstNumberKey = key;
        format = numberFormatOf(this._formulaEngine, key, cell);
      }
    };
    const area = (end.row - start.row + 1) * (end.col - start.col + 1);
    if (area > this._internalData.size) {
      for (const [key, cell] of this._internalData) {
        const { row, col } = parseKey(key);
        if (row < start.row || row > end.row || col < start.col || col > end.col || this._isRowHidden(row)) continue;
        visit(key, cell);
      }
    } else {
      for (const r of this._visibleRowsBetween(start.row, end.row)) {
        for (let c = start.col; c <= end.col; c++) {
          const key = cellKey(r, c);
          const cell = this._internalData.get(key);
          if (cell) visit(key, cell);
        }
      }
    }

    let value: SelectionSummary | null = null;
    if (area > 1 && count > 1) {
      const locale = this._loc ?? undefined;
      const show = (n: number) =>
        format ? formatNumber(n, format, locale) : this._localNumber(formatSeriesNumber(n));
      value = numbers > 0
        ? { count, sum: show(sum), average: show(sum / numbers) }
        : { count };
    }
    this._summaryCache = { key: cacheKey, value };
    return value;
  }

  /** Alt+Shift+S: announce the selection's Sum, Average and Count. */
  private _announceSelectionSummary(): void {
    const summary = this._selectionSummary();
    if (!summary) {
      this._modeAnnouncement = this._t('summaryNeedsCells');
      return;
    }
    this._modeAnnouncement = summary.sum !== undefined
      ? this._t('summary', { sum: summary.sum, average: summary.average!, count: summary.count })
      : this._t('summaryCountOnly', { count: summary.count });
  }

  // ─── Presence ───────────────────────────────────────

  /** What was last reported with `presence-change` (null before the first update) */
  private _reportedPresence: string | null = null;
  /** `collaborators` on the shown sheet by cell key, for `_renderCell` */
  private _presenceCache: PresenceCache | null = null;

  /** The co-editors on a cell of the sheet shown, those editing first. */
  private _presenceAt(key: string): Collaborator[] | undefined {
    this._presenceCache = buildPresenceCache(this._presenceCache, this.collaborators, this._activeState.uid);
    return this._presenceCache.at.get(key);
  }

  /** The outline, name tag and screen reader text of the co-editors on a cell. */
  private _renderPresence(list: Collaborator[]) {
    return renderPresenceBadge(list, this._l10n);
  }

  /** Alt+Shift+P: announce where every co-editor is. */
  private _announcePresence(): void {
    this._modeAnnouncement = formatPresenceAnnouncement(this.collaborators ?? [], this._sheets, this._l10n);
  }

  /** Fire `presence-change` when the sheet, active cell, selection or editing changed since the last one. */
  private _reportPresence(): void {
    const editing = this._isEditing;
    const editSheet = editing ? this._sheets.find((s) => s.id === this._editSheetId) : undefined;
    const sheet = (editSheet ?? this._activeState).uid;
    const active = editing && this._editingCellKey ? this._editingCellKey : cellKey(this._selection.activeCell.row, this._selection.activeCell.col);
    const { start, end } = this._selection.range;
    const range = { start: { row: start.row, col: start.col }, end: { row: end.row, col: end.col } };
    const detail: PresenceChangeDetail = { sheet, activeCell: active, range, editing };
    const signature = JSON.stringify(detail);
    if (signature === this._reportedPresence) return;
    this._reportedPresence = signature;
    this.dispatchEvent(new CustomEvent<PresenceChangeDetail>('presence-change', { detail, bubbles: true, composed: true }));
  }

  private _renderStatusBar() {
    const summary = this._selectionSummary();
    const hint = this._activeValidationHint();
    return html`
      <div class="ls-status" part="status-bar" title="${this._t('statusTitle')}">
        ${hint ? html`<span class="ls-validation-hint" title=${hint}>${hint}</span>` : nothing}
        ${summary
          ? html`${summary.sum !== undefined
              ? html`<span>${this._t('statusAverage', { value: summary.average! })}</span><span
                    >${this._t('statusCount', { value: summary.count })}</span
                  ><span>${this._t('statusSum', { value: summary.sum })}</span>`
              : html`<span>${this._t('statusCount', { value: summary.count })}</span>`}`
          : nothing}
      </div>
    `;
  }

  private _handleEditorKeydown(e: KeyboardEvent): void {
    e.stopPropagation();

    // Ctrl+; / Ctrl+Shift+;: insert today's date / the current time at the caret
    if ((e.ctrlKey || e.metaKey) && !e.altKey && e.code === 'Semicolon') {
      e.preventDefault();
      const input = e.target as HTMLInputElement;
      const text = e.shiftKey ? currentTimeText() : todayText(this._loc);
      if (typeof input.setRangeText === 'function') {
        input.setRangeText(text, input.selectionStart ?? input.value.length, input.selectionEnd ?? input.value.length, 'end');
        this._editValue = input.value;
      } else {
        this._editValue += text;
      }
      return;
    }

    // Ctrl+PageDown / PageUp (or with Alt) in a formula: show another sheet to pick a reference there
    if (
      (e.ctrlKey || e.metaKey || e.altKey) &&
      !e.shiftKey &&
      (e.key === 'PageDown' || e.key === 'PageUp') &&
      this._sheets.length > 1
    ) {
      e.preventDefault();
      if (this._editValue.startsWith('=')) this._stepSheet(e.key === 'PageDown' ? 1 : -1);
      return;
    }

    // Ctrl+J: commit what was typed as a list (Ann, Bob, Cy → three values in the cell)
    if ((e.ctrlKey || e.metaKey) && !e.altKey && !e.shiftKey && e.code === 'KeyJ') {
      e.preventDefault();
      this._exitRefMode();
      this._editListMode = true;
      this._commitEdit('keep');
      return;
    }

    switch (e.key) {
      case 'Enter':
        e.preventDefault();
        this._exitRefMode();
        if (e.ctrlKey || e.metaKey) {
          // Ctrl/Cmd+Enter: write the value into every selected cell, stay put
          this._commitEditToSelection();
          break;
        }
        if (!this._commitEdit('keep')) break;
        // Enter moves down after committing, Shift+Enter moves up
        this._selection.move(e.shiftKey ? -1 : 1, 0);
        this._dispatchSelectionChange();
        this.updateComplete.then(() => this._focusActiveCell());
        break;

      case 'Tab':
        e.preventDefault();
        this._exitRefMode();
        if (!this._commitEdit('keep')) break;
        if (e.shiftKey) {
          this._selection.move(0, -1);
        } else {
          this._selection.move(0, 1);
        }
        this._dispatchSelectionChange();
        this.updateComplete.then(() => this._focusActiveCell());
        break;

      case 'Escape':
        e.preventDefault();
        this._exitRefMode();
        this._cancelEdit();
        break;

      case 'ArrowUp':
      case 'ArrowDown':
      case 'ArrowLeft':
      case 'ArrowRight':
        if (this._refMode || this._isRefPositionInFormula()) {
          e.preventDefault();
          this._handleRefArrow(e.key);
        }
        break;

      case 'f':
      case 'F':
        if (e.ctrlKey || e.metaKey) {
          e.preventDefault();
          this._exitRefMode();
          void this.openFind();
        }
        break;

      case 'F4':
        if (this._editValue.startsWith('=')) {
          e.preventDefault();
          this._cycleReferenceMode();
        }
        break;
    }
  }

  /**
   * Keyboard insertion/deletion of rows or columns. Acts on whole-row or
   * whole-column selections (Shift+Space / Ctrl+Space); with any other
   * selection it announces how to select rows or columns first.
   *
   * @returns true if the key was an insert/delete shortcut
   */
  private _handleStructureShortcut(e: KeyboardEvent): boolean {
    const insert =
      e.code === 'NumpadAdd' || e.key === '+' || ((e.shiftKey || e.altKey) && e.code === 'Equal');
    const remove =
      !e.shiftKey && (e.code === 'NumpadSubtract' || e.code === 'Minus' || e.key === '-');
    if (!insert && !remove) return false;
    e.preventDefault();
    e.stopPropagation();

    if (this.readOnly) {
      this._modeAnnouncement = this._t('readOnly');
      return true;
    }
    const { start, end } = this._selection.range;
    const wholeRows = start.col === 0 && end.col === this.cols - 1;
    const wholeCols = start.row === 0 && end.row === this.rows - 1;
    if (this._refuseOnProtectedSheet(structureRefusal(insert ? 'insert' : 'delete', wholeCols && !wholeRows ? 'col' : 'row'))) {
      return true;
    }
    if (!wholeRows && !wholeCols) {
      this._modeAnnouncement = this._t('selectWholeRowsOrColumns');
      return true;
    }
    // A whole-grid selection counts as rows
    const axis = wholeRows ? 'row' : 'col';
    const index = axis === 'row' ? start.row : start.col;
    const count = axis === 'row' ? end.row - start.row + 1 : end.col - start.col + 1;
    if (remove && count >= (axis === 'row' ? this.rows : this.cols)) {
      this._modeAnnouncement = this._t(axis === 'row' ? 'cannotDeleteEveryRow' : 'cannotDeleteEveryColumn');
      return true;
    }
    this._changeStructure({ axis, kind: insert ? 'insert' : 'delete', index, count }, 'user');
    this.updateComplete.then(() => this._focusActiveCell());
    return true;
  }

  private _isCellFilled(row: number, col: number): boolean {
    const cell = this._internalData.get(cellKey(row, col));
    return hasContent(cell);
  }

  /**
   * Ctrl+Space: select the full columns spanned by the selection.
   * Shift+Space: select the full rows. Both: select all.
   * The active cell stays where it is.
   */
  private _selectWholeRowsOrColumns(columns: boolean, rows: boolean): void {
    const sel = this._selection;
    const active = sel.activeCell;
    if (columns && rows) {
      sel.selectAll();
    } else if (columns) {
      sel.selectColumns(sel.anchor.col, sel.head.col, active);
    } else {
      sel.selectRows(sel.anchor.row, sel.head.row, active);
    }
    this._dispatchSelectionChange();
    this.updateComplete.then(() => this._focusActiveCell());
  }

  // ─── Row / Column Headers ───────────────────────────

  /**
   * Pointer selection on row/column headers: click selects the row or
   * column, Shift+click extends from the selection's anchor, and dragging
   * across headers selects a span. The active cell moves into the clicked
   * column (or row) but keeps its row (or column), so the view doesn't jump.
   */
  private _handleHeaderPointerDown(e: PointerEvent): void {
    if (e.button !== 0) return;
    if (this._endEditElsewhere()) {
      e.preventDefault();
      e.stopPropagation();
      return;
    }
    const headerEl = (e.target as HTMLElement).closest(
      '[data-header-col], [data-header-row]'
    ) as HTMLElement | null;
    if (!headerEl) return;
    e.preventDefault();

    if (this._isEditing) this._commitEdit();

    const isCol = headerEl.dataset.headerCol !== undefined;
    const attr = isCol ? 'headerCol' : 'headerRow';
    const index = parseInt(headerEl.dataset[attr]!, 10);
    const sel = this._selection;
    const from = e.shiftKey ? (isCol ? sel.anchor.col : sel.anchor.row) : index;

    const select = (to: number) => {
      const lo = Math.min(from, to);
      const hi = Math.max(from, to);
      const active = sel.activeCell;
      if (isCol) {
        const col = e.shiftKey && active.col >= lo && active.col <= hi ? active.col : from;
        sel.selectColumns(from, to, { row: active.row, col });
      } else {
        const row = e.shiftKey && active.row >= lo && active.row <= hi ? active.row : from;
        sel.selectRows(from, to, { row, col: active.col });
      }
      this._dispatchSelectionChange();
      // Keep DOM focus on the active cell, which a drag can move
      this.updateComplete.then(() => this._focusActiveCell());
    };

    select(index);

    const controller = new AbortController();
    const { signal } = controller;
    let last = index;
    const onPointerMove = (ev: PointerEvent) => {
      const el = this.shadowRoot?.elementFromPoint(ev.clientX, ev.clientY) as HTMLElement | null;
      const over = el?.closest?.(isCol ? '[data-header-col]' : '[data-header-row]') as HTMLElement | null;
      if (!over) return;
      const to = parseInt(over.dataset[attr]!, 10);
      if (to !== last) {
        last = to;
        select(to);
      }
    };
    const end = () => controller.abort();
    this._followGesture(controller, end);
    document.addEventListener('pointermove', onPointerMove, { signal });
    document.addEventListener('pointerup', end, { signal });
    document.addEventListener('pointercancel', end, { signal });
    window.addEventListener('blur', end, { signal });
  }

  // ─── Select All (Corner Header) ─────────────────────

  private _handleSelectAll(): void {
    if (this._endEditElsewhere()) return;
    this._selection.selectAll();
    this._dispatchSelectionChange();
    this.updateComplete.then(() => this._focusActiveCell());
  }

  private _handleCornerKeydown(e: KeyboardEvent): void {
    if (e.key === 'Enter' || e.key === ' ') {
      e.preventDefault();
      // Keep the grid handler from also treating this key as "start editing".
      e.stopPropagation();
      this._handleSelectAll();
    }
  }

  // ─── Mouse Handling ─────────────────────────────────

  private _handleCellPointerDown(e: PointerEvent): void {
    const target = e.target as HTMLElement;
    const cellEl = target.closest('[data-row]') as HTMLElement | null;
    if (!cellEl) return;

    const row = parseInt(cellEl.dataset.row!, 10);
    const col = parseInt(cellEl.dataset.col!, 10);

    if (this._isEditing) {
      // In a formula, where a reference fits, the click picks the cell
      if (e.button === 0 && this._editValue.startsWith('=') && (this._refMode || this._isRefPositionInFormula())) {
        this._pickReferenceWithPointer(row, col, e);
        return;
      }
      // Otherwise it commits the edit
      const shown = this._activeSheetId;
      this._commitEdit();
      // The edit was on another sheet, which is shown again: the click was not for it
      if (this._activeSheetId !== shown) return;
    }

    this._selection.startSelection(row, col, e.shiftKey);
    this._dispatchSelectionChange();
    cellEl.focus();

    // Set up drag tracking on the document with guaranteed cleanup
    const controller = new AbortController();
    const { signal } = controller;

    const cleanup = () => controller.abort();

    const onPointerMove = (ev: PointerEvent) => {
      // Find the cell under the pointer
      const el = this.shadowRoot?.elementFromPoint(ev.clientX, ev.clientY) as HTMLElement | null;
      const nearest = el?.closest?.('[data-row]') as HTMLElement | null;
      if (nearest) {
        const r = parseInt(nearest.dataset.row!, 10);
        const c = parseInt(nearest.dataset.col!, 10);
        this._selection.extendSelection(r, c);
        this._dispatchSelectionChange();
      }
    };

    const onPointerUp = () => {
      this._selection.endSelection();
      cleanup();
    };

    this._followGesture(controller, onPointerUp);
    document.addEventListener('pointermove', onPointerMove, { signal });
    document.addEventListener('pointerup', onPointerUp, { signal });
    document.addEventListener('pointercancel', onPointerUp, { signal });
    window.addEventListener('blur', onPointerUp, { signal });
  }

  private _handleCellDblClick(e: MouseEvent): void {
    if (this.readOnly) return;
    const target = e.target as HTMLElement;
    const cellEl = target.closest('[data-row]') as HTMLElement | null;
    if (!cellEl) return;

    const row = parseInt(cellEl.dataset.row!, 10);
    const col = parseInt(cellEl.dataset.col!, 10);
    this._selection.moveTo(row, col);
    this._startEditing();
  }

  // ─── Clipboard ──────────────────────────────────────

  /** Point the clipboard at the reader's locale: shown text out, external text read in it. */
  private _syncClipboardLocale(): void {
    const locale = this._loc;
    this._clipboardManager.textOf = locale ? (key, cell) => this._shownText(key, cell) : null;
    this._clipboardManager.readExternal = locale ? (text) => canonicalLiteral(text, locale) : null;
  }

  private async _handleCopy(): Promise<void> {
    this._pendingCut = null;
    this._syncClipboardLocale();
    // Rows hidden by the filter are not copied
    const range = this._selection.range;
    await this._clipboardManager.copy(this._internalData, range, this._visibleRowsIn(range), this._computedValue);
  }

  private _cutInFlight: Promise<void> | null = null;

  private _handleCut(): Promise<void> {
    const work = this._cut().finally(() => {
      if (this._cutInFlight === work) this._cutInFlight = null;
    });
    this._cutInFlight = work;
    return this._whilePending(work);
  }

  private async _cut(): Promise<void> {
    if (this.readOnly || this._pasteInProgress) return;

    const mutations = this._mutationCount;
    // The clear itself accounts for one mutation. Any other edit (including
    // one made by a change listener), undo or sheet switch cancels the move.
    const cut = { formulas: new Set<string>(), mutations: mutations + 1, claimed: false };
    this._pendingCut = cut;
    const range = this._selection.range;
    this._syncClipboardLocale();
    const keysToDelete = await this._clipboardManager.cut(
      this._internalData,
      range,
      this._visibleRowsIn(range),
      this._computedValue
    );
    if (this._pendingCut !== cut) return; // Escaped or superseded during the write
    // The grid changed while the clipboard was being written (rows moved, data
    // replaced, cells edited): clearing the saved coordinates could erase
    // something other than what was copied, so leave the data alone.
    if (this._changedSince(mutations)) {
      this._modeAnnouncement = this._t('cutStale');
      return;
    }
    if (this._pasteInProgress) {
      this._modeAnnouncement = this._t('cutBusy');
      return;
    }

    const updates: Array<{ id: string; value: string }> = [];
    const selection = this._snapshotSelection();
    for (const key of keysToDelete) {
      if (this._internalData.has(key)) {
        updates.push({ id: key, value: '' });
      }
    }

    const batch = this._buildCommandBatch(updates, 'cut', selection, selection);
    const vetted = batch && this._vetUserBatch(batch);
    if (vetted && this._pendingCut === cut) {
      for (const { id, before, after } of vetted.deltas) {
        if (after === '' && before.startsWith('=')) cut.formulas.add(id);
      }
      this._executeUserBatch(vetted);
    }
    if (cut.formulas.size === 0 && this._pendingCut === cut) this._pendingCut = null;
  }

  /**
   * The cell a fill copies from. A value spilled into it by a formula is
   * filled as a plain value, unless the formula is part of what is filled
   * from: then the copy of the formula spills it again, and the cell is empty.
   */
  private _fillSource(key: string, inSource: (row: number, col: number) => boolean): CellData | undefined {
    const cell = this._internalData.get(key);
    if (!cell || cell.spilledFrom === undefined || cell.rawValue !== '') return cell;
    const { spilledFrom, array: _array, ...rest } = cell;
    const anchor = parseKey(spilledFrom);
    // As a copy would write it: text that reads like a number stays text, several values stay several
    return {
      ...rest,
      rawValue: inSource(anchor.row, anchor.col) ? '' : computedLiteral(key, cell, this._computedValue),
    };
  }

  /** A formula cell's unformatted result, which a values-only paste writes. */
  private _computedValue = (key: string, cell: CellData): string =>
    cell.array ? arrayToFormula(cell.array) : this._formulaEngine.resultFor(key, cell.rawValue).displayValue;

  private _handlePaste(options: Required<PasteSpecialOptions> = { mode: 'all', transpose: false }): Promise<void> {
    return this._whilePending(this._paste(options));
  }

  private async _paste(options: Required<PasteSpecialOptions>): Promise<void> {
    if (this.readOnly || this._pasteInProgress) return;

    // Paste anchors at the top-left of the selection (not the head, which may
    // be the bottom-right corner after a Shift+arrow or drag selection).
    const { row, col } = this._selection.range.start;
    const revision = this._structureRevision;
    const sheetId = this._activeSheetId;
    const generation = this._generationOf(sheetId);
    const filterRevision = this._filterRevision;
    const dataRef = this._lastSyncedDataRef;
    // Pasted rows go to the visible rows from the anchor down, skipping
    // rows hidden by the filter (worked out when the paste is read)
    const targets = this._filter ? this._visibleRowsBetween(row, this.rows - 1) : null;
    const rowFor = targets ? (i: number) => targets[i] ?? -1 : undefined;
    this._syncClipboardLocale();
    const cut = this._pendingCut;
    // Keep the destination captured at paste time, but wait until the source
    // has actually been cleared before choosing move or copy semantics.
    if (this._cutInFlight) {
      await this._cutInFlight;
      if (this._pendingCut && this._pendingCut !== cut) return;
    }
    const updates = await this._clipboardManager.paste(row, col, this.rows, this.cols, rowFor, {
      values: options.mode === 'values',
      transpose: options.transpose,
      movedFormulas: () => {
        if (options.mode !== 'all' || options.transpose || !cut || this._pendingCut !== cut) return;
        if (cut.claimed || this._changedSince(cut.mutations)) return;
        // Two clipboard reads can finish together, before either paste commits.
        cut.claimed = true;
        return cut.formulas;
      },
    });
    if (cut) cut.claimed = false;

    if (!updates || updates.length === 0) return;
    if (
      revision !== this._structureRevision ||
      generation !== this._generationOf(sheetId) ||
      filterRevision !== this._filterRevision ||
      dataRef !== this.data
    ) {
      this._modeAnnouncement = this._t('pasteStale');
      return;
    }
    if (this._pasteInProgress) {
      this._modeAnnouncement = this._t('pasteBusy');
      return;
    }

    const selection = this._snapshotSelection();
    let cellUpdates: CellUpdate[];
    if (options.mode === 'formats') {
      if (!updates.some((u) => u.format)) {
        this._modeAnnouncement = this._t('noFormatsToPaste');
        return;
      }
      // Each target keeps its value and takes the copied cell's format (or none)
      cellUpdates = updates.map((u) => ({
        id: u.id,
        value: this._internalData.get(u.id)?.rawValue ?? '',
        format: u.format ?? null,
      }));
    } else if (options.mode === 'values') {
      // Targets keep their formats
      cellUpdates = updates.map((u) => ({ id: u.id, value: u.value }));
    } else {
      // Pasted formats replace the target's; cells pasted without one keep theirs.
      cellUpdates = updates.map((u) => ({ id: u.id, value: u.value, format: u.format }));
    }
    const batch = this._buildCellBatch(cellUpdates, 'paste', selection);
    // Pasting onto identical cells is a completed paste. A veto can still be retried.
    if (!batch && this._pendingCut === cut) this._pendingCut = null;
    const vetted = batch && this._vetUserBatch(batch);
    if (!vetted) return;
    // Keep the rejection announcement when some targets were skipped.
    if (batch && vetted.deltas.length === batch.deltas.length && (options.mode !== 'all' || options.transpose)) {
      const what = options.mode === 'values' ? 'Values' : options.mode === 'formats' ? 'Formats' : 'Cells';
      this._modeAnnouncement = this._t(`pasted${what}${options.transpose ? 'Transposed' : ''}` as const);
    }
    if (this._pendingCut === cut) this._pendingCut = null;
    await this._runUserBatch(vetted);
  }

  /** Paste Special dialog: close it, optionally returning focus to the grid. */
  private _closePasteSpecial(focusCell: boolean): void {
    this._pasteSpecialCleanup?.();
    this._pasteSpecialCleanup = null;
    if (!this._pasteSpecial) return;
    this._pasteSpecial = null;
    if (focusCell) this._returnFocus();
  }

  private _applyPasteSpecial(): void {
    const options = this._pasteSpecial;
    if (!options) return;
    this._closePasteSpecial(true);
    void this._handlePaste(options);
  }

  private _handlePasteSpecialKeydown(e: KeyboardEvent): void {
    e.stopPropagation();
    const target = e.target as HTMLElement;
    if (e.key === 'Escape') {
      e.preventDefault();
      this._closePasteSpecial(true);
      this._modeAnnouncement = this._t('pasteSpecialClosed');
    } else if (e.key === 'Enter' && target.tagName !== 'BUTTON') {
      e.preventDefault();
      this._applyPasteSpecial();
    } else if (e.key === 'Tab') {
      // Modal: keep focus inside
      const dialog = e.currentTarget as HTMLElement;
      const focusables = [...dialog.querySelectorAll<HTMLElement>('input:checked[type=radio], input[type=checkbox], button')];
      const first = focusables[0];
      const last = focusables[focusables.length - 1];
      const current = this.shadowRoot?.activeElement;
      if (e.shiftKey && current === first) {
        e.preventDefault();
        last?.focus();
      } else if (!e.shiftKey && current === last) {
        e.preventDefault();
        first?.focus();
      }
    }
  }

  private _renderPasteSpecial(options: Required<PasteSpecialOptions>) {
    const modes: Array<[PasteMode, string]> = [
      ['all', this._t('pasteAll')],
      ['values', this._t('pasteValues')],
      ['formats', this._t('pasteFormats')],
    ];
    return html`
      <div
        class="ls-paste-special"
        role="dialog"
        aria-modal="true"
        aria-labelledby="paste-special-title"
        @keydown="${this._handlePasteSpecialKeydown}"
      >
        <div id="paste-special-title" class="ls-paste-special-title">${this._t('pasteSpecialTitle')}</div>
        <fieldset class="ls-paste-special-group">
          <legend>${this._t('pasteLegend')}</legend>
          ${modes.map(
            ([mode, label]) => html`
              <label class="ls-filter-option">
                <input
                  type="radio"
                  name="paste-mode"
                  value="${mode}"
                  .checked=${options.mode === mode}
                  @change="${() => (this._pasteSpecial = { ...options, mode })}"
                />
                <span>${label}</span>
              </label>
            `
          )}
        </fieldset>
        <label class="ls-filter-option">
          <input
            type="checkbox"
            .checked=${options.transpose}
            @change="${(e: Event) =>
              (this._pasteSpecial = { ...options, transpose: (e.target as HTMLInputElement).checked })}"
          />
          <span>${this._t('transpose')}</span>
        </label>
        <div class="ls-filter-row ls-filter-buttons">
          <button type="button" class="ls-filter-ok" @click="${this._applyPasteSpecial}">${this._t('ok')}</button>
          <button type="button" class="ls-filter-action" @click="${() => this._closePasteSpecial(true)}"
            >${this._t('cancel')}</button
          >
        </div>
      </div>
    `;
  }

  /**
   * Apply a command batch progressively in chunks, yielding to the event loop
   * between chunks via requestAnimationFrame to keep the UI responsive.
   */
  private _applyBatchProgressive(batch: CommandBatch): Promise<boolean> {
    const sheetId = this._activeSheetId;
    const generation = this._generationOf(sheetId);
    return new Promise((resolve) => {
      const deltas = batch.deltas;
      // Stage mixed batches off-grid. A render between frames must never see
      // new inputs beside uncalculated formulas. Literal-only fills stay progressive.
      const staged: GridData | undefined = deltas.some((d) => d.after.startsWith('=')) ? new Map() : undefined;
      let offset = 0;

      const applyChunk = () => {
        // The data was replaced between frames: the rest of this batch (and
        // its history entry) would apply to cells it was never built for.
        if (generation !== this._generationOf(sheetId)) {
          resolve(false);
          return;
        }
        this._mutationCount++;
        const end = Math.min(offset + Y11nSpreadsheet.PASTE_CHUNK_SIZE, deltas.length);

        const written: string[] = [];
        for (let i = offset; i < end; i++) {
          const delta = deltas[i];
          this._applyRawValueByString(delta.id, delta.after, this._activeState, staged);
          if ('formatAfter' in delta) {
            this._applyCellFormat(delta.id, delta.formatAfter, this._activeState, staged);
          }
          if (!staged) written.push(delta.id);
        }
        // Frames drawn before the batch is finalized must not show stale conditional formats
        if (!staged) this._contentChanged(written);

        offset = end;

        if (offset < deltas.length) {
          if (!staged) this.requestUpdate();
          requestAnimationFrame(applyChunk);
        } else {
          if (staged) {
            for (const { id } of deltas) {
              const cell = staged.get(id);
              if (cell) this._internalData.set(id, cell);
              else this._internalData.delete(id);
            }
          }
          this._finalizeBatch(batch, 'user', 'after');
          resolve(true);
        }
      };

      applyChunk();
    });
  }

  // ─── Cell Clearing ──────────────────────────────────

  private _clearSelectedCells(): void {
    if (this._pasteInProgress) return;
    const range = this._selection.range;
    const updates: Array<{ id: string; value: string }> = [];
    const selection = this._snapshotSelection();

    const { start, end } = range;
    const area = (end.row - start.row + 1) * (end.col - start.col + 1);
    if (area > this._internalData.size) {
      // A whole-sheet selection can dwarf the cells that actually exist. Keep
      // before-change and undo in reading order even for unordered input.
      const selected: CellCoord[] = [];
      for (const [key, cell] of this._internalData) {
        if (cell.rawValue === '') continue;
        const { row, col } = parseKey(key);
        if (row < start.row || row > end.row || col < start.col || col > end.col || this._isRowHidden(row)) continue;
        selected.push({ row, col });
      }
      selected.sort((a, b) => a.row - b.row || a.col - b.col);
      for (const { row, col } of selected) updates.push({ id: cellKey(row, col), value: '' });
    } else {
      for (const r of this._visibleRowsBetween(start.row, end.row)) {
        for (let c = start.col; c <= end.col; c++) {
          const key = cellKey(r, c);
          if (this._internalData.has(key)) updates.push({ id: key, value: '' });
        }
      }
    }

    const batch = this._buildCommandBatch(updates, 'clear', selection, selection);
    const vetted = batch && this._vetUserBatch(batch);
    if (vetted) {
      this._executeUserBatch(vetted);
    }
  }

  // ─── Fill ───────────────────────────────────────────

  /**
   * Fill down (Ctrl+D) or right (Ctrl+R): copy the first row/column of the
   * selection into the rest of it, shifting relative formula references and
   * copying formats. With a single row/column selected, copies from the
   * row above / column to the left instead.
   */
  private _fillSelection(direction: 'down' | 'right'): void {
    if (this.readOnly || this._pasteInProgress) return;
    const { start, end } = this._selection.range;
    const down = direction === 'down';

    // Rows hidden by the filter are neither source nor target
    const rows = this._visibleRowsBetween(start.row, end.row);
    const cols = Array.from({ length: end.col - start.col + 1 }, (_, i) => start.col + i);
    const along = down ? rows : cols;
    if (along.length === 0) return;
    let source = along[0];
    let targets = along.slice(1);
    if (targets.length === 0) {
      // A single row (column): copy from the one above (to the left)
      const before = down ? this._selection.stepRows(source, -1) : source - 1;
      if (before < 0 || before === source) return;
      targets = [source];
      source = before;
    }

    const updates: CellUpdate[] = [];
    for (const target of targets) {
      for (const cross of down ? cols : rows) {
        const srcKey = down ? cellKey(source, cross) : cellKey(cross, source);
        const dstKey = down ? cellKey(target, cross) : cellKey(cross, target);
        const src = this._fillSource(srcKey, (r, c) =>
          down ? r === source && cols.includes(c) : c === source && rows.includes(r)
        );
        const offset = target - source;
        updates.push({
          id: dstKey,
          value: this._shiftFormula(src?.rawValue ?? '', down ? offset : 0, down ? 0 : offset),
          format: src?.format ?? null,
        });
      }
    }

    const batch = this._buildCellBatch(updates, 'fill', this._snapshotSelection());
    const vetted = batch && this._vetUserBatch(batch);
    if (vetted) void this._runUserBatch(vetted);
  }

  /**
   * Keyboard fill series (Ctrl+Alt+D / Ctrl+Alt+R): the leading rows (or
   * columns) of the selection that contain data are the source, and the rest
   * of the selection is filled from them exactly as a fill-handle drag would,
   * so `1, 2` followed by empty cells continues as `3, 4, ...`.
   */
  private _fillSeriesInSelection(direction: 'down' | 'right'): void {
    if (this.readOnly || this._pasteInProgress) return;
    const range = this._selection.range;
    const down = direction === 'down';
    const rows = this._visibleRowsBetween(range.start.row, range.end.row);
    const cols = Array.from({ length: range.end.col - range.start.col + 1 }, (_, i) => range.start.col + i);
    const along = down ? rows : cols;
    const cross = down ? cols : rows;

    // The leading lines with data are the seed (hidden rows don't count)
    let seeds = 0;
    while (
      seeds < along.length &&
      cross.some((x) => (down ? this._isCellFilled(along[seeds], x) : this._isCellFilled(x, along[seeds])))
    ) {
      seeds++;
    }
    const seedEnd = along[seeds - 1];
    if (down && seeds > 0 && seeds === along.length && this._fillDownToAdjacentData()) {
      this.updateComplete.then(() => this._focusActiveCell());
      return;
    }
    if (seeds === 0 || seeds === along.length) {
      this._modeAnnouncement = this._t(down ? 'fillNeedsSeedsBelow' : 'fillNeedsSeedsRight');
      return;
    }
    const source: SelectionRange = {
      start: { ...range.start },
      end: down ? { row: seedEnd, col: range.end.col } : { row: range.end.row, col: seedEnd },
    };
    this._autoFill(source, { start: { ...range.start }, end: { ...range.end } });
    this.updateComplete.then(() => this._focusActiveCell());
  }

  /**
   * Fill-handle drag: dragging the square at the selection's bottom-right
   * corner previews the cells to fill (along whichever axis the pointer has
   * moved further past the selection) and fills them on release.
   */
  private _handleFillHandlePointerDown(e: PointerEvent): void {
    if (e.button !== 0 || this.readOnly || this._pasteInProgress) return;
    // Keep the cell underneath from starting a new selection
    e.preventDefault();
    e.stopPropagation();

    const { start, end } = this._selection.range;
    const source: SelectionRange = { start: { ...start }, end: { ...end } };
    let target: SelectionRange | null = null;

    const controller = new AbortController();
    const { signal } = controller;
    const onPointerMove = (ev: PointerEvent) => {
      const el = this.shadowRoot?.elementFromPoint(ev.clientX, ev.clientY) as HTMLElement | null;
      const cellEl = el?.closest?.('[data-row]') as HTMLElement | null;
      if (!cellEl) return;
      const next = this._fillTargetFor(
        source,
        parseInt(cellEl.dataset.row!, 10),
        parseInt(cellEl.dataset.col!, 10)
      );
      const same =
        next === target ||
        (next !== null &&
          target !== null &&
          next.start.row === target.start.row &&
          next.start.col === target.start.col &&
          next.end.row === target.end.row &&
          next.end.col === target.end.col);
      if (!same) {
        target = next;
        this._fillPreview = next;
      }
    };
    const finish = (apply: boolean) => {
      controller.abort();
      this._fillPreview = null;
      if (apply && target) this._autoFill(source, target);
      this.updateComplete.then(() => this._focusActiveCell());
    };
    this._followGesture(controller, () => finish(false));
    document.addEventListener('pointermove', onPointerMove, { signal });
    document.addEventListener('pointerup', () => finish(true), { signal });
    document.addEventListener('pointercancel', () => finish(false), { signal });
    window.addEventListener('blur', () => finish(false), { signal });
  }

  /** Double-click on the fill handle: fill down as far as the data next to the selection goes. */
  private _handleFillHandleDblClick(e: MouseEvent): void {
    // Keep the cell underneath from opening the editor
    e.preventDefault();
    e.stopPropagation();
    if (this.readOnly || this._pasteInProgress) return;
    if (!this._fillDownToAdjacentData()) this._modeAnnouncement = this._t('noDataToFillAlong');
    this.updateComplete.then(() => this._focusActiveCell());
  }

  /**
   * Fill the selection down to the last row of the data in the column to its
   * left (or, if that is empty, to its right), as Excel does on a fill-handle
   * double-click, stopping above the first filled cell below the selection.
   * Also what Ctrl+Alt+D does when the selection has no empty cells. Returns
   * false if there is nothing to fill.
   */
  private _fillDownToAdjacentData(): boolean {
    const range = this._selection.range;
    const { start, end } = range;
    const filled = (r: number, c: number) => !this._isRowHidden(r) && this._isCellFilled(r, c);
    for (const adj of [start.col - 1, end.col + 1]) {
      if (adj < 0 || adj >= this.cols) continue;
      let last = end.row;
      for (let r = end.row + 1; r < this.rows; r++) {
        if (this._isRowHidden(r)) continue;
        if (!filled(r, adj)) break;
        let blocked = false;
        for (let c = start.col; c <= end.col && !blocked; c++) blocked = filled(r, c);
        if (blocked) break;
        last = r;
      }
      if (last > end.row) {
        this._autoFill({ start: { ...start }, end: { ...end } }, { start: { ...start }, end: { row: last, col: end.col } });
        return true;
      }
    }
    return false;
  }

  /**
   * The range a fill-handle drag from `source` to cell (row, col) covers, or
   * null while the pointer is still inside the source.
   */
  private _fillTargetFor(source: SelectionRange, row: number, col: number): SelectionRange | null {
    const below = row - source.end.row;
    const above = source.start.row - row;
    const right = col - source.end.col;
    const left = source.start.col - col;
    const vertical = Math.max(below, above, 0);
    const horizontal = Math.max(right, left, 0);
    if (vertical === 0 && horizontal === 0) return null;
    if (vertical >= horizontal) {
      return below > 0
        ? { start: { ...source.start }, end: { row, col: source.end.col } }
        : { start: { row, col: source.start.col }, end: { ...source.end } };
    }
    return right > 0
      ? { start: { ...source.start }, end: { row: source.end.row, col } }
      : { start: { row: source.start.row, col }, end: { ...source.end } };
  }

  /**
   * Fill `target` (which contains `source` and extends it along one axis)
   * from `source`, as the fill handle does. Each line of the source along
   * the fill direction is handled separately:
   *
   * - series continue as `seriesFor()` describes: numbers by their linear
   *   trend (1, 2 → 3, 4), single dates by a day, day and month names, and
   *   text ending in a number (Item 1 → Item 2);
   * - anything else repeats, with formulas' relative references shifted and
   *   formats copied.
   */
  private _autoFill(source: SelectionRange, target: SelectionRange): void {
    if (this.readOnly || this._pasteInProgress) return;
    const vertical = target.start.row < source.start.row || target.end.row > source.end.row;
    const along = vertical ? 'row' : 'col';
    const cross = vertical ? 'col' : 'row';
    // Positions along and across the fill, without rows hidden by the filter:
    // a series continues on the visible rows as if the hidden ones weren't there
    const positions = (axis: 'row' | 'col', from: number, to: number) =>
      axis === 'row' ? this._visibleRowsBetween(from, to) : Array.from({ length: to - from + 1 }, (_, i) => from + i);
    const span = positions(along, target.start[along], target.end[along]);
    const linePositions = positions(along, source.start[along], source.end[along]);
    const lineLength = linePositions.length;
    const lineStart = span.indexOf(linePositions[0]);

    const updates: CellUpdate[] = [];
    for (const x of lineLength > 0 ? positions(cross, source.start[cross], source.end[cross]) : []) {
      const keyAt = (p: number) => (vertical ? cellKey(p, x) : cellKey(x, p));
      const line = linePositions.map((p) =>
        this._fillSource(
          keyAt(p),
          // A formula on a row the filter hides is not part of what is filled from
          (r, c) =>
            r >= source.start.row &&
            r <= source.end.row &&
            c >= source.start.col &&
            c <= source.end.col &&
            !this._isRowHidden(r)
        )
      );
      const series = seriesFor(
        line.map((cell) => ({
          raw: cell?.rawValue ?? '',
          number: this._literalNumber(cell),
          isDate: numberFormatKind(cell?.format?.numberFormat) === 'date',
        })),
        // The reader's day and month names continue first (tr Pazartesi → Salı)
        this._loc ?? undefined
      );
      span.forEach((p, i) => {
        const offset = i - lineStart;
        if (offset >= 0 && offset < lineLength) return;
        const srcIndex = ((offset % lineLength) + lineLength) % lineLength;
        const src = line[srcIndex];
        let value: string;
        if (series) {
          value = series(offset);
        } else {
          // Shift references by how far the cell actually moves
          const shift = p - linePositions[srcIndex];
          value = this._shiftFormula(src?.rawValue ?? '', vertical ? shift : 0, vertical ? 0 : shift);
        }
        updates.push({ id: keyAt(p), value, format: src?.format ?? null });
      });
    }

    const selectionAfter: SelectionSnapshot = {
      anchor: { ...target.start },
      head: { ...target.end },
      active: { ...this._selection.activeCell },
    };
    this._modeAnnouncement = this._t('filled', { count: updates.length });
    const batch = this._buildCellBatch(updates, 'fill', this._snapshotSelection());
    const vetted = batch && this._vetUserBatch(batch);
    if (vetted) {
      vetted.selectionAfter = selectionAfter;
      void this._runUserBatch(vetted);
    } else {
      this._restoreSelection(selectionAfter);
    }
  }

  /** The number a cell holds as a literal (not a formula), or null. */
  private _literalNumber(cell: CellData | undefined): number | null {
    if (!cell || cell.rawValue === '' || cell.rawValue.startsWith('=')) return null;
    const evaluated = this._formulaEngine.evaluate(cell.rawValue);
    if (evaluated.type !== 'number') return null;
    const n = Number(evaluated.displayValue);
    return Number.isFinite(n) ? n : null;
  }

  /** Shift the relative references of a formula; non-formulas are returned as-is. */
  private _shiftFormula(raw: string, rowOffset: number, colOffset: number): string {
    if (!raw.startsWith('=') || (rowOffset === 0 && colOffset === 0)) return raw;
    return this._clipboardManager.adjustFormulaReferences(raw, rowOffset, colOffset);
  }

  /**
   * Ctrl/Cmd+Enter while editing: commit the edited value into every cell of
   * the selection. Formulas are written relative to each cell, as if the
   * edited cell were copied there.
   */
  private _commitEditToSelection(): void {
    if (!this._isEditing || !this._editingCellKey) return;
    this._returnToEditSheet();
    const originKey = this._editingCellKey;
    const origin = parseKey(originKey);
    const typed = this._editValue;
    const { start, end } = this._selection.range;

    if (start.row === end.row && start.col === end.col) {
      this._commitEdit('keep');
      return;
    }
    const asList = this._editListMode;
    const edited = this._interpretInput(originKey, typed, asList);
    const { value, problem } = edited;
    if (problem) {
      this._refuseEditText(problem, 'keep');
      return;
    }
    // Validate the edited cell's value up front so the editor can stay open;
    // the other cells are validated individually when the batch is vetted.
    if (!this._checkEditValue(originKey, value, 'keep')) return;

    this._isEditing = false;
    this._editingCellKey = null;
    this._validationMessage = '';

    const updates: CellUpdate[] = [];
    for (const r of this._visibleRowsBetween(start.row, end.row)) {
      for (let c = start.col; c <= end.col; c++) {
        const id = cellKey(r, c);
        // A percent cell turns 13 into 13%. A choice keeps the exact label,
        // even when it looks like a reference that would otherwise move.
        const own = id === originKey ? edited : this._interpretInput(id, typed, asList);
        const shift = typed.startsWith('=') && this._ruleAt(r, c)?.type !== 'list';
        const update: CellUpdate = {
          id,
          value: shift ? this._shiftFormula(own.value, r - origin.row, c - origin.col) : own.value,
        };
        const format = own.format;
        if (format) update.format = format;
        updates.push(update);
      }
    }
    const cellCount = updates.length;
    this._modeAnnouncement = this._t('filledAlong', { count: cellCount });

    const batch = this._buildCellBatch(updates, 'fill', this._snapshotSelection());
    const vetted = batch && this._vetUserBatch(batch, { validatedCell: originKey });
    if (vetted) void this._runUserBatch(vetted);
    this.updateComplete.then(() => this._focusActiveCell());
  }

  // ─── Scroll Handling ────────────────────────────────

  private _handleScroll(e: Event): void {
    const target = e.target as HTMLElement;
    this._scrollTop = target.scrollTop;
    this._scrollLeft = target.scrollLeft;
  }

  // ─── Find Bar ───────────────────────────────────────

  private _handleFindInput(e: Event): void {
    this._findQuery = (e.target as HTMLInputElement).value;
    // Like browser find: jump to the first match at or after the active cell
    this._findStep(1, true);
  }

  private _handleFindKeydown(e: KeyboardEvent): void {
    const ctrl = e.ctrlKey || e.metaKey;
    if (e.key === 'Enter' || e.key === 'F3') {
      e.preventDefault();
      this._findStep(e.shiftKey ? -1 : 1);
    } else if (e.key === 'Escape') {
      e.preventDefault();
      this.closeFind();
    } else if (ctrl && e.key.toLowerCase() === 'f') {
      e.preventDefault();
      this._findInput?.select();
    } else {
      return;
    }
    e.stopPropagation();
  }

  /**
   * Move the active cell to the next (1) or previous (-1) match after the
   * active cell, wrapping around. With `inclusive`, the active cell itself
   * counts. Focus stays in the find input.
   */
  private _findStep(direction: 1 | -1, inclusive = false): void {
    if (!this._findQuery) {
      this._findStatus = '';
      return;
    }
    // Cells in rows hidden by the filter can't be selected, so they don't count
    const matches = this.findCells(this._findQuery).filter((key) => !this._isRowHidden(parseKey(key).row));
    if (matches.length === 0) {
      this._findStatus = this._t('noMatches');
      return;
    }
    const active = this._selection.activeCell;
    const current = active.row * this.cols + active.col;
    const position = (key: string) => {
      const { row, col } = parseKey(key);
      return row * this.cols + col;
    };
    let index = -1;
    if (direction === 1) {
      index = matches.findIndex((k) => (inclusive ? position(k) >= current : position(k) > current));
      if (index < 0) index = 0;
    } else {
      for (let i = matches.length - 1; i >= 0; i--) {
        if (position(matches[i]) < current) {
          index = i;
          break;
        }
      }
      if (index < 0) index = matches.length - 1;
    }
    const { row, col } = parseKey(matches[index]);
    this._selection.moveTo(row, col);
    this._ensureCellVisible(row, col);
    this._dispatchSelectionChange();
    this._findStatus = this._t('matchPosition', { index: index + 1, total: matches.length });
  }

  // ─── Editor Input ───────────────────────────────────

  private _handleEditorInput(e: Event): void {
    this._editValue = (e.target as HTMLInputElement).value;
    this._validationMessage = '';
    this._exitRefMode();
  }

  private _handleEditorBlur(e: FocusEvent): void {
    if (!this._isEditing || this._refPickPointer) return;
    // A write during a large paste is refused: the edit stays open rather than be lost
    if (this._pasteInProgress) {
      this._modeAnnouncement = this._t('editWaitsForPaste');
      return;
    }
    // With a formula open, going to the sheet tabs is how a reference on another sheet is picked
    const next = e.relatedTarget as Node | null;
    if (next && this._editValue.startsWith('=') && this.renderRoot.querySelector('y11n-sheet-tabs')?.contains(next)) {
      return;
    }
    // The focus is on its way to a control outside the grid (it has not
    // arrived yet): the commit must not call it back
    this._focusLeaving = next !== null && !this._isInside(next);
    this._commitEdit();
    if (this._focusLeaving) this.updateComplete.then(() => (this._focusLeaving = false));
  }

  private _handleFormulaBarModeChange(
    e: CustomEvent<{ mode: FormulaBarMode }>
  ): void {
    this._formulaBarMode = e.detail.mode;
  }

  private _handleFormulaBarCommit(e: CustomEvent<{ value: string; cellRef: string }>): void {
    if (this._pasteInProgress) {
      // The write would be refused: it waits for the paste, which applies it when done
      this._barCommitAfterPaste = { ...e.detail };
      this._modeAnnouncement = this._t('editWaitsForPaste');
      return;
    }
    if (!this._applyFormulaBarCommit(e.detail)) {
      // Rejected: drop the draft so it can't be committed into another cell later
      this.shadowRoot?.querySelector<Y11nFormulaBar>('y11n-formula-bar')?.resetDraft();
    }
  }

  /** Apply a formula-bar commit; returns false if nothing was written. */
  private _applyFormulaBarCommit(detail: { value: string; cellRef: string }): boolean {
    if (this.readOnly) return false;

    // Use the cell key from the event (which cell the formula bar was showing)
    // rather than the current active cell, which may have changed due to clicking.
    let targetKey: string;
    if (this._editingCellKey) {
      if (this._isEditing) this._returnToEditSheet();
      targetKey = this._editingCellKey;
    } else {
      const coord = refToCoord(detail.cellRef);
      targetKey = coord ? cellKey(coord.row, coord.col) : this._getActiveCellKey();
    }

    if (this._isCellLocked(targetKey)) {
      this._modeAnnouncement = this._lockedCellMessage(targetKey);
      return false;
    }
    const oldValue = this._internalData.get(targetKey)?.rawValue ?? '';
    // The formula bar shows a list as its items, so what comes back is a list too
    const { value, format, problem } = this._interpretInput(targetKey, detail.value, listItemsOf(oldValue) !== null);
    if (problem) {
      this._modeAnnouncement = problem;
      return false;
    }
    const message = value === oldValue ? null : this._validate(targetKey, value);
    if (message) {
      this._dispatchValidationError({ errors: [{ cellId: targetKey, value, message }], operation: 'edit' });
      this._modeAnnouncement = this._t('invalidValue', { message });
      return false;
    }

    if (this._isEditing) {
      this._isEditing = false;
      this._editingCellKey = null;
      this._validationMessage = '';
    }

    // An unchanged value is a successful no-op, not a rejection
    return this._commitRawValue(targetKey, value, { validate: false, format }) || value === oldValue;
  }

  // ─── Event Dispatching ──────────────────────────────

  private _dispatchCellChange(detail: CellChangeDetail): void {
    this.dispatchEvent(new CustomEvent('cell-change', { detail, bubbles: true, composed: true }));
  }

  private _dispatchSelectionChange(): void {
    if (this._arrayCard && this._arrayCard.key !== this._getActiveCellKey()) this.closeCellValues(false);
    const detail: SelectionChangeDetail = { range: this._selection.range };
    this.dispatchEvent(
      new CustomEvent('selection-change', { detail, bubbles: true, composed: true })
    );
  }

  private _dispatchDataChange(detail: DataChangeDetail): void {
    this.dispatchEvent(
      new CustomEvent('data-change', { detail, bubbles: true, composed: true })
    );
  }

  private _dispatchFormatChange(detail: FormatChangeDetail): void {
    this.dispatchEvent(
      new CustomEvent('format-change', { detail, bubbles: true, composed: true })
    );
  }

  private _dispatchValidationError(detail: ValidationErrorDetail): void {
    this.dispatchEvent(
      new CustomEvent('validation-error', { detail, bubbles: true, composed: true })
    );
  }

  private _dispatchStructureChange(detail: StructureChangeDetail): void {
    this.dispatchEvent(
      new CustomEvent('structure-change', { detail, bubbles: true, composed: true })
    );
  }

  private _dispatchSortChange(detail: SortDetail): void {
    this.dispatchEvent(new CustomEvent('sort-change', { detail, bubbles: true, composed: true }));
  }

  // ─── Virtual Rendering ──────────────────────────────

  /**
   * Compute which rows and columns are visible based on scroll position.
   * We add a buffer of extra rows/cols for smooth scrolling.
   */
  private _getVisibleRange(): { rows: number[]; cols: number[] } {
    const cellHeight = this._cellSize.height;
    const cellWidth = this._cellSize.width;
    const gridEl = this._grid;
    const viewHeight =
      gridEl?.clientHeight || cellHeight * Y11nSpreadsheet.INITIAL_VIEW_ROWS;
    const viewWidth =
      gridEl?.clientWidth || cellWidth * Y11nSpreadsheet.INITIAL_VIEW_COLS;

    const buffer = 5;

    // Rows are laid out by visible index: hidden (filtered-out) rows take no space
    const visible = this._visibleRowList();
    const rowCount = visible ? visible.length : this.rows;
    const startRow = Math.max(0, Math.floor(this._scrollTop / cellHeight) - buffer);
    const endRow = Math.min(rowCount, Math.ceil((this._scrollTop + viewHeight) / cellHeight) + buffer);
    const startCol = Math.max(0, this._colAt(this._scrollLeft) - buffer);
    const endCol = Math.min(this.cols, this._colAt(this._scrollLeft + viewWidth) + 1 + buffer);

    // The active cell (roving tabindex target) and the reference cursor must
    // always be in the DOM. Render them individually rather than stretching
    // the window, which would render every row between the viewport and a
    // far-away active cell after the user scrolls with the mouse.
    const { row: activeRow, col: activeCol } = this._selection.activeCell;
    const extraRows = [activeRow];
    const extraCols = [activeCol];
    // Frozen rows and columns are always on screen, those that start inside
    // the viewport: the rest sit under its edge whatever the scroll, and a
    // workbook freezing a million rows would otherwise render them all
    for (let r = 0; r < this._frozenRowCount && this._rowTop(r) < viewHeight; r++) extraRows.push(r);
    for (let c = 0; c < this._frozenColCount && this._colLeft(c) < viewWidth; c++) extraCols.push(c);
    if (this._refMode) {
      extraRows.push(this._refCursorRow);
      extraCols.push(this._refCursorCol);
    }

    if (visible) {
      const rows = new Set<number>();
      for (let i = startRow; i < endRow; i++) rows.add(visible[i]);
      for (const r of extraRows) if (!this._isRowHidden(r)) rows.add(r);
      return { rows: [...rows].sort((a, b) => a - b), cols: windowWithExtras(startCol, endCol, extraCols) };
    }
    return {
      rows: windowWithExtras(startRow, endRow, extraRows),
      cols: windowWithExtras(startCol, endCol, extraCols),
    };
  }

  private _ensureCellVisible(row: number, col: number): void {
    const gridEl = this._grid;
    if (!gridEl) return;

    const cellHeight = this._cellSize.height;
    const cellWidth = this._cellSize.width;
    const viewHeight =
      gridEl.clientHeight || cellHeight * Y11nSpreadsheet.INITIAL_VIEW_ROWS;
    const viewWidth =
      gridEl.clientWidth || cellWidth * Y11nSpreadsheet.INITIAL_VIEW_COLS;
    const dataViewportWidth = Math.max(
      this._colWidth(col),
      viewWidth - Y11nSpreadsheet.ROW_HEADER_WIDTH
    );
    // Subtract the sticky column header height so cells aren't scrolled
    // behind it (mirrors how dataViewportWidth subtracts the row header).
    const dataViewportHeight = Math.max(cellHeight, viewHeight - cellHeight);

    const cellTop = this._rowTop(row);
    const cellBottom = cellTop + cellHeight;
    const cellLeft = this._colLeft(col);
    const cellRight = cellLeft + this._colWidth(col);

    // Frozen rows/columns never need scrolling; the others must clear the
    // frozen area, which covers the start of the viewport
    const frozenHeight = this._frozenHeight;
    const frozenWidth = this._frozenWidth;
    let nextScrollTop = this._scrollTop;
    if (row < this._frozenRowCount) {
      // stays put
    } else if (cellTop - frozenHeight < nextScrollTop) {
      nextScrollTop = Math.max(0, cellTop - frozenHeight);
    } else if (cellBottom > nextScrollTop + dataViewportHeight) {
      nextScrollTop = cellBottom - dataViewportHeight;
    }

    let nextScrollLeft = this._scrollLeft;
    if (col < this._frozenColCount) {
      // stays put
    } else if (cellLeft - frozenWidth < nextScrollLeft) {
      nextScrollLeft = Math.max(0, cellLeft - frozenWidth);
    } else if (cellRight > nextScrollLeft + dataViewportWidth) {
      nextScrollLeft = cellRight - dataViewportWidth;
    }

    if (nextScrollTop !== this._scrollTop || nextScrollLeft !== this._scrollLeft) {
      this._scrollTop = nextScrollTop;
      this._scrollLeft = nextScrollLeft;
      gridEl.scrollTop = nextScrollTop;
      gridEl.scrollLeft = nextScrollLeft;
      // The browser clamps to the scrollable size without firing a scroll
      // event when the position doesn't change: keep the state in sync
      this._scrollLeft = gridEl.scrollLeft;
    }
  }

  // ─── Cell Size ──────────────────────────────────────

  /**
   * Measure the rendered cell size from the hidden probe, which is sized with
   * the same `--_cell-width` / `--_cell-height` as the cells. This resolves
   * any CSS length (`7rem`, `2em`, `calc(...)`), not just px values.
   */
  private _measureCellSize(): void {
    const probe = this.renderRoot.querySelector<HTMLElement>('.ls-size-probe');
    if (!probe) return;
    const style = getComputedStyle(probe);
    this._setCellSize(parseFloat(style.width), parseFloat(style.height));
  }

  private _setCellSize(width: number, height: number): void {
    // A hidden (display: none) grid measures 0: keep the last good size
    if (!(width > 0) || !(height > 0)) return;
    if (width === this._cellSize.width && height === this._cellSize.height) return;
    this._cellSize = { width, height };
  }

  /** Re-measure whenever the probe resizes. Returns false where ResizeObserver is unavailable. */
  private _observeCellSize(): boolean {
    const probe = this.renderRoot.querySelector<HTMLElement>('.ls-size-probe');
    if (!probe || typeof ResizeObserver === 'undefined') return false;
    this._cellSizeObserver ??= new ResizeObserver((entries) => {
      const entry = entries[entries.length - 1];
      const box = entry.borderBoxSize?.[0];
      if (box) this._setCellSize(box.inlineSize, box.blockSize);
      else this._setCellSize(entry.contentRect.width, entry.contentRect.height);
      if (this._cellSize !== this._renderedCellSize) this.requestUpdate();
    });
    this._cellSizeObserver.observe(probe);
    this._viewObserver ??= new ResizeObserver(() => this._extensions.viewChanged());
    if (this._grid) this._viewObserver.observe(this._grid);
    return true;
  }

  // ─── Editor Positioning ─────────────────────────────

  private _getEditorStyle(): Record<string, string> {
    if (!this._isEditing) return { display: 'none' };
    if (this._editingElsewhere) {
      // The edited cell is on another sheet: keep the formula in view at the bottom of this one
      return {
        display: 'block',
        position: 'absolute',
        left: `${Y11nSpreadsheet.ROW_HEADER_WIDTH + 4}px`,
        bottom: '4px',
        width: 'min(420px, calc(100% - 70px))',
        height: `${this._cellSize.height}px`,
        'z-index': '10',
      };
    }

    const { row, col } = this._selection.activeCell;
    const cellHeight = this._cellSize.height;
    const cellWidth = this._colWidth(col);
    const headerWidth = Y11nSpreadsheet.ROW_HEADER_WIDTH;

    // Below the header row; frozen cells don't move with the scroll position
    const top = cellHeight + this._rowTop(row) - (row < this._frozenRowCount ? 0 : this._scrollTop);
    const left = headerWidth + this._colLeft(col) - (col < this._frozenColCount ? 0 : this._scrollLeft);

    const styles: Record<string, string> = {
      display: 'block',
      position: 'absolute',
      top: `${top}px`,
      left: `${left}px`,
      width: `${cellWidth}px`,
      height: `${cellHeight}px`,
      'z-index': '10',
    };
    // A scrolling cell can slide under the headers and frozen panes: clip the
    // editor to what's left of the cell, so it never covers them
    const clipTop = row < this._frozenRowCount ? 0 : Math.max(0, cellHeight + this._frozenHeight - top);
    const clipLeft = col < this._frozenColCount ? 0 : Math.max(0, headerWidth + this._frozenWidth - left);
    if (clipTop > 0 || clipLeft > 0) styles['clip-path'] = `inset(${clipTop}px 0 0 ${clipLeft}px)`;

    // Inherit cell formatting into the editor (via inlineStyle for safety)
    const fmtStyles = this._getCellStyles(row, col);
    for (const [k, v] of Object.entries(fmtStyles)) {
      if (!['justify-content', 'background-color', 'align-items', 'white-space', 'overflow-wrap'].includes(k)) {
        styles[k] = v;
      }
    }

    return styles;
  }

  /** Position the validation message just below the editor. */
  private _getValidationMessageStyle(): Record<string, string> {
    const editor = this._getEditorStyle();
    const cellHeight = this._cellSize.height;
    return {
      top: `${parseFloat(editor.top) + cellHeight}px`,
      left: editor.left,
    };
  }

  // ─── Render ─────────────────────────────────────────

  static styles = [
    conditionalIconStyles,
    css`
    :host {
      display: block;
      height: 100%;
      position: relative;
      font-family: var(--ls-font-family, system-ui, -apple-system, sans-serif);
      font-size: var(--ls-font-size, 13px);
      color: var(--ls-text-color, #333);
      --_cell-width: var(--ls-cell-width, 100px);
      --_cell-height: var(--ls-cell-height, 28px);
      --_header-bg: var(--ls-header-bg, #f3f3f3);
      --_border-color: var(--ls-border-color, #e0e0e0);
      --_selection-border: var(--ls-selection-border, 2px solid #1a73e8);
      --_selection-bg: var(--ls-selection-bg, rgba(26, 115, 232, 0.2));
      --_focus-ring: var(--ls-focus-ring, 2px solid #1a73e8);
      --_editor-bg: var(--ls-editor-bg, #fff);
      /* Background of frozen cells, which must be opaque over scrolled cells */
      --_cell-bg: var(--ls-cell-bg, #fff);
      --_frozen-line: var(--ls-frozen-line-color, #9aa0a6);
      --_editor-shadow: var(--ls-editor-shadow, 0 2px 6px rgba(0,0,0,0.2));
      --_row-header-width: 50px;
    }

    *,
    *::before,
    *::after {
      box-sizing: border-box;
    }

    .ls-wrapper {
      position: relative;
      display: flex;
      flex-direction: column;
      width: 100%;
      height: 100%;
      overflow: hidden;
    }

    .ls-status {
      flex: 0 0 auto;
      display: flex;
      justify-content: flex-end;
      gap: 16px;
      min-height: 22px;
      padding: 2px 12px;
      font-size: 12px;
      color: var(--ls-status-color, #555);
      background: var(--ls-status-bg, #f8fafc);
      border-top: 1px solid var(--_border-color);
      white-space: nowrap;
      overflow: hidden;
    }

    .ls-validation-hint {
      margin-right: auto;
      overflow: hidden;
      text-overflow: ellipsis;
    }

    .ls-grid-shell {
      position: relative;
      flex: 1 1 auto;
      min-height: 0;
      overflow: hidden;
    }

    /* Sized like a cell so the component can read the resolved px size */
    .ls-size-probe {
      position: absolute;
      top: 0;
      left: 0;
      width: var(--_cell-width);
      height: var(--_cell-height);
      visibility: hidden;
      pointer-events: none;
    }

    .ls-grid {
      display: grid;
      grid-template-columns: var(--_row-header-width) repeat(var(--cols), var(--_cell-width));
      align-content: start;
      overflow: auto;
      position: relative;
      width: 100%;
      height: round(down, 100%, var(--_cell-height));
      scroll-snap-type: y mandatory;
      outline: none;
    }

    .ls-header-row {
      display: contents;
    }

    .ls-row {
      display: contents;
    }

    /*
     * Stacking, bottom to top: cells (focused/active: 1), frozen cells (2),
     * cells frozen on both axes (3), row headers (4), frozen row headers (5),
     * column headers (6), frozen column headers (7), the corner (8).
     */
    .ls-corner-header,
    .ls-col-header {
      position: sticky;
      top: 0;
      z-index: 6;
      display: flex;
      align-items: center;
      justify-content: center;
      height: var(--_cell-height);
      background: var(--_header-bg);
      border-right: 1px solid var(--_border-color);
      border-bottom: 2px solid var(--_border-color);
      font-weight: 600;
      user-select: none;
    }

    .ls-corner-header {
      position: sticky;
      left: 0;
      z-index: 8;
      scroll-snap-align: start;
    }

    .ls-col-header,
    .ls-row-header {
      cursor: pointer;
    }

    /* Drag handle on a column header's right border */
    .ls-col-resizer {
      position: absolute;
      top: 0;
      right: -1px;
      width: 7px;
      height: 100%;
      cursor: col-resize;
      touch-action: none;
      z-index: 1;
    }

    .ls-col-resizer:hover {
      background: linear-gradient(to right, transparent 2px, var(--ls-resizer-color, #1a73e8) 2px, var(--ls-resizer-color, #1a73e8) 4px, transparent 4px);
    }

    .ls-col-header.in-selection,
    .ls-row-header.in-selection {
      background: var(--ls-header-selected-bg, #dbe7fb);
    }

    .ls-row-header {
      position: sticky;
      left: 0;
      z-index: 4;
      display: flex;
      align-items: center;
      justify-content: center;
      height: var(--_cell-height);
      background: var(--_header-bg);
      border-right: 2px solid var(--_border-color);
      border-bottom: 1px solid var(--_border-color);
      font-weight: 600;
      user-select: none;
      scroll-snap-align: start;
    }

    .ls-cell {
      display: flex;
      align-items: center;
      padding: 0 4px;
      height: var(--_cell-height);
      border-right: 1px solid var(--_border-color);
      border-bottom: 1px solid var(--_border-color);
      overflow: hidden;
      white-space: nowrap;
      text-overflow: ellipsis;
      cursor: cell;
      outline: none;
      user-select: none;
      position: relative;
      /* Contain the fill handle's z-index, so it can't rise above frozen cells */
      isolation: isolate;
    }

    .ls-cell.read-only-cell:not([aria-selected='true']) {
      background: var(--ls-readonly-cell-bg, transparent);
    }

    /* On a protected sheet: the cells the user can change */
    .ls-cell.unlocked-cell:not([aria-selected='true']) {
      background: var(--ls-unlocked-cell-bg, transparent);
    }

    .ls-cell.fill-preview {
      background: var(--ls-fill-preview-bg, rgba(26, 115, 232, 0.08));
      outline: 1px dashed var(--ls-fill-preview-border, #1a73e8);
      outline-offset: -1px;
    }

    .ls-fill-handle {
      position: absolute;
      right: 0;
      bottom: 0;
      width: 7px;
      height: 7px;
      background: var(--ls-fill-handle-color, #1a73e8);
      border: 1px solid #fff;
      cursor: crosshair;
      touch-action: none;
      z-index: 2;
    }

    .ls-cell:focus {
      outline: var(--_focus-ring);
      outline-offset: -2px;
      z-index: 1;
    }

    .ls-cell[aria-selected="true"] {
      background: var(--_selection-bg);
    }

    /*
     * A cell with a fill of its own (a format or a conditional format) sets
     * its background inline, which hides the selection tint: lay it over the fill
     */
    .ls-cell.has-fill[aria-selected='true'] {
      box-shadow: inset 0 0 0 100vmax var(--_selection-bg);
    }

    /* The range a formula's result spills over, outlined while the active cell is in it */
    .ls-cell.in-spill::after {
      content: '';
      position: absolute;
      inset: 0;
      pointer-events: none;
      border: 0 solid var(--ls-spill-border, #1a73e8);
    }
    .ls-cell.spill-top::after { border-top-width: 1px; }
    .ls-cell.spill-bottom::after { border-bottom-width: 1px; }
    .ls-cell.spill-left::after { border-left-width: 1px; }
    .ls-cell.spill-right::after { border-right-width: 1px; }

    /* A cell that holds several values: an icon that opens them */
    .ls-array-button {
      flex: none;
      display: inline-flex;
      align-items: center;
      justify-content: center;
      width: 16px;
      height: 16px;
      margin-right: 4px;
      border-radius: 3px;
      color: var(--ls-array-icon-color, #5f6368);
      cursor: pointer;
    }
    .ls-array-button:hover {
      background: var(--ls-array-icon-hover-bg, rgba(0, 0, 0, 0.08));
    }

    .ls-array-card {
      position: absolute;
      z-index: 20;
      display: flex;
      flex-direction: column;
      background: var(--ls-filter-menu-bg, #fff);
      border: 1px solid var(--_border-color);
      border-radius: 4px;
      box-shadow: var(--_editor-shadow);
      font-size: 13px;
      overflow: hidden;
    }
    .ls-array-card-head {
      display: flex;
      align-items: center;
      gap: 6px;
      padding: 6px 8px;
      border-bottom: 1px solid var(--_border-color);
    }
    .ls-array-card-title {
      flex: 1;
      min-width: 0;
      font-weight: 600;
      overflow: hidden;
      text-overflow: ellipsis;
      white-space: nowrap;
    }
    .ls-array-back,
    .ls-array-close,
    .ls-array-nested {
      font: inherit;
      color: inherit;
      background: none;
      border: 1px solid var(--_border-color);
      border-radius: 3px;
      padding: 1px 6px;
      cursor: pointer;
    }
    .ls-array-close {
      border-color: transparent;
      font-size: 16px;
      line-height: 1;
    }
    .ls-array-nested {
      max-width: 100%;
      overflow: hidden;
      text-overflow: ellipsis;
      white-space: nowrap;
      text-align: left;
    }
    .ls-array-back:focus-visible,
    .ls-array-close:focus-visible,
    .ls-array-nested:focus-visible,
    .ls-array-card-body:focus-visible {
      outline: var(--_focus-ring);
      outline-offset: -2px;
    }
    .ls-array-card-body {
      overflow: auto;
      padding: 6px 8px;
      min-height: 0;
    }
    .ls-array-list {
      margin: 0;
      padding-left: 2.2em;
    }
    .ls-array-list li {
      padding: 1px 0;
    }
    .ls-array-table {
      border-collapse: collapse;
    }
    .ls-array-table th,
    .ls-array-table td {
      border: 1px solid var(--_border-color);
      padding: 2px 6px;
      text-align: left;
      white-space: nowrap;
    }
    .ls-array-table th {
      background: var(--_header-bg);
      font-weight: 600;
    }
    .ls-array-blank,
    .ls-array-more {
      color: var(--ls-array-icon-color, #5f6368);
      font-style: italic;
    }
    .ls-array-more {
      margin: 6px 0 0;
    }

    .ls-cell.active-cell {
      outline: var(--_selection-border);
      outline-offset: -2px;
      z-index: 1;
    }

    .ls-cell.ref-highlight {
      outline: 2px dashed var(--ls-ref-highlight-border, #1a73e8);
      outline-offset: -2px;
      background: var(--ls-ref-highlight-bg, rgba(26, 115, 232, 0.15));
      z-index: 1;
    }

    .ls-cell .cell-text {
      overflow: hidden;
      text-overflow: ellipsis;
    }

    /* Frozen panes: sticky (top/left set inline), opaque, above scrolled cells */
    .ls-cell.frozen-row,
    .ls-cell.frozen-col {
      position: sticky;
      z-index: 2;
      background-color: var(--_cell-bg);
    }

    .ls-cell.frozen-row.frozen-col {
      z-index: 3;
    }

    /* Translucent states are layered over the opaque background */
    .ls-cell.frozen-row[aria-selected='true'],
    .ls-cell.frozen-col[aria-selected='true'] {
      background: linear-gradient(var(--_selection-bg), var(--_selection-bg)), var(--_cell-bg);
    }

    .ls-cell.frozen-row.read-only-cell:not([aria-selected='true']),
    .ls-cell.frozen-col.read-only-cell:not([aria-selected='true']) {
      background: linear-gradient(var(--ls-readonly-cell-bg, transparent), var(--ls-readonly-cell-bg, transparent)), var(--_cell-bg);
    }

    .ls-cell.frozen-row.unlocked-cell:not([aria-selected='true']),
    .ls-cell.frozen-col.unlocked-cell:not([aria-selected='true']) {
      background: linear-gradient(var(--ls-unlocked-cell-bg, transparent), var(--ls-unlocked-cell-bg, transparent)), var(--_cell-bg);
    }

    .ls-cell.frozen-row.fill-preview,
    .ls-cell.frozen-col.fill-preview {
      background: linear-gradient(var(--ls-fill-preview-bg, rgba(26, 115, 232, 0.08)), var(--ls-fill-preview-bg, rgba(26, 115, 232, 0.08))), var(--_cell-bg);
    }

    .ls-cell.frozen-row.ref-highlight,
    .ls-cell.frozen-col.ref-highlight {
      background: linear-gradient(var(--ls-ref-highlight-bg, rgba(26, 115, 232, 0.15)), var(--ls-ref-highlight-bg, rgba(26, 115, 232, 0.15))), var(--_cell-bg);
    }

    .ls-row-header.frozen-row {
      z-index: 5;
      /* Sticky snap areas would fight the scrolling rows' snap points */
      scroll-snap-align: none;
    }

    .ls-col-header.frozen-col {
      z-index: 7;
    }

    /* The freeze lines */
    .frozen-row-edge {
      border-bottom: 2px solid var(--_frozen-line);
    }

    .ls-cell.frozen-col-edge,
    .ls-col-header.frozen-col-edge {
      border-right: 2px solid var(--_frozen-line);
    }

    #editor {
      position: absolute;
      box-sizing: border-box;
      padding: 0 4px;
      border: var(--_selection-border);
      background: var(--_editor-bg);
      box-shadow: var(--_editor-shadow);
      font-family: inherit;
      font-size: inherit;
      color: inherit;
      outline: none;
      z-index: 10;
    }

    .ls-validation-message {
      position: absolute;
      z-index: 11;
      max-width: 280px;
      padding: 4px 8px;
      background: var(--ls-validation-bg, #fdecea);
      color: var(--ls-validation-color, #8a1c12);
      border: 1px solid var(--ls-validation-border, #d93025);
      font-size: 12px;
      white-space: normal;
      pointer-events: none;
    }

    .ls-find {
      position: absolute;
      top: 4px;
      right: 20px;
      z-index: 20;
      display: flex;
      align-items: center;
      gap: 4px;
      padding: 4px 6px;
      background: var(--ls-find-bg, #fff);
      border: 1px solid var(--_border-color);
      border-radius: 4px;
      box-shadow: var(--_editor-shadow);
    }

    .ls-find-input {
      width: 160px;
      padding: 2px 4px;
      font: inherit;
      border: 1px solid var(--_border-color);
      border-radius: 2px;
    }

    .ls-find-input:focus-visible,
    .ls-find-button:focus-visible {
      outline: var(--_focus-ring);
      outline-offset: 1px;
    }

    .ls-find-status {
      min-width: 5em;
      font-size: 12px;
      color: var(--ls-find-status-color, #555);
      text-align: center;
    }

    .ls-find-button {
      min-width: 24px;
      height: 24px;
      padding: 0 4px;
      font: inherit;
      color: inherit;
      background: transparent;
      border: 1px solid transparent;
      border-radius: 2px;
      cursor: pointer;
    }

    .ls-find-button:hover {
      background: var(--_header-bg);
      border-color: var(--_border-color);
    }

    /* A validation dropdown and a filter button can share a cell. */
    .ls-cell.filter-header,
    .ls-cell.choice-cell {
      padding-right: 26px;
    }

    .ls-cell.filter-header.choice-cell {
      padding-right: 48px;
    }

    .ls-cell.filter-header .ls-choice-button {
      right: 29px;
    }

    .ls-choice-button,
    .ls-filter-button {
      position: absolute;
      top: 50%;
      /* Clear of the fill handle in the corner */
      right: 7px;
      transform: translateY(-50%);
      display: flex;
      align-items: center;
      justify-content: center;
      width: 16px;
      height: 16px;
      color: var(--ls-filter-button-color, #555);
      background: var(--ls-filter-button-bg, #fff);
      border: 1px solid var(--_border-color);
      border-radius: 3px;
      cursor: pointer;
    }

    .ls-choice-button:hover,
    .ls-filter-button:hover {
      border-color: var(--ls-filter-active-color, #1a73e8);
    }

    .ls-filter-button.filtered {
      color: #fff;
      background: var(--ls-filter-active-color, #1a73e8);
      border-color: var(--ls-filter-active-color, #1a73e8);
    }

    /* Row numbers of a filtered table, which skip the hidden rows */
    .ls-row-header.filtered-row {
      color: var(--ls-filtered-row-header-color, #1a73e8);
    }

    .ls-choice-picker,
    .ls-filter-menu {
      position: absolute;
      z-index: 20;
      display: flex;
      flex-direction: column;
      gap: 6px;
      padding: 8px;
      overflow: auto;
      background: var(--ls-filter-menu-bg, #fff);
      border: 1px solid var(--_border-color);
      border-radius: 4px;
      box-shadow: var(--_editor-shadow);
      font-size: 13px;
    }

    .ls-choice-picker select {
      flex: 0 0 auto;
      font: inherit;
    }

    .ls-choice-picker option {
      white-space: pre-wrap;
      overflow-wrap: anywhere;
      padding: 4px;
    }

    .ls-paste-special {
      position: absolute;
      top: 8px;
      left: 50%;
      transform: translateX(-50%);
      z-index: 20;
      display: flex;
      flex-direction: column;
      gap: 6px;
      width: 220px;
      /* A short or narrow grid: it scrolls rather than being cut off */
      max-width: calc(100% - 16px);
      max-height: calc(100% - 16px);
      overflow: auto;
      padding: 10px;
      background: var(--ls-filter-menu-bg, #fff);
      border: 1px solid var(--_border-color);
      border-radius: 4px;
      box-shadow: var(--_editor-shadow);
      font-size: 13px;
    }

    .ls-paste-special-title {
      font-weight: 600;
    }

    .ls-paste-special-group {
      margin: 0;
      padding: 4px 8px;
      border: 1px solid var(--_border-color);
      border-radius: 3px;
    }

    .ls-filter-row {
      display: flex;
      gap: 6px;
    }

    .ls-filter-row > button {
      flex: 1 1 0;
    }

    .ls-filter-buttons {
      justify-content: flex-end;
    }

    .ls-filter-action,
    .ls-filter-ok {
      min-height: 26px;
      padding: 2px 8px;
      font: inherit;
      color: inherit;
      text-align: left;
      background: transparent;
      border: 1px solid var(--_border-color);
      border-radius: 3px;
      cursor: pointer;
    }

    .ls-filter-row > button,
    .ls-filter-ok {
      text-align: center;
    }

    .ls-filter-action:hover:not(:disabled) {
      background: var(--_header-bg);
    }

    .ls-filter-ok {
      color: #fff;
      background: var(--ls-filter-active-color, #1a73e8);
      border-color: var(--ls-filter-active-color, #1a73e8);
    }

    .ls-filter-action:disabled,
    .ls-filter-ok:disabled {
      opacity: 0.5;
      cursor: default;
    }

    .ls-filter-search {
      padding: 3px 6px;
      font: inherit;
      border: 1px solid var(--_border-color);
      border-radius: 3px;
    }

    .ls-filter-list {
      display: flex;
      flex-direction: column;
      min-height: 60px;
      max-height: 220px;
      overflow: auto;
      padding: 2px 0;
      border: 1px solid var(--_border-color);
      border-radius: 3px;
    }

    .ls-filter-option {
      display: flex;
      align-items: center;
      gap: 6px;
      padding: 2px 6px;
      cursor: pointer;
      white-space: nowrap;
    }

    .ls-filter-option > span {
      overflow: hidden;
      text-overflow: ellipsis;
    }

    .ls-filter-note {
      font-size: 12px;
      color: var(--ls-find-status-color, #555);
    }

    .ls-choice-picker :focus-visible,
    .ls-filter-menu button:focus-visible,
    .ls-filter-menu input:focus-visible {
      outline: var(--_focus-ring);
      outline-offset: 1px;
    }

    /*
     * Conditional formats. Bars and icons are decorative (the cell's hidden
     * label says what they mean); forced-colors mode drops fills, so there
     * highlighted cells get an edge marker and scales and bars a meter line.
     */
    .ls-cf-bar {
      position: absolute;
      top: 3px;
      bottom: 3px;
      z-index: -1;
      border-radius: 1px;
      background-color: var(--ls-data-bar-color, #8fb8ea);
      pointer-events: none;
    }

    .ls-cf-bar.negative {
      background-color: var(--ls-data-bar-negative-color, #f0a1a1);
    }

    .ls-cf-icon {
      display: inline-flex;
      flex: 0 0 auto;
      margin-right: 4px;
    }

    .ls-cf-meter {
      display: none;
    }

    @media (forced-colors: active) {
      .ls-cell.cf-highlight::before {
        content: '';
        position: absolute;
        top: 0;
        bottom: 0;
        left: 0;
        width: 3px;
        background: Highlight;
        forced-color-adjust: none;
      }

      .ls-cf-bar,
      .ls-cf-meter {
        display: block;
        position: absolute;
        top: auto;
        bottom: 1px;
        height: 3px;
        z-index: 0;
        border-radius: 0;
        background: CanvasText;
        forced-color-adjust: none;
        pointer-events: none;
      }

      .ls-cf-meter {
        left: 0;
      }

      /* Negative bars are dashed, so the sign survives without color */
      .ls-cf-bar.negative {
        background: repeating-linear-gradient(90deg, CanvasText 0 2px, transparent 2px 4px);
      }
    }

    /*
     * Co-editors (\`collaborators\`): an outline in their colour and a name tag
     * inside the cell, so neither is clipped by headers or frozen panes. The
     * tag carries who it is (never the colour alone); the cell's hidden
     * label says it to screen readers.
     */
    .ls-presence {
      position: absolute;
      inset: 0;
      z-index: 2;
      border: 2px solid var(--_presence-color);
      pointer-events: none;
    }

    .ls-presence-tag {
      position: absolute;
      top: 0;
      right: 0;
      max-width: 100%;
      padding: 0 3px;
      font-size: 10px;
      line-height: 12px;
      font-weight: 600;
      overflow: hidden;
      text-overflow: ellipsis;
      white-space: nowrap;
      color: #fff;
      background-color: var(--_presence-color);
    }

    @media (forced-colors: active) {
      .ls-presence {
        border-style: dashed;
        border-color: CanvasText;
      }

      .ls-presence-tag {
        border: 1px solid CanvasText;
      }
    }

    /* Visually hidden live region for screen reader announcements */
    /* Co-editors' changes (applyRemote()): a live region of its own, apart from the grid's two */
    .sr-only,
    .ls-remote-live {
      position: absolute;
      width: 1px;
      height: 1px;
      padding: 0;
      margin: -1px;
      overflow: hidden;
      clip: rect(0, 0, 0, 0);
      border: 0;
    }
  `,
    tableStyles,
    pivotStyles,
    chartStyles,
  ];

  protected render() {
    // Conditional formats evaluate formulas for the cells about to be drawn: within the budget
    const budget = this._budgetMs;
    this._cfDeadline = budget === null ? null : Date.now() + budget;
    this._renderedCellSize = this._cellSize;
    const { rows, cols } = this._getVisibleRange();
    const activeCell = this._selection.activeCell;
    const at = `${this._activeSheetId}:${cellKey(activeCell.row, activeCell.col)}`;
    if (this._spoken.at !== at) this._spoken = { at, cell: activeCell, from: at.startsWith(`${this._spoken.at.split(':')[0]}:`) ? this._spoken.cell : null };
    // Percent and date cells show as typed (15%, 2026-01-05), like the inline editor
    const activeRawValue = this._editTextFor(this._getCell(activeCell.row, activeCell.col));
    const activeDisplayValue = this._getCellDisplay(activeCell.row, activeCell.col);
    this._activeSpill = this._spillRangeAt(activeCell.row, activeCell.col);
    // A spilled value shows the formula it comes from, greyed out, as in Excel
    const spilledFrom = this._formulaBarMode === 'raw' ? this._getCell(activeCell.row, activeCell.col)?.spilledFrom : undefined;

    return html`
      <div class="ls-wrapper" lang="${this._loc ? this._loc.tag : nothing}">
        <y11n-formula-bar
          .l10n=${this._l10n}
          cell-ref="${this._getActiveCellRef()}"
          raw-value="${activeRawValue}"
          display-value="${activeDisplayValue}"
          placeholder="${spilledFrom !== undefined ? this._internalData.get(spilledFrom)?.rawValue ?? '' : ''}"
          selection-label="${this._selectionName()}"
          .names="${this._nameList()}"
          @name-box-commit="${this._handleNameBoxCommit}"
          @name-box-cancel="${() => this._focusActiveCell()}"
          .mode="${this._formulaBarMode}"
          .readOnly="${this.readOnly || this._isCellLocked(this._getActiveCellKey())}"
          @formula-bar-mode-change="${this._handleFormulaBarModeChange}"
          @formula-bar-commit="${this._handleFormulaBarCommit}"
        ></y11n-formula-bar>

        <div class="ls-grid-shell">
          <div class="ls-size-probe" aria-hidden="true"></div>
          <input
            id="editor"
            part="editor"
            style=${inlineStyle(this._getEditorStyle())}
            .value="${this._editValue}"
            @input="${this._handleEditorInput}"
            @keydown="${this._handleEditorKeydown}"
            @blur="${this._handleEditorBlur}"
            aria-label="${this._t('cellEditor')}"
            aria-invalid="${this._validationMessage ? 'true' : nothing}"
            aria-describedby="${this._validationMessage ? 'editor-error' : nothing}"
          />
          ${this._isEditing && this._validationMessage
            ? html`<div
                id="editor-error"
                class="ls-validation-message"
                part="validation-message"
                style=${inlineStyle(this._getValidationMessageStyle())}
              >${this._validationMessage}</div>`
            : nothing}
          ${this._findOpen ? this._renderFindBar() : nothing}
          ${this._filterMenu && this._filter ? this._renderFilterMenu(this._filterMenu, this._filter) : nothing}
          ${this._pasteSpecial ? this._renderPasteSpecial(this._pasteSpecial) : nothing}
          ${this._arrayCard ? this._renderArrayCard(this._arrayCard) : nothing}
          ${this._choicePicker
            ? keyed(this._choicePicker, this._renderChoicePicker(this._choicePicker.key, this._choicePicker.rule))
            : nothing}
          ${this._nameManagerOpen
            ? html`<y11n-name-manager
                .l10n=${this._l10n}
                .names=${this.getNames()}
                .sheets=${this.sheets}
                active-sheet="${this._activeState.name}"
                selection-ref="${this._selectionReference()}"
                .readOnly=${this.readOnly || this.structureProtected}
                .status=${this._nameManagerStatus}
                @name-save="${this._handleNameSave}"
                @name-remove="${this._handleNameRemove}"
                @name-go="${this._handleNameGo}"
                @name-close="${() => this.closeNameManager(true)}"
              ></y11n-name-manager>`
            : nothing}
          ${this._cfManagerOpen
            ? html`<y11n-conditional-format-dialog
                .l10n=${this._l10n}
                .rules=${this._cfRules}
                .selection=${this._selection.range}
                .rows=${this.rows}
                .cols=${this.cols}
                .readOnly=${this.readOnly || this._activeState.protection !== null}
                .status=${this._cfManagerStatus}
                @cf-save="${this._handleCfSave}"
                @cf-remove="${this._handleCfRemove}"
                @cf-move="${this._handleCfMove}"
                @cf-close="${() => this.closeConditionalFormatManager(true)}"
              ></y11n-conditional-format-dialog>`
            : nothing}

          ${this._objectDialog?.render() ?? nothing}

          <div
            class="ls-grid"
            role="grid"
            aria-label="${this.gridLabel === 'Spreadsheet' ? this._t('gridLabel') : this.gridLabel}"
            aria-rowcount="${this.rows + 1}"
            aria-colcount="${this.cols + 1}"
            aria-readonly="${this.readOnly || (this._activeState.protection !== null && !this._hasUnlockedCell())}"
            aria-multiselectable="true"
            style=${inlineStyle({
              '--cols': String(this.cols),
              'grid-template-columns': this._gridTemplateColumns(),
              ...this._scrollPadding(),
            })}
            tabindex="-1"
            @keydown="${this._handleGridKeydown}"
            @contextmenu="${this._handleContextMenu}"
            @scroll="${this._handleScroll}"
            @focusin="${this._extensions.viewChanged}"
            @focusout="${this._extensions.viewChanged}"
          >
            ${this._renderHeaderRow(cols)}
            ${this._renderRows(rows, cols)}
          </div>
          ${this._extensions.layers()}
        </div>

        ${this.sheetTabs || this._sheets.length > 1
          ? html`<y11n-sheet-tabs
              .l10n=${this._l10n}
              .sheets=${this._sheets.map((sheet) => ({ id: sheet.id, name: sheet.name, protected: sheet.protection !== null }))}
              .activeId=${this._activeSheetId}
              .readOnly=${this.readOnly || this.structureProtected}
              @sheet-select="${this._handleSheetSelect}"
              @sheet-add="${this._handleSheetAdd}"
              @sheet-rename="${this._handleSheetRename}"
              @sheet-remove="${this._handleSheetRemove}"
              @sheet-move="${this._handleSheetMove}"
            ></y11n-sheet-tabs>`
          : nothing}
        ${this.hideStatusBar ? nothing : this._renderStatusBar()}

        <div class="sr-only" role="status" aria-live="polite" aria-atomic="true">
          ${this._getAnnouncement(activeCell)}
        </div>
        <div class="sr-only" role="log" aria-live="assertive" aria-atomic="true">
          ${keyed(this._contextRequest, this._modeAnnouncement)}
        </div>
        <div class="ls-remote-live" aria-live="polite" aria-atomic="true" data-remote-announcements>
          ${this._remoteAnnouncement}
        </div>
      </div>
    `;
  }

  private _renderFindBar() {
    return html`
      <div class="ls-find" role="search" aria-label="${this._t('findLabel')}">
        <input
          id="find-input"
          class="ls-find-input"
          type="text"
          aria-label="${this._t('find')}"
          aria-describedby="find-status"
          placeholder="${this._t('find')}"
          autocomplete="off"
          spellcheck="false"
          .value="${this._findQuery}"
          @input="${this._handleFindInput}"
          @keydown="${this._handleFindKeydown}"
        />
        <span id="find-status" class="ls-find-status" role="status">${this._findStatus}</span>
        <button
          type="button"
          class="ls-find-button"
          aria-label="${this._t('previousMatch')}"
          title="${this._t('previousMatchTitle')}"
          @click="${() => this._findStep(-1)}"
        ><span aria-hidden="true">&#x2191;</span></button>
        <button
          type="button"
          class="ls-find-button"
          aria-label="${this._t('nextMatch')}"
          title="${this._t('nextMatchTitle')}"
          @click="${() => this._findStep(1)}"
        ><span aria-hidden="true">&#x2193;</span></button>
        <button
          type="button"
          class="ls-find-button"
          aria-label="${this._t('closeFind')}"
          title="${this._t('closeFindTitle')}"
          @click="${() => this.closeFind()}"
        ><span aria-hidden="true">&#x2715;</span></button>
      </div>
    `;
  }

  /**
   * Place the filter menu (or the values popup) under its header cell,
   * inside the grid area. On a grid smaller than the menu it takes the whole
   * area and its content scrolls, so every control stays reachable.
   */
  private _getFilterMenuStyle(col: number, headerRow: number): Record<string, string> {
    const h = this._cellSize.height;
    const gridEl = this._grid;
    const shellWidth = gridEl?.clientWidth ?? 0;
    const shellHeight = gridEl?.clientHeight ?? 0;
    const margin = 4;
    const width = shellWidth ? Math.max(0, Math.min(260, shellWidth - 2 * margin)) : 260;
    // The bottom of the header cell; frozen cells don't move with the scroll position
    let top = h + this._rowTop(headerRow) + h - (headerRow < this._frozenRowCount ? 0 : this._scrollTop);
    let left =
      Y11nSpreadsheet.ROW_HEADER_WIDTH + this._colLeft(col) - (col < this._frozenColCount ? 0 : this._scrollLeft);
    if (shellWidth) left = Math.max(margin, Math.min(left, shellWidth - width - margin));
    // Room for 200px when the grid has it, moving up if needed; the whole height when it has not
    const wanted = shellHeight ? Math.min(200, shellHeight - 2 * margin) : 200;
    if (shellHeight && top + wanted > shellHeight - margin) top = shellHeight - wanted - margin;
    top = Math.max(shellHeight ? margin : 0, top);
    const styles: Record<string, string> = { top: `${top}px`, left: `${Math.max(0, left)}px`, width: `${width}px` };
    if (shellHeight) styles['max-height'] = `${Math.max(0, shellHeight - top - margin)}px`;
    return styles;
  }

  private _renderFilterMenu(menu: FilterMenuState, filter: FilterState) {
    const col = menu.col;
    const letter = colToLetter(col);
    const header = this._getCellDisplay(filter.range.start.row, col);
    const name = header ? this._t('filterColumnWithHeader', { col: letter, header }) : this._t('filterColumn', { col: letter });
    const matches = this._filterMenuMatches(menu);
    const shown = matches.slice(0, Y11nSpreadsheet.FILTER_MENU_MAX_VALUES);
    const checkedCount = matches.reduce((n, v) => n + (menu.checked.has(v) ? 1 : 0), 0);
    const allChecked = matches.length > 0 && checkedCount === matches.length;
    const searching = menu.search.trim() !== '';
    const item = (index: number) => ({
      'data-filter-item': String(index),
      tabindex: menu.focus === index ? 0 : -1,
    });
    return html`
      <div
        class="ls-filter-menu"
        role="dialog"
        aria-modal="true"
        aria-label="${this._t('filterMenuLabel', { column: name })}"
        style=${inlineStyle(this._getFilterMenuStyle(col, filter.range.start.row))}
        @keydown="${this._handleFilterMenuKeydown}"
      >
        <div class="ls-filter-row">
          <button
            type="button"
            class="ls-filter-action"
            ?disabled=${this.readOnly}
            @click="${() => this._sortFromFilterMenu('ascending')}"
          >${this._t('sortAToZ')}</button>
          <button
            type="button"
            class="ls-filter-action"
            ?disabled=${this.readOnly}
            @click="${() => this._sortFromFilterMenu('descending')}"
          >${this._t('sortZToA')}</button>
        </div>
        <button
          type="button"
          class="ls-filter-action"
          ?disabled=${!filter.criteria.has(col)}
          @click="${this._clearColumnFromFilterMenu}"
        >${this._t('clearColumnFilter', { col: letter })}</button>
        <input
          id="filter-search"
          class="ls-filter-search"
          type="search"
          aria-label="${this._t('searchValues')}"
          aria-describedby="filter-status"
          placeholder="${this._t('searchPlaceholder')}"
          autocomplete="off"
          spellcheck="false"
          .value="${menu.search}"
          @input="${this._handleFilterSearchInput}"
        />
        <div class="ls-filter-list" role="group" aria-label="${this._t('valuesToShow')}">
          <label class="ls-filter-option">
            <input
              type="checkbox"
              data-filter-item="0"
              tabindex="${item(0).tabindex}"
              .checked=${allChecked}
              .indeterminate=${checkedCount > 0 && !allChecked}
              ?disabled=${matches.length === 0}
              @change="${this._toggleAllFilterValues}"
            />
            <span>${this._t(searching ? 'selectAllSearchResults' : 'selectAllValues')}</span>
          </label>
          ${repeat(
            shown,
            (value) => value,
            (value, i) => html`
              <label class="ls-filter-option">
                <input
                  type="checkbox"
                  data-filter-item="${i + 1}"
                  tabindex="${item(i + 1).tabindex}"
                  .checked=${menu.checked.has(value)}
                  @change="${() => this._toggleFilterValue(value)}"
                />
                <span>${this._filterValueLabel(value)}</span>
              </label>
            `
          )}
        </div>
        <div id="filter-status" class="ls-filter-note" role="status">${
          matches.length === 0
            ? this._t('noMatchingValues')
            : matches.length > shown.length
              ? this._t('valuesShownLimited', { shown: shown.length, total: matches.length })
              : this._t('valuesSelected', { checked: checkedCount, total: matches.length })
        }</div>
        <div class="ls-filter-row ls-filter-buttons">
          <button
            type="button"
            class="ls-filter-ok"
            ?disabled=${checkedCount === 0}
            @click="${this._applyFilterMenu}"
          >${this._t('ok')}</button>
          <button type="button" class="ls-filter-action" @click="${() => this._closeFilterMenu(true)}"
            >${this._t('cancel')}</button
          >
        </div>
      </div>
    `;
  }

  private _renderColumnSpacer(size: number) {
    return html`<div style=${inlineStyle({ 'grid-column': `span ${size}` })}></div>`;
  }

  private _renderHeaderRow(cols: number[]) {
    const range = this._selection.range;
    const fullColumns = range.start.row === 0 && range.end.row === this.rows - 1;
    return html`
      <div class="ls-header-row" role="row" aria-rowindex="1">
        <div
          class="ls-corner-header"
          role="columnheader"
          aria-colindex="1"
          aria-label="${this._t('selectAll')}"
          tabindex="-1"
          @click="${this._handleSelectAll}"
          @keydown="${this._handleCornerKeydown}"
        ><span class="sr-only">${this._t('selectAll')}</span></div>
        ${layoutWithGaps(
          cols,
          this.cols,
          (c) => {
            const name = this._extensions.columnHeading(c);
            return html`
            <div
              class="ls-col-header ${c >= range.start.col && c <= range.end.col ? 'in-selection' : ''} ${this._frozenClasses(-1, c)}"
              style=${inlineStyle(c < this._frozenColCount ? { left: this._stickyLeft(c) } : {})}
              role="columnheader"
              aria-colindex="${c + 2}"
              aria-label="${this._t('columnHeader', { col: colToLetter(c) })}${name ? `, ${name}` : ''}"
              aria-selected="${fullColumns && c >= range.start.col && c <= range.end.col ? 'true' : nothing}"
              data-header-col="${c}"
              @pointerdown="${this._handleHeaderPointerDown}"
            >
              ${colToLetter(c)}${name ? html`<span class="ls-col-name">${name}</span>` : nothing}
              <div
                class="ls-col-resizer"
                aria-hidden="true"
                title="${this._t('resizeTitle')}"
                data-resize-col="${c}"
                @pointerdown="${this._handleResizerPointerDown}"
                @dblclick="${this._handleResizerDblClick}"
              ></div>
            </div>
          `;
          },
          (_start, size) => this._renderColumnSpacer(size)
        )}
      </div>
    `;
  }

  private _renderRows(rows: number[], cols: number[]) {
    type Segment = { key: string; row: number; gap: number };
    const segments = layoutWithGaps<Segment>(
      rows,
      this.rows,
      (row) => ({ key: `r${row}`, row, gap: 0 }),
      // A gap is as tall as the visible rows in it: hidden rows take no space
      (start, size) => ({ key: `g${start}`, row: start, gap: this._rowTop(start + size) - this._rowTop(start) })
    ).filter((seg) => seg.key.startsWith('r') || seg.gap > 0);

    return html`
      ${repeat(
        segments,
        (seg) => seg.key,
        (seg) =>
          seg.gap > 0
            ? html`<div style=${inlineStyle({ 'grid-column': '1 / -1', height: `${seg.gap}px` })}></div>`
            : this._renderRow(seg.row, cols)
      )}
    `;
  }

  private _renderCell(row: number, c: number) {
    const isSelected = this._selection.isCellSelected(row, c);
    const isActive = this._selection.isCellActive(row, c);
    const isRefTarget = this._refMode && row === this._refCursorRow && c === this._refCursorCol;
    const display = this._getCellDisplay(row, c);
    const key = cellKey(row, c);
    const locked = this._isCellLocked(key);
    const stored = this._internalData.get(key);
    const range = this._selection.range;
    // Not on a locked cell: what it would fill starts there
    const showFillHandle =
      !this.readOnly && !this._isEditing && !locked && row === range.end.row && c === range.end.col;
    const preview = this._fillPreview;
    const inFillPreview =
      preview !== null &&
      !isSelected &&
      row >= preview.start.row &&
      row <= preview.end.row &&
      c >= preview.start.col &&
      c <= preview.end.col;

    const cf = this._cf.resultFor(row, c);
    const cellStyles = this._getCellStyles(row, c, cf?.format);
    if (row < this._frozenRowCount) cellStyles.top = this._stickyTop(row);
    if (c < this._frozenColCount) cellStyles.left = this._stickyLeft(c);
    const filterHeader = this._isFilterHeader(row, c);
    const filtered = filterHeader && this._filter!.criteria.has(c);
    const array = this._internalData.get(key)?.array;
    const rule = locked || this.readOnly ? undefined : this._ruleAt(row, c);
    const hint = rule ? this._validationHint(rule, row, c) : '';
    const choice = rule?.type === 'list';
    const hasPopup = filterHeader || !!array || choice;
    const expanded = (filterHeader && this._filterMenu?.col === c) ||
      this._arrayCard?.key === key || this._choicePicker?.key === key;
    const presence = this._presenceAt(key);
    const added = this._extensions.cell({ row, col: c }, stored);
    if (added?.style) for (const [name, value] of Object.entries(added.style)) cellStyles[name] ??= value;

    return html`
      <div
        class="ls-cell ${isActive ? 'active-cell' : ''} ${isRefTarget ? 'ref-highlight' : ''} ${stored?.readOnly ? 'read-only-cell' : ''} ${!locked && this._activeState.protection ? 'unlocked-cell' : ''} ${inFillPreview ? 'fill-preview' : ''} ${filterHeader ? 'filter-header' : ''} ${choice ? 'choice-cell' : ''} ${cf ? this._cfClasses(cf) : ''} ${cellStyles['background-color'] ? 'has-fill' : ''} ${array ? 'array-cell' : ''} ${added?.classes ?? ''} ${this._spillClasses(row, c)} ${this._frozenClasses(row, c)}"
        role="gridcell"
        aria-colindex="${c + 2}"
        aria-selected="${isSelected}"
        aria-readonly="${this.readOnly || locked}"
        aria-current="${isActive ? 'true' : nothing}"
        aria-haspopup="${hasPopup ? 'dialog' : nothing}"
        aria-expanded="${hasPopup ? String(expanded) : nothing}"
        data-row="${row}"
        data-col="${c}"
        data-key="${key}"
        tabindex="${isActive ? 0 : -1}"
        style=${inlineStyle(cellStyles)}
        @pointerdown="${this._handleCellPointerDown}"
        @dblclick="${this._handleCellDblClick}"
      >
        ${cf ? this._renderCfGraphics(cf) : nothing}
        ${added?.graphic ?? nothing}
        ${array
          ? html`<span
              class="ls-array-button"
              aria-hidden="true"
              title="${this._t('showValuesTitle')}"
              @pointerdown="${this._handleArrayButtonPointerDown}"
              @dblclick="${(e: Event) => e.stopPropagation()}"
            >${array.cols === 1 || array.rows === 1 ? LIST_ICON : ARRAY_ICON}</span>`
          : nothing}
        <span class="cell-text ${cf && this._cfHidesValue(cf) ? 'sr-only' : ''}">${display}</span>
        ${array ? html`<span class="sr-only ls-array-label">, ${describeArray(array, this._l10n)}</span>` : nothing}
        ${hint ? html`<span class="sr-only">, ${hint}</span>` : nothing}
        ${choice
          ? html`<span
              class="ls-choice-button"
              aria-hidden="true"
              title=${hint}
              @pointerdown=${this._handleChoicePointerDown}
              @dblclick=${(e: Event) => e.stopPropagation()}
            >${CHEVRON_ICON}</span>`
          : nothing}
        ${cf && cf.labels.length > 0 ? html`<span class="sr-only ls-cf-label">, ${cf.labels.join(', ')}</span>` : nothing}
        ${added?.label ? html`<span class="sr-only ls-object-label">, ${added.label}</span>` : nothing}
        ${presence ? this._renderPresence(presence) : nothing}
        ${filterHeader
          ? html`<span
              class="ls-filter-button ${filtered ? 'filtered' : ''}"
              aria-hidden="true"
              title="${this._t(filtered ? 'filterOptionsFilteredTitle' : 'filterOptionsTitle')}"
              data-filter-col="${c}"
              @pointerdown="${this._handleFilterButtonPointerDown}"
              @dblclick="${(e: Event) => e.stopPropagation()}"
            >${filtered ? FUNNEL_ICON : CHEVRON_ICON}</span>`
          : nothing}
        ${showFillHandle
          ? html`<div
              class="ls-fill-handle"
              aria-hidden="true"
              @pointerdown="${this._handleFillHandlePointerDown}"
              @dblclick="${this._handleFillHandleDblClick}"
            ></div>`
          : nothing}
      </div>
    `;
  }

  private _renderRow(row: number, cols: number[]) {
    const range = this._selection.range;
    const inSelection = row >= range.start.row && row <= range.end.row;
    const fullRow = inSelection && range.start.col === 0 && range.end.col === this.cols - 1;
    // Row numbers of a filtered table are coloured, as in Excel, since they skip hidden rows
    const filter = this._filter;
    const filteredRow =
      filter !== null && filter.criteria.size > 0 && row > filter.range.start.row && row <= filter.range.end.row;
    return html`
      <div class="ls-row" role="row" aria-rowindex="${row + 2}">
        <div
          class="ls-row-header ${inSelection ? 'in-selection' : ''} ${filteredRow ? 'filtered-row' : ''} ${this._frozenClasses(row, -1)}"
          style=${inlineStyle(row < this._frozenRowCount ? { top: this._stickyTop(row) } : {})}
          role="rowheader"
          aria-colindex="1"
          aria-label="${this._t('rowHeader', { row: row + 1 })}"
          aria-selected="${fullRow ? 'true' : nothing}"
          data-header-row="${row}"
          @pointerdown="${this._handleHeaderPointerDown}"
        >${row + 1}</div>
        ${repeat(
          layoutWithGaps<{ key: string; tpl: unknown }>(
            cols,
            this.cols,
            (c) => ({ key: `c${c}`, tpl: this._renderCell(row, c) }),
            (start, size) => ({ key: `g${start}`, tpl: this._renderColumnSpacer(size) })
          ),
          // Keyed so the focused cell's element is never reused for another column
          (seg) => seg.key,
          (seg) => seg.tpl
        )}
      </div>
    `;
  }

  private _getAnnouncement(activeCell: CellCoord): string {
    const ref = `${colToLetter(activeCell.col)}${activeCell.row + 1}`;
    const display = this._getCellDisplay(activeCell.row, activeCell.col);
    let base = display ? this._t('cellValue', { ref, value: display }) : ref;
    const { before, after, placed } = this._extensions.announce(activeCell, this._spoken.from) ?? {};
    if (before) base = `${before}, ${base}`;
    if (after) base += `, ${after}`;
    const cell = this._getCell(activeCell.row, activeCell.col);
    if (cell?.array) {
      // On a filter header, Alt+Down belongs to the filter menu
      const keys = this._isFilterHeader(activeCell.row, activeCell.col) ? 'Alt+Shift+V' : 'Alt+Down';
      base += `, ${this._t('arrayHint', { description: describeArray(cell.array, this._l10n), keys })}`;
    }
    if (placed) {
      // Where it is in the pivot table says more than which cell has the formula
    } else if (cell?.spilledFrom !== undefined) {
      base += `, ${this._t('spilledFrom', { ref: coordToRef(parseKey(cell.spilledFrom)) })}`;
    } else if (cell?.spill) {
      const end = { row: activeCell.row + cell.spill.rows - 1, col: activeCell.col + cell.spill.cols - 1 };
      base += `, ${this._t('spillsTo', { ref: coordToRef(end) })}`;
    } else if (cell?.displayValue === '#SPILL!' && cell.rawValue.startsWith('=')) {
      const needs = this._formulaEngine.blockedSpill(cellKey(activeCell.row, activeCell.col));
      if (needs) {
        base += `, ${this._t(
          activeCell.row + needs.rows > this.rows || activeCell.col + needs.cols > this.cols ? 'spillNoFit' : 'spillBlocked'
        )}`;
      }
    }
    const cf = this._cf.resultFor(activeCell.row, activeCell.col);
    if (cf && cf.labels.length > 0) base += `, ${cf.labels.join(', ')}`;
    if (this._isFilterHeader(activeCell.row, activeCell.col)) {
      base += `, ${this._t(this._filter!.criteria.has(activeCell.col) ? 'filterHeaderFilteredHint' : 'filterHeaderHint')}`;
    }
    const hint = this._activeValidationHint();
    if (hint) base += `, ${hint}`;

    const range = this._selection.range;
    const selRows = range.end.row - range.start.row + 1;
    const selCols = range.end.col - range.start.col + 1;
    if (selRows > 1 || selCols > 1) {
      const allRows = selRows === this.rows;
      const allCols = selCols === this.cols;
      if (allRows && !allCols) {
        return this._t(selCols > 1 ? 'selectedColumns' : 'selectedColumn', {
          base,
          first: colToLetter(range.start.col),
          last: colToLetter(range.end.col),
        });
      }
      if (allCols && !allRows) {
        return this._t(selRows > 1 ? 'selectedRows' : 'selectedRow', {
          base,
          first: range.start.row + 1,
          last: range.end.row + 1,
        });
      }
      return this._t('selectedRange', {
        base,
        rows: this._t('selectionRows', { count: selRows }),
        cols: this._t('selectionColumns', { count: selCols }),
      });
    }

    return base;
  }

  protected updated(): void {
    // The render's budget is over: a query from code later (getConditionalFormatResult) has none
    this._cfDeadline = null;
    if (this._cfTimedOut) {
      this._cfTimedOut = false;
      this._contentChanged();
    }
    this._reportHistory();
    this._reportPresence();
    if (this._localeChanged) {
      this._localeChanged = false;
      // A toolbar and other parts that show the grid's language follow it
      this.dispatchEvent(
        new CustomEvent<LocaleChangeDetail>('locale-change', {
          detail: { locale: this.locale || null },
          bubbles: true,
          composed: true,
        })
      );
    }
    if (this._isEditing && this._editor) {
      this._editor.focus();
      if (this._refMode) {
        // Place cursor after the inserted reference
        this._editor.setSelectionRange(this._refInsertEnd, this._refInsertEnd);
      } else if (this._editorNeedsCursorReset) {
        // Place cursor at the end only when editing first starts
        this._editorNeedsCursorReset = false;
        this._editor.setSelectionRange(this._editValue.length, this._editValue.length);
      }
    }
  }
}

declare global {
  interface HTMLElementTagNameMap {
    'y11n-spreadsheet': Y11nSpreadsheet;
  }
}
