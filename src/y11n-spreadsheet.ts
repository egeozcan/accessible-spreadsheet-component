import { LitElement, html, nothing } from 'lit';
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
  type BorderEdge,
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
  type FilterTarget,
  type SheetTable,
  type MergedRange,
  type FilterChangeDetail,
  type NumberFormatOptions,
  type ConditionalFormatChangeDetail,
  type ConditionalFormatPreset,
  type ConditionalFormatResult,
  type ConditionalFormatRule,
  type ConditionalFormatRuleInput,
  type CellArray,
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
  type OverflowNumbers,
  type AddChartOptions,
  type AddSlicerOptions,
  type AddSparklinesOptions,
  type AddTableOptions,
  type ChartChanges,
  type SheetChart,
  type SheetComment,
  type SheetScenario,
  type SheetSlicer,
  type SheetValidation,
  type SheetSparkline,
  type SlicerChanges,
  type TableChanges,
  type TableInfo,
  type PivotTarget,
  cellKey,
  colToLetter,
  coordToRef,
  formatNumber,
  formatsEqual,
  keepsEmptyCell,
  keptCellFlags,
  parseKey,
  refToCoord,
} from './types.js';
import { SelectionManager, findDataEdge } from './controllers/selection-manager.js';
import { todaySerial } from './utils/date-serial.js';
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
import { sortValueOf, type SortValue } from './utils/sort.js';
import { canonicalLiteral } from './utils/input-parse.js';
import { canonicalizeFormula, localizeFormula } from './utils/formula-locale.js';
import { type LocaleDefinition, resolveLocale } from './locale/locale.js';
import { type Localization, type MessageParams, resolveLocalization } from './i18n/messages.js';
import type { CollabStrings, GridStrings, SpreadsheetStringsOverride } from './i18n/strings.js';
import { arrayToFormula, listConversion, listItemsOf } from './utils/list.js';
import { formatSeriesNumber } from './utils/series.js';
import { EvalTimeoutError, FormulaEngine, isValidName, renameSheetInFormula } from './engine/formula-engine.js';
import { filteredRows } from './engine/filter.js';
import { sheetFilters } from './engine/sheet-filters.js';
import { applyDisplay, displayText, numberFormatOf, plainNumber, prepareCells, setPivotFormats } from './engine/display.js';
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
import { MAX_FORMULA_LENGTH, sheetPrefix } from './engine/parser.js';
import { engineChartCells } from './engine/chart-cells.js';
import { foldCase } from './engine/values.js';
import { freeSheetName, nextSheetName, validateSheetName } from './utils/sheet-names.js';
import { randomUuid } from './utils/ids.js';
import { cloneCell, hasContent, keysOf, sheetSizeFor, storedCell, writtenFormat } from './utils/cells.js';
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
  moveRule,
  normalizeConditionalRule,
  rangeToA1,
} from './utils/conditional-format.js';
import { frozenAfterStructureChange, widthsAfterStructureChange } from './utils/structure.js';
import {
  type AddSheetOperation,
  type CellWrite,
  type SortOperation,
  type StructureOperation,
  type Operation,
  type RemoveNameOperation,
  type RenameNameOperation,
  type RenameSheetOperation,
  type SetCellsOperation,
  type SetNameOperation,
  type Transaction,
  type TransactionSource,
  isSequenced,
  parseOperations,
} from './collab/operations.js';
import { applyOperations } from './collab/apply.js';
import { diffObjects, diffWorkbooks } from './collab/diff.js';
import { jsonClone } from './utils/json.js';
import {
  type CellDelta,
  type CellUpdate,
  type CommandBatch,
  type FilterState,
  type SelectionSnapshot,
  type SheetState,
  type SortBatch,
  type StructureBatch,
  type StructureCellDelta,
  type WidthDelta,
  newSheetState,
} from './grid/state-types.js';
import { FilterCommands, type FilterHost } from './grid/filter-commands.js';
import { type FilterList, asCriteria, filterAt, filterChanges, filterDetail, filterHeaderAt, filterInfo, filterOf, followTables, hiddenByFilters, lostFilters, moveLostFilters, moveFilters, sameFilters, stepFilters } from './grid/filters.js';
import { type SheetLines, fittedLines, lineChanges, movedLines, restoreLines, sameWidths, storedLines, writtenLines } from './grid/sheet-lines.js';
import { addLines, effectiveLines, hasLine, lineSet, linesOf } from './utils/line-ranges.js';
import { LinesExtension } from './grid/extensions/lines.js';
import { type Axis, type LineCommand, MAX_SIZED_ROWS, lineSize } from './lines/commands.js';
import { gridStyles } from './grid/styles.js';
import { AxisLayout, type AxisLines, AxisMemo } from './grid/axis-layout.js';
import {
  BUFFER,
  type Pane,
  canFreeze,
  frozenSize,
  gridTemplateColumns,
  isLineInView,
  layoutWithGaps,
  linesInView,
  pageStep,
  pageWithin,
  placeOf,
  notePlace,
  popupStyle,
  scrollAfterResize,
  scrollToShow,
  stickyLeft,
  stickyTop,
} from './grid/window.js';
import { conditionalIconStyles } from './components/conditional-icons.js';
import { remoteStructureText, selectionText, structureOperation, structureRefusal, structureText } from './grid/announcements.js';
import { describeArray } from './grid/array-text.js';
import type { BorderPreset } from './formats/borders.js';
import type { CellFormatChange } from './formats/merge.js';
import type { FormatTab } from './components/y11n-format-dialog.js';
import { type CellMenu, type CellMenuCommands, buildCellMenu, cellMenuLabel, oneSection, targetOf } from './grid/cell-menu.js';
import { type CommentOptions, CommentsExtension } from './grid/extensions/comments.js';
import { FormatCommands, type FormatHost, customCodes } from './grid/format-commands.js';
import { type CellFormatHost, FormatExtension } from './grid/extensions/format.js';
import { incomingCells, remapSelection, sortCells, structureCells } from './grid/moved-cells.js';
import { SHORTCUTS, shortcutOf, shortcutsAttribute } from './grid/shortcuts.js';
import { CellProbe } from './controllers/cell-probe.js';
import { type FitSheet, RowFitter } from './controllers/row-fitter.js';
import { LineResizer } from './controllers/line-resizer.js';
import { type Growth, canMoveLine, growField, insertText, isComposing, isEnterInput, isLineBreakKey, pasteLine } from './controllers/text-field.js';
import { lineBreaks, onOneLine, saidLines } from './utils/line-breaks.js';
import { type BorderGrid, borderGrid, edgesOf } from './grid/cell-borders.js';
import { MergeMemo, linesToRender, mergedEdges, mergedInRow, mergedStyles } from './grid/merged-layout.js';
import { type MergeIndex, type MergedCell, sortBlocker } from './merges/merge.js';
import { type CopiedMerge, copiedMerges } from './merges/writes.js';
import { type MergeKind, MergesExtension, mergeStyles } from './grid/extensions/merges.js';
import { rangeBetween } from './merges/navigate.js';
import { CellTexts, type TextHost, drawnText, saidApart, textClasses } from './grid/cell-text.js';
import { fitWidths } from './grid/fit-widths.js';
import { cellRoom, cellStyles, conditionalClasses, conditionalGraphics, conditionalHidesValue } from './grid/cell-look.js';
import {
  type FillSheet,
  fillDownTarget,
  fillTargetFor,
  filledMerges,
  planAutoFill,
  planAutoSum,
  planFill,
  seedLines,
} from './grid/fill.js';
import { cycleReference, isReferencePosition, shiftFormula } from './grid/formula-text.js';
import { ARRAY_ICON, CHEVRON_ICON, FUNNEL_ICON, LIST_ICON } from './grid/icons.js';
import { type ChoiceHost, ChoicePicker } from './grid/parts/choice-picker.js';
import { ConditionalFormatManager, type ConditionalFormatsHost, type RulesOutcome } from './grid/parts/conditional-formats.js';
import { type ColumnValues, FilterMenu, type FilterMenuHost, distinctValues } from './grid/parts/filter-menu.js';
import { FindBar, type FindHost } from './grid/parts/find-bar.js';
import { type NamesHost, NamesPart } from './grid/parts/names.js';
import { PasteSpecial, type PasteSpecialHost, type PasteSpecialOptions } from './grid/parts/paste-special.js';
import { ValuesCard, type ValuesCardHost } from './grid/parts/values-card.js';
import { type SelectionSummary, summarizeSelection } from './grid/selection-summary.js';
import { type InputCell, currentTimeText, editText, readTyped, todayText } from './grid/typed-input.js';
import { serializeWorkbookNames, serializeWorkbookSheet } from './grid/workbook-codec.js';
import { LostEdit } from './grid/lost-edit.js';
import { type OpenText, moveOpenText } from './grid/open-text.js';
import { type Place, type PlaceChange, movedText, sortedRange } from './grid/held-places.js';
import type { MoveText } from './components/follow.js';
import { type DialogsHost, GridDialogs } from './grid/dialogs.js';
import { cellOps, nameOps } from './grid/ops.js';
import { sendsFirst } from './grid/sends-first.js';
import { Progressive } from './grid/progressive.js';
import { ScrollPlace, type ScrolledGrid } from './grid/scroll-place.js';
import { type Intent, type Later, type Proposal, followColumn, followRename, inTurn, intentAction, intentOperations, moveIntent, sheetTarget, stepsAfter, stillMeant, waitingIntents } from './grid/proposals.js';
import { type Cells, Chosen } from './grid/chosen.js';
import { clipToData, copiedSort, looksLikeHeader, rangeAround, sortText, sortedOrder } from './grid/sorting.js';
import { InputCheck, choiceInput, lengthProblem, problemText } from './grid/validation.js';
import { growsTooLong } from './grid/formula-growth.js';
import { checkCells, checkedRange, checkedWidths, checkEdge, checkFilterValues, checkFormat, checkKey, checkMeta, checkNames, checkRule, checkRuleCount, checkSheet, checkText, checkWrites, isStorableData, isTooLong, objectProblem, sheetSize, tooManyRules } from './grid/storable.js';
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
  historyCommand,
  needsServer,
  restoreObjects,
  withVettedCells,
  withoutNewer,
  writtenCells,
} from './grid/commands.js';
import {
  type DataMenuSection, type HostViewport, type InputProblem, type ObjectsHost, type PastedCells, type Step, type UserEdit, combineExtensions,
} from './grid/objects-host.js';
import { CopiedCells, PendingCut } from './grid/copied-cells.js';
import { protectedSheetOf } from './grid/protection.js';
import type { Command, SheetView } from './objects/command.js';
import type { PivotModel } from './pivot/model.js';
import { FloatingLayer, floatingStyles } from './controllers/floating-layer.js';
import { FocusKeeper } from './controllers/focus-keeper.js';
import { ChartsExtension, chartStyles } from './grid/extensions/charts.js';
import { SlicersExtension, slicerStyles } from './grid/extensions/slicers.js';
import { PivotsExtension, type PivotInfo, pivotStyles } from './grid/extensions/pivots.js';
import { TablesExtension, tableStyles } from './grid/extensions/tables.js';
import { type InvalidCell, type ValidationChanges, ValidationExtension, type ValidationInput } from './grid/extensions/validation.js';
import { type GoalSeekOptions, type ScenarioChanges, type ScenarioInput, WhatIfExtension } from './grid/extensions/whatif.js';
import type { GoalSeekResult } from './whatif/goal-seek.js';
import { createWorkbookView } from './grid/workbook-view.js';
import type { WorkbookView } from './objects/command.js';
import {
  type OperationsBatch,
  followBatch,
  invertOperations,
  isTableOperation,
  rewriteBatch,
} from './collab/batch.js';
import type { TableOperation } from './collab/operation-types.js';
import { type ObjectOperation, eachRun, objectsAfterRun } from './collab/object-runs.js';
import { findObject, inRange, sameRange } from './objects/collection.js';
import {
  NO_OBJECTS,
  type SheetObjects,
  OBJECT_EVENTS,
  OBJECT_KEYS,
  adjustSheetObjects,
  fitSheetObjects,
  mapSheetObjectFormulas,
  objectsOf,
  permuteSheetObjects,
  withList,
} from './sheet-objects.js';
import { type FormulaRewrite, applyTableOperation, formulaRewrite, insertedHeaders, tableSheet, usesNamesOf } from './tables/operations.js';
import type { FormulaCell } from './tables/rewrite.js';
import {
  type HistoryChange,
  type StaleSummary,
  changeOf,
  formatStaleMessage,
  oppositeOf,
  orderBack,
  restoreOverCells,
  rewriteBatchFormulas,
  staleCheckedBatch,
  transformBatchOverRemote,
} from './grid/collab-history.js';
import './components/y11n-formula-bar.js';
import type { FormulaBarMode, NameBoxCommitDetail, Y11nFormulaBar } from './components/y11n-formula-bar.js';
import './components/y11n-sheet-tabs.js';
import type { Y11nSheetTabs } from './components/y11n-sheet-tabs.js';
import type { NameSaveDetail } from './components/y11n-name-manager.js';
import type { ToolbarAction, ToolbarItem } from './components/y11n-toolbar.js';

export type { PasteMode, PasteSpecialOptions } from './grid/parts/paste-special.js';

type ChangeSource = NonNullable<DataChangeDetail['source']>;

/** Whether a press is for the context menu: the right button, or on a Mac a click with Control. */
const opensMenu = (e: PointerEvent): boolean => e.button === 2 || (e.button === 0 && e.ctrlKey && /mac/i.test(navigator.platform));

const ARROW_DELTAS: Record<string, [number, number]> = {
  ArrowUp: [-1, 0],
  ArrowDown: [1, 0],
  ArrowLeft: [0, -1],
  ArrowRight: [0, 1],
};

/** What applying one remote transaction carries along (`applyRemote()`). */
interface RemoteContext {
  /** Who made the change: a co-editor, or a command of this grid (`_runOperations()`) */
  source: ChangeSource;
  author?: string;
  skip(op: Operation, reason: string): void;
  /** Say nothing (a rollback of the user's own change, which is announced as a whole) */
  quiet?: boolean;
}

/** A change from outside while it is applied (see `_applyServed()`). */
interface Served {
  typing: OpenText | null;
  /** The user's own, which waited for the server */
  own: boolean;
  /** Whether the selection stays with its cells rather than in its place */
  follow: boolean;
  /** Not made by the server: what it changes goes out */
  sends: boolean;
  /** The number of the action it confirms, which its batch gets */
  confirms?: number;
  author?: string;
  /** Why the edit that was open ended */
  ended: string;
}

/** What a row or column change is asked for with. */
interface StructureOptions {
  /** An insertion below or right of its cells, not before them */
  after?: boolean;
  /** It is for the rows or columns it names, not for the selection */
  named?: boolean;
  done?(): void;
}

interface ServedOptions extends Partial<Pick<Served, 'own' | 'follow' | 'author' | 'sends' | 'confirms'>> {
  /** Runs once it is made and told */
  done?(): void;
}

/** Options for `loadWorkbook()`. */
export interface LoadWorkbookOptions {
  /** Cells by sheet id that replace the stored ones: a local sheet's cells, which are never stored. A sheet grows to hold them */
  sheetCells?: Record<string, GridData | Record<string, WorkbookCell>>;
  /** Keep the shown sheet, and each sheet's selection and scroll position, where the sheet still exists */
  preserveView?: boolean;
  /** With `preserveView`, keep what is being typed where its cell still exists (for the same workbook with its rows and columns in place). `false`: say that it is lost */
  preserveEdit?: boolean;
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

/** Options for `toCSV()`. */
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
 * @fires before-format-change - Before a user changes the format of cells (cancelable)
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
 * @fires before-validation-change - Before a user sets or removes stored validation rules (cancelable)
 * @fires before-comment-change - Before a user adds, changes, resolves or deletes comments (cancelable)
 * @fires comment-change - After the comments of a sheet change, by anyone (`source: 'remote'` for co-editors)
 * @fires validation-change - After the stored validation rules of a sheet change (also on undo/redo)
 * @fires locale-change - After the `locale` or `strings` property changed
 * @fires presence-change - When the sheet shown, the active cell, the selection or whether a cell is edited changes
 *
 * @csspart editor - The inline cell editor input element
 * @csspart lost-edit-note - The note that what is typed is ignored, after a co-editor's change ended an edit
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
  /**
   * A number too wide for its column is rounded, or shown as `####` where
   * that could be misread (`fit`, the default), or cut off (`clip`). What is
   * said, copied, found and filtered is the whole number either way.
   */
  @property({ type: String, attribute: 'overflow-numbers' }) overflowNumbers: OverflowNumbers = 'fit';
  /**
   * Which cells have a menu (right click, Shift+F10, the Menu key): `all`,
   * the default, or `objects` for those of tables and pivot tables only,
   * with the browser's own menu on the others. A `contextmenu` event that a
   * listener has prevented opens neither.
   */
  @property({ type: String, attribute: 'cell-menu' }) cellMenu: 'all' | 'objects' = 'all';
  /** Who comments here: written with new comments. One's own comments can be edited and deleted. `id` is the host's for the person */
  @property({ attribute: false }) currentUser: SheetComment['author'] | null = null;
  /** Let users comment in a read-only grid */
  @property({ type: Boolean, attribute: 'comments-in-read-only' }) commentsInReadOnly = false;
  /** Ids of keyboard shortcuts the grid leaves alone: `formatCells` (Ctrl+1), `hideRows` (Ctrl+9), `unhideRows` (Ctrl+Shift+9), `comments` (Shift+F2), `dataMenu` (Alt+Shift+D), `lineBreak` (Alt+Enter while editing). In the attribute, separated by spaces. */
  @property({ attribute: 'disabled-shortcuts', converter: shortcutsAttribute }) disabledShortcuts: readonly string[] = [];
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
    const lists = this._input.setRules(rules);
    this._validationRules = rules;
    this._clipboardManager.readLabel = lists
      ? (key, text) => {
          const rule = this._input.ruleAt(parseKey(key));
          return rule?.type === 'list' ? choiceInput(rule, text) : undefined;
        }
      : null;
  }
  private _validationRules: readonly ValidationRule[] = [];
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
   * Turned off, what still waits is made at once and emitted as applied.
   */
  @property({ type: Boolean, reflect: true })
  get collaborative(): boolean {
    return this._collaborative;
  }
  set collaborative(value: boolean) {
    this._collaborative = value;
    // Nobody may answer the proposal any more: it is made as any other change is now, and what waits behind it after it
    const proposal = value ? null : this._proposal;
    if (!proposal) return;
    this._proposal = null;
    this._emitProposal(proposal.intent);
    this._nextProposal();
  }
  private _collaborative = false;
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

  /**
   * Whether rows without a height of their own are as tall as the wrapped
   * and large text in them needs. Each reader's own (their fonts and text
   * spacing count), so nothing about it is stored or sent. With
   * `auto-fit-rows="false"` every row has the default height.
   */
  @property({ attribute: 'auto-fit-rows', converter: { fromAttribute: (value) => value !== 'false' } }) autoFitRows = true;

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

  /** Cells a fill-handle drag would fill, for the drag preview */
  @state() private _fillPreview: SelectionRange | null = null;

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
  /** The spill range the active cell is part of, outlined while it is active */
  private _activeSpill: SelectionRange | null = null;

  /** Track scroll position for virtual rendering */
  @state() private _scrollTop = 0;
  @state() private _scrollLeft = 0;

  // ─── DOM Refs ───────────────────────────────────────

  @query('#editor') private _editor!: HTMLTextAreaElement;
  private _editorGrowth: Growth = { extra: 0, up: 0 };
  @query('.ls-grid') private _grid!: HTMLDivElement;

  // ─── Controllers / Managers ─────────────────────────

  private _selection = new SelectionManager(this, this.rows, this.cols, (row) => this._isRowHidden(row), (col) => this._colAxis.isHidden(col), () => this._merges);
  /** While a cell is edited `updated()` focuses the editor */
  protected readonly _focusKeeper = new FocusKeeper(this, () => (this._isEditing ? null : this._activeCellElement));
  private _formulaEngine = new FormulaEngine({
    filteredRows: (name) => this._filteredRowsOf(name),
    hiddenRows: (name) => {
      const state = this._findSheet(name);
      if (!state || state.hiddenRows.length === 0) return undefined;
      const lines = effectiveLines(state.hiddenRows, this._sheetRows(state));
      return { has: (row) => hasLine(lines, row) };
    },
  });
  private _clipboardManager = new ClipboardManager();
  /** Only formulas actually cleared by the last cut can move on the next paste. */
  private _pendingCut: PendingCut | null = null;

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
  private _proposal: Proposal | null = null;
  private _intents: Intent[] = [];
  /** While a transaction or a confirmation from outside is applied (see `_applyServed()`) */
  private _served: Served | null = null;
  /** The inverse each recent applied transaction was emitted with, by id (`rejectTransaction()`) */
  private _inverses = new Map<string, Operation[]>();

  /** Track which cell started editing for commit logic */
  private _editingCellKey: string | null = null;

  /** How many batches have been recorded: numbers them (`CommandBatch.n`) */
  private _recorded = 0;
  private _undoStack: CommandBatch[] = [];
  private _redoStack: CommandBatch[] = [];
  /** What the last `history-change` reported: undo and redo available */
  private _historyReported = '00:0';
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
  private _progressive: Progressive | null = null;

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
  private _resizePreview: { axis: Axis; lines: AxisLines['preview'] } | null = null;
  /** Px the grid has to be scrolled by with the next render, so that what is in view stays where it is */
  private _scrollShift = { top: 0, left: 0 };
  /** Bumped whenever a column width changes (`_colWidths` is changed in place), for `_colAxis` */
  private _colWidthsRevision = 0;
  private readonly _rowMemo = new AxisMemo();
  private readonly _colMemo = new AxisMemo();
  private readonly _dataRowMemo = new AxisMemo();
  private readonly _dataColMemo = new AxisMemo();
  private readonly _probe = new CellProbe(
    () => this.renderRoot?.querySelector<HTMLElement>('.ls-cell-probe') ?? null,
    () => {
      this._fitter.reset();
      queueMicrotask(() => this.requestUpdate()); // Not within the drawing it is measured in
    }
  );
  /** Heights of the rows with wrapped or large text, as they are on this screen */
  private readonly _fitter = new RowFitter(() => this.renderRoot?.querySelector<HTMLElement>('.ls-cell-probe') ?? null);
  private readonly _texts: CellTexts = new CellTexts(this._createTextHost());

  /** Bumped whenever a filter changes, so stale async work can tell */
  private _filterRevision = 0;
  /** Bumped when any sheet's values or formats may have changed */
  private _contentRevision = 0;

  /**
   * Conditional-format rules in priority order. Treated as immutable like
   * the filters: every change builds a new array, so undo can hold on to old ones.
   */
  private _cfRules: readonly ConditionalFormatRule[] = [];
  /** Bumped whenever the rules change, to detect a reentrant change during `before-conditional-format-change` */
  private _cfRevision = 0;
  private _cfNextId = 1;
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
  /** Computes for many cells one by one what reads the same ranges; a new one with every change (`_contentChanged()`) */
  private _reading = this._formulaEngine.reader();
  /** When conditional-format formulas stop being evaluated in this render (`calcBudget`); null: no limit */
  private _cfDeadline: number | null = null;
  /** Set when a conditional-format formula ran out of the budget in this render */
  private _cfTimedOut = false;

  /** A conditional-format formula's value, or null when this render's `calcBudget` ran out (the rule does not apply) */
  private _cfEvaluate(formula: string, at?: CellCoord) {
    const evaluate = () => this._reading(() => this._formulaEngine.evaluateCommitted(formula, undefined, at));
    if (this._cfDeadline === null) return evaluate();
    this._formulaEngine.setDeadline(this._cfDeadline);
    try {
      return evaluate();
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

  /** Alt+Shift+Left/Right step, in px */
  private static readonly COL_RESIZE_STEP = 8;
  /** The `_cellSize` object the last render used */
  private _renderedCellSize = this._cellSize;
  /** How many rows and columns the last render drew */
  private _renderedLines = { rows: 0, cols: 0 };
  private _cellSizeObserver: ResizeObserver | null = null;
  private _viewObserver: ResizeObserver | null = null;

  // ─── Lifecycle ──────────────────────────────────────

  connectedCallback(): void {
    super.connectedCallback();
    // Re-attach after a move in the DOM; the first attach happens in firstUpdated
    if (!this.hasUpdated) return;
    this._observeCellSize();
    this._probe.connect();
  }

  disconnectedCallback(): void {
    super.disconnectedCallback();
    this._cellSizeObserver?.disconnect();
    this._viewObserver?.disconnect();
    this._place.left();
    this._probe.disconnect();
    this._choicePicker.close(false);
    this._dialogs.closeAll();
    if (this._remoteTimer !== null) clearTimeout(this._remoteTimer);
    this._remoteTimer = null;
  }

  protected firstUpdated(): void {
    // Measure synchronously so API calls right after the first render
    // (scrolling, editor placement) already use the real size. The re-render
    // with it is left to the ResizeObserver's initial callback: requesting an
    // update from firstUpdated trips Lit's change-in-update warning.
    this._probe.connect(() => this._measureCellSize());
    if (this._fitter.unmet) this.updateComplete.then(() => this.requestUpdate());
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
      this.rows = sheetSize(this.rows, 'rows');
      this.cols = sheetSize(this.cols, 'cols');
      this._selection.setBounds(this.rows, this.cols);
      resized = this._syncEngineSize();
    }
    this._syncPendingData();
    if (resized) {
      // The size bounds spills and whole-column references, also for formulas on other sheets
      this._recalcAll();
    }
    if (changedProps.has('readOnly') && this.readOnly && this._isEditing) {
      // The grid became read-only mid-edit: discard the edit
      this._exitRefMode();
      this._cancelEdit();
    }
    if (this._choicePicker.isOpen) {
      const other = [this._valuesCard, this._filterMenu, this._pasteSpecial, this._cfManager, this._names].some((part) => part.isOpen);
      if (other || !this._choicePicker.isCurrent) this._choicePicker.close(!other);
    }
    this._dialogs.checkContent();
    // Whatever hid it: the grid's tab stop is a cell that is drawn
    if (!this._isEditing && this._leaveHidden(true)) void this.updateComplete.then(() => this._dispatchSelectionChange());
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
    // Conditional formats evaluate formulas for the cells about to be drawn: within the budget
    const budget = this._budgetMs;
    this._cfDeadline = budget === null ? null : Date.now() + budget;
    this._fitRows();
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
    checkCells(data, 'setData', this._activeState.local);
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
    this.requestUpdate();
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
          }
          checkText(value, 'fromCSV', cellKey(row, col));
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

    return this._sortCells({ range: this._selection.range, active: this._selection.activeCell }, direction);
  }

  /**
   * Sort what cells are in: their table, their filter or the block of data
   * around them. With `seen`, it was asked for while another change waited:
   * all the user saw in that block then is sorted, with a blank line in it by
   * now too, below the header they saw.
   */
  private _sortCells(cells: Cells, direction: SortDirection, seen?: { block: Place; header: Place | null } | null): boolean {
    const { range: selected, active } = cells;
    const keys = [{ col: active.col, direction }];
    const single = this._isOneCell(selected);
    // Inside a table or a filter: all of that, below its header row
    const table = single ? this._extensions.dataRegion(active) ?? filterAt(this._activeState.filters, active.row, active.col)?.range : null;
    let range = table ?? (single ? this._currentRegion(active.row, active.col) : clipToData(selected, active, this._internalData));
    // Sorting one column of a wider table would split its records apart, so
    // sort the whole table instead (Excel's default when it asks)
    if (range && !table && range.start.col === range.end.col) {
      // Grow from the column's first filled cell: the active cell may be below the data
      let row = range.start.row;
      while (row < range.end.row && !this._isCellFilled(row, range.start.col)) row++;
      const region = this._currentRegion(row, range.start.col);
      if (region && region.start.col < region.end.col) range = region;
    }
    let hasHeader = !!table || (!!range && looksLikeHeader(range, this._internalData));
    if (this._proposal) {
      const hold = (cells: SelectionRange) => this._dialogs.hold(cells, { sorted: true, returns: true });
      const saw = range && { block: hold(range), header: hasHeader ? hold({ start: range.start, end: range.start }) : null };
      return this._later({ action: 'actionSort', run: (now) => this._sortCells(now, direction, saw) });
    }
    if (range && !table && seen && !seen.block.gone && inRange(seen.block.range, active.row, active.col)) {
      const around = rangeAround(range, seen.block.range);
      const { header } = seen;
      // A blank line in it can leave the header a gap, too
      if (!sameRange(around, range)) hasHeader = looksLikeHeader(around, this._internalData) || (!!header && !header.gone && header.cell.row === around.start.row);
      range = around;
    }
    if (!range) {
      this._modeAnnouncement = this._t('nothingToSort');
      return false;
    }
    return this._sortRange({ range, keys, hasHeader }, 'user');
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
    this._resizeColumns(checkedWidths(widths, this.cols, 'setColumnWidths'), 'programmatic');
  }

  /** The height of a row in px; 0 when it is hidden. */
  getRowHeight(row: number): number {
    return this._rowAxis.size(row);
  }

  /**
   * The row heights set by hand, keyed by 0-based row index. Pass the result
   * to `setRowHeights()` to restore a saved layout.
   */
  getRowHeights(): Record<number, number> {
    return Object.fromEntries([...this._activeState.rowHeights].filter(([row]) => row < this.rows).sort((a, b) => a[0] - b[0]));
  }

  /**
   * Set the height of a row in px, or `null` to let it fit its content
   * again. Heights are rounded and clamped to 12–2000px. Undoable; fires
   * `row-resize`.
   *
   * @param row - 0-based row index
   */
  setRowHeight(row: number, height: number | null): boolean {
    return this.setRowHeights({ [row]: height });
  }

  /**
   * Set several row heights at once (one undo step), keyed by 0-based row
   * index. Throws a RangeError for a row outside the grid or a height that
   * isn't a positive number or null.
   *
   * @returns Whether anything changed
   */
  setRowHeights(heights: Record<number, number | null>): boolean {
    return this._lines.setRowHeights(heights);
  }

  /**
   * Take the heights set by hand away from rows, so that they fit their
   * content again: `count` rows from `index`, or all of the sheet. Undoable;
   * fires `row-resize`.
   *
   * @returns Whether anything changed
   */
  fitRowsToContent(index?: number, count = 1): boolean {
    return this._lines.fitRows(index ?? 0, index === undefined ? this.rows : count);
  }

  /** The size in px of rows and columns without one of their own. */
  getDefaultSizes(): { rowHeight: number; colWidth: number } {
    const { height, width } = this._lineSize;
    return { rowHeight: height, colWidth: width };
  }

  /**
   * Set the size of the rows or columns of the sheet that have none of their
   * own, in px; `null` for that of the style sheet (`--ls-cell-height`,
   * `--ls-cell-width`). Undoable; fires `row-resize` or `column-resize`.
   *
   * @returns Whether anything changed
   */
  setDefaultSizes(sizes: { rowHeight?: number | null; colWidth?: number | null }): boolean {
    return this._lines.setDefaultSizes(sizes);
  }

  /**
   * Hide rows, beside those a filter hides. Undoable; fires
   * `visibility-change`.
   *
   * @param index - 0-based index of the first one
   * @returns Whether anything changed; false too when no row would be left to see
   */
  hideRows(index: number, count = 1): boolean {
    return this._lines.changeHidden('hideRows', 'row', 'hide', index, count);
  }

  /** Show rows that were hidden by hand: `count` rows from `index`, or all of the sheet. */
  unhideRows(index?: number, count = 1): boolean {
    return this._lines.changeHidden('unhideRows', 'row', 'unhide', index ?? 0, index === undefined ? this.rows : count);
  }

  /** Hide columns. As `hideRows()`. */
  hideColumns(index: number, count = 1): boolean {
    return this._lines.changeHidden('hideColumns', 'col', 'hide', index, count);
  }

  /** Show columns that were hidden: `count` columns from `index`, or all of the sheet. */
  unhideColumns(index?: number, count = 1): boolean {
    return this._lines.changeHidden('unhideColumns', 'col', 'unhide', index ?? 0, index === undefined ? this.cols : count);
  }

  /** Hide the selected rows as the user does (Ctrl+9): checked, announced, and `before-visibility-change` can refuse. */
  hideSelectedRows(): boolean {
    return this._lines.hideSelected('row');
  }

  /** Show the hidden rows among the selected ones, or right beside them, as the user does (Ctrl+Shift+9). */
  unhideSelectedRows(): boolean {
    return this._lines.unhideSelected('row');
  }

  /** Hide the selected columns as the user does from the menu. */
  hideSelectedColumns(): boolean {
    return this._lines.hideSelected('col');
  }

  /** Show the hidden columns among the selected ones, or right beside them, as the user does. */
  unhideSelectedColumns(): boolean {
    return this._lines.unhideSelected('col');
  }

  /** Open the dialog for the height of the selected rows (`'row'`) or the width of the selected columns (`'col'`). */
  openSizeDialog(axis: Axis): Promise<boolean> {
    return this._lines.openDialog(axis);
  }

  /** Whether a column is hidden. */
  isColumnHidden(col: number): boolean {
    return this._colAxis.isHidden(col);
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
   * Values are compared as displayed, number formats included. With no
   * `columns`, adds filter buttons without hiding rows. Rows don't re-filter
   * as cells are edited: call `reapplyFilter()`.
   *
   * A sheet can have a filter on each of its tables and one on a plain
   * range. On exactly the header and data of a table, this sets the table's;
   * elsewhere it replaces the one on a plain range.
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
      checkFilterValues(criteria.get(column.col)!, 'setFilter');
    }
    this._syncPendingData();
    this._filterCommands.set(this._filterCommands.on(normalized, criteria));
  }

  /**
   * Set (or, with `null`, clear) one column's criteria in a filter and
   * re-filter the rows. See `setFilter()`. Throws if there is no filter or
   * `col` is outside its range.
   *
   * @param col - 0-based column inside the filter range
   * @param values - Displayed values to keep (`''` keeps blanks), or null for all
   * @param target - Which filter, on a sheet with several (`{ table: 'Sales' }`)
   */
  setColumnFilter(col: number, values: string[] | null, target?: FilterTarget): void {
    const filter = this._filterCommands.require('setColumnFilter', target);
    if (!filter) throw new RangeError('setColumnFilter: there is no filter; call setFilter() first');
    if (!Number.isInteger(col) || col < filter.range.start.col || col > filter.range.end.col) {
      throw new RangeError(`setColumnFilter: column ${col} is outside the filter range`);
    }
    const criteria = new Map(filter.criteria);
    if (values === null) criteria.delete(col);
    else criteria.set(col, new Set(Array.from(values, String)));
    checkFilterValues(criteria.get(col), 'setColumnFilter');
    this._syncPendingData();
    this._filterCommands.setCriteria(filter, criteria);
  }

  /**
   * Re-filter the rows with the current criteria (after cells were edited). Undoable.
   *
   * @param target - Which filter, on a sheet with several
   */
  reapplyFilter(target?: FilterTarget): void {
    const filter = this._filterCommands.require('reapplyFilter', target);
    if (!filter) return;
    this._syncPendingData();
    this._filterCommands.setCriteria(filter, filter.criteria);
  }

  /**
   * Remove a filter, showing every row it hides. Undoable; fires `filter-change`.
   *
   * @param target - Which filter, on a sheet with several
   */
  removeFilter(target?: FilterTarget): void {
    this._filterCommands.remove(this._filterCommands.require('removeFilter', target));
  }

  /**
   * The current filter, or null. On a sheet with several, the one the active
   * cell is in, or null when it is in none; `getFilters()` lists them all.
   *
   * @param target - Which filter (`{ table: 'Sales' }`)
   */
  getFilter(target?: FilterTarget): FilterInfo | null {
    const filter = this._filterCommands.find('getFilter', target);
    return filter ? filterInfo(filter) : null;
  }

  /** Every filter of the sheet shown: the one on a plain range first, then those of tables. */
  getFilters(): FilterInfo[] {
    return this._activeState.filters.map(filterInfo);
  }

  /**
   * Whether a row is hidden, by a filter or by hand.
   *
   * @param row - 0-based row index
   */
  isRowHidden(row: number): boolean {
    return this._isRowHidden(row);
  }

  /**
   * Reapply the filters as a user action, as Ctrl+Alt+L does, to back a
   * button: unlike `reapplyFilter()` it takes in rows added under the table,
   * fires the cancelable `before-filter`, and announces how many rows are
   * shown. Allowed in read-only mode.
   *
   * @param target - Only one of them, on a sheet with several
   */
  reapplyFilterAsUser(target?: FilterTarget): void {
    if (this._readyForCommand()) this._filterCommands.reapply(target);
  }

  /**
   * Add or remove a filter as the user would with Ctrl+Shift+L: removes the
   * filter if there is one, otherwise filters the selection, or the block of
   * data around the active cell when a single cell is selected, using its
   * first row as the header. In a table it is the table's own filter that is
   * added or removed. Allowed in read-only mode, fires the cancelable
   * `before-filter`, and announces the outcome. Use this to back a "Filter" button.
   *
   * @param target - Only this table's filter (`{ table: 'Sales' }`)
   * @returns Whether the filter was added or removed
   */
  toggleFilter(target?: FilterTarget): boolean {
    return !this._pasteInProgress && this._readyForCommand() && this._filterCommands.toggle(target);
  }

  /**
   * Open the filter menu of a column (default: the active cell's), as
   * Alt+Down on a filter header cell does, moving the active cell to that
   * header and focusing the menu's search box.
   *
   * @param col - 0-based column inside the filter range
   * @param target - Which filter, on a sheet with several
   * @returns Whether the menu opened (false without a filter or outside its columns)
   */
  async openFilterMenu(col?: number, target?: FilterTarget): Promise<boolean> {
    const filter = this._filterCommands.find('openFilterMenu', target);
    if (!filter) {
      if (this._activeState.filters.length > 1) this._modeAnnouncement = this._t('whichFilter');
      return false;
    }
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
    await this._filterMenu.open(filter, c);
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
    checkSheet(options, { rows: this.rows, cols: this.cols }, this._sheets.map((state) => state.uid), 'addSheet');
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
    this._refuseUnstorable({ type: 'renameSheet', sheet: state.uid, name: newName }, 'programmatic', 'renameSheet');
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
    checkCells(data, 'setSheetData', state.local);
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
   * false), comment (with `allowComments`), freeze panes and resize columns. Not undoable: the sheet's undo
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
        : {
            ...(protection.allowFilter === undefined ? {} : { allowFilter: protection.allowFilter !== false }),
            ...(protection.allowComments ? { allowComments: true } : {}),
          };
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
    this.flush();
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
    for (const [{ local }, data] of targets) checkCells(data, 'setSheetsData', local);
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
   * Finish a large paste, fill or clear that is being applied over several
   * frames now, so that its events fire before this returns. A clipboard
   * that is still being read is not waited for (`settle()` does). For what
   * must come after it: `CollabSession` calls this before it applies what
   * the server says.
   */
  flush(): void {
    this._progressive?.finish();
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
   * dialog that is open is cancelled (but see `preserveEdit`). Formulas are computed once, filters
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
    const typing = this._openText();
    const typedOn = options.preserveView && options.preserveEdit && typing && wb.sheets.find((s) => s.id === typing.sheet);
    const typed = typedOn && parseKey(typing.key).row < typedOn.rows && parseKey(typing.key).col < typedOn.cols ? typing : null;
    let lost = '';
    // With nothing typed nothing is lost: whoever is in the formula bar stays there
    if (typing && !typed && !typing.untouched) this._loseEdit((lost = this._cancelled(typing.key, this._tc('workbookReloaded'))));
    if (options.preserveView && this._dialogs.isOpen) lost = this._dialogs.lose(this._tc('workbookReloaded'));
    this._dialogs.closeAll({ focus: 'held' });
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
      Object.assign(state, storedLines(sheet));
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
      this._formulaEngine.setMerges(s.objects.merges, s.name);
      setPivotFormats(this._formulaEngine, s.objects.pivots, s.name, []);
    }

    const active = (options.preserveView && states.find((s) => s.uid === shownUid)) || states[0];
    this._sheets = states;
    this._activeSheetId = active.id;
    this._dialogs.fit((id) => states.find((s) => s.uid === id), () => this._tc('workbookReloaded'));
    this._workbookMeta = wb.meta;
    this.structureProtected = wb.protection?.structure === true;
    const kept = new Set(states.map((s) => s.id));
    this._undoStack = options.preserveHistory ? this._undoStack.filter((b) => b.sheetId === undefined || kept.has(b.sheetId)) : [];
    this._redoStack = options.preserveHistory ? this._redoStack.filter((b) => b.sheetId === undefined || kept.has(b.sheetId)) : [];
    // A proposal made on the workbook that was replaced no longer fits it
    if (this._proposal || this._intents.length > 0) {
      const discarded = this._notMade(this._proposal?.intent ?? this._intents[0], 'proposalDiscarded');
      this._proposal = null;
      this._intents = [];
      lost = lost ? `${lost}. ${discarded}` : discarded;
      this._modeAnnouncement = this._lostEdit.said(lost);
    }
    // What else a session says is lost with it is said with it
    this._lostOnLoad = lost;
    void this.updateComplete.then(() => (this._lostOnLoad = ''));
    this._loadSheet(active);
    this._lastSyncedDataRef = this.data;
    this._bumpGeneration();
    this._mutationCount++;
    this._recalcAll(() => {
      // Evaluate all saved filters against the same snapshot of formatted values.
      const filtered: string[] = [];
      wb.sheets.forEach((sheet, i) => {
        const state = states[i];
        state.filters = sheetFilters(sheet).map(({ table, range, columns }): FilterState => {
          const criteria = asCriteria(columns);
          return { table, range, criteria, hidden: filteredRows(state.data, state.rows, range, criteria) };
        });
        if (hiddenByFilters(state.filters)) filtered.push(state.name);
      });
      this._filterRevision++;
      this._leaveHidden();
      this._summaryCache = null;
      return filtered;
    });

    const bar = this._formulaBar;
    if (typed && !typed.untouched && !this._isEditing) bar?.keepDraft(typed.text, this.updateComplete);
    else bar?.resetDraft();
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
      if (this._activeSheetId === active.id) this._place.to(active.scrollTop, active.scrollLeft);
    });
    return true;
  }

  /** The defined names as the workbook stores them: sheets by id. */
  private _workbookNames(): WorkbookName[] {
    return serializeWorkbookNames(this._sheets, this.getNames());
  }

  /** A sheet as `getWorkbook()` stores it (call `_stashSheet()` for the shown sheet first). */
  private _workbookSheet(state: SheetState, omitCells: boolean): WorkbookSheet {
    return serializeWorkbookSheet(state, omitCells);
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
    const { data: next, changedKeys } = incomingCells(state.data, data);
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
    checkMeta(meta, 'setSheetMeta', true);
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
    // Shared cells are stored
    checkCells(this._sheetCells(state), 'setSheetLocal', local);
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
    const rows = this._rowPane;
    const cols = this._colPane;
    const { first: startRow, last: endRow } = linesInView(
      rows,
      rows.view ? Math.max(rows.header, rows.view - rows.header) : rows.initial
    );
    const startCol = cols.axis.at(cols.scroll);
    const endCol = cols.axis.at(cols.scroll + Math.max(0, (cols.view || cols.initial) - 1));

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
    this.flush();
    this._proposal = null;
    const { intent } = proposal;
    // What the server did, and not what would be sent now: only what was written here since comes after it
    const ops = withoutNewer(proposal.ops, proposal.newer, this._view, this._sheetNames);
    const { batch, step } = intent.kind === 'history' ? intent : intent.kind === 'command' ? { batch: intent.run.batch, step: intent.run.source } : { batch: undefined, step: '' };
    let done: (() => void) | void;
    this._make(
      intent,
      () => {
        this._prepareProposal(intent);
        const apply = () => (done = this._applyProposal(intent, ops));
        if (intent.kind === 'history') apply();
        else this._keepingCut(ops, apply);
      },
      () => batch && { sheet: batch.sheetId, at: step === 'undo' ? batch.selectionBefore : batch.selectionAfter },
      { confirms: intent.n, done: () => done?.() }
    );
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
    this.flush();
    const reason = options.reason ?? 'denied';
    const ids = Array.isArray(id) ? id : [id];
    const proposal = this._proposal;
    if (proposal && ids.includes(proposal.id)) {
      this._proposal = null;
      if (reason === 'stale') this._emitProposal(proposal.intent);
      else this._notMade(proposal.intent, reason === 'gave-up' ? 'proposalGivenUp' : 'proposalDenied');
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
    if (notice !== 'dropped' || count <= 0) return;
    const dropped = this._tc('changesDropped', { count });
    this._modeAnnouncement = this._lostEdit.said(this._lostOnLoad ? `${dropped}. ${this._lostOnLoad}` : dropped);
  }

  /** Propose a sequenced user action, or queue it behind the proposal waiting. */
  private _propose(intent: Intent): boolean {
    // What is asked for again keeps its place and its cells
    const by = this._proposal ? null : this._asking;
    intent.n ??= by?.n ?? ++this._recorded;
    intent.cells ??= by?.cells ?? this._chosenCells();
    if (this._proposal) {
      this._intents.push(intent);
      return true;
    }
    return this._emitProposal(intent);
  }

  /** Emit an intent as a proposal (`applied: false`), made on the workbook as it is now. False when it no longer fits. */
  private _emitProposal(intent: Intent): boolean {
    if (intent.kind === 'step') return this._stepInTurn(intent);
    if (intent.kind === 'again') return this._askAgain(intent);
    const ops = this._proposalOps(intent);
    if (!ops) {
      if (intent.kind !== 'command' || !intent.run.command.automatic) this._notMade(intent, 'proposalDiscarded');
      return false;
    }
    const id = `${this._clientId}:${++this._transactionCount}`;
    this._proposal = { id, intent, ops: jsonClone(ops), newer: [] };
    const transaction: Transaction = {
      id,
      ops,
      sequenced: true,
      source: intent.kind === 'history' ? intent.step : intent.kind === 'command' ? intent.run.source : 'user',
      applied: !this.collaborative,
    };
    this.dispatchEvent(new CustomEvent<OperationDetail>('operation', { detail: { transaction }, bubbles: true, composed: true }));
    if (transaction.applied) this.confirmTransaction(id);
    return true;
  }

  /** Say that an action was not made, and with it what was asked for after it that was meant for what it would have left. */
  private _notMade(intent: Intent, why: 'proposalDiscarded' | 'proposalDenied' | 'proposalGivenUp' | 'proposalCellsGone', reason = ''): string {
    const message = this._tc(why, { action: this._tc(intentAction(intent)), reason });
    const left = stillMeant(this._intents, intent);
    const dropped = this._intents.filter((i) => !left.includes(i));
    this._modeAnnouncement = dropped.length === 0 ? message : this._tc(dropped.every((i) => i.kind === 'step') ? 'stepsDropped' : 'actionsDropped', { message });
    this._intents = left;
    return this._modeAnnouncement;
  }

  /** The action whose turn it is while it is asked for again */
  private _asking: Intent | null = null;
  /** What was selected for the last action that waits */
  private _chosen: Chosen | null = null;

  /** What is selected, in common with the action that waits last when nothing was selected since that was asked for. */
  private _chosenCells(at?: SelectionRange): Chosen {
    const cells: Cells = at ? { range: at, active: at.start } : { range: this._selection.range, active: this._selection.activeCell };
    const sheet = this._activeState.uid;
    const { times } = this._selection;
    if (!at && this._chosen && waitingIntents(this._proposal, this._intents).some((i) => i.cells === this._chosen) && this._chosen.are(cells, sheet, times)) return this._chosen;
    const chosen = new Chosen(cells, { rows: this.rows, cols: this.cols }, (range) => this._dialogs.hold(range, { sorted: !at, returns: true }, sheet), times);
    if (!at) this._chosen = chosen;
    return chosen;
  }

  /** A row or column change or a sort that is asked for while another change waits: it is asked for again when its turn comes. `at`: the cells it is for, if not those selected. */
  private _later(later: Later, at?: SelectionRange): boolean {
    this._modeAnnouncement = this._tc('stepWaits', { action: this._tc(later.action) });
    return this._propose({ kind: 'again', ...later, cells: this._chosenCells(at) });
  }

  /** Its turn has come: the action is made on its cells, where they are now, unless they are gone. */
  private _askAgain(intent: Extract<Intent, { kind: 'again' }>): boolean {
    const cells = intent.cells!;
    const state = this._sheets.find((s) => s.uid === cells.sheet);
    const { times } = this._selection;
    const gone = cells.gone || (intent.action === 'actionSort' ? cells.columnGone : '');
    const isMeant = state && !gone && !(intent.deletes && cells.unseen);
    // The user can be typing on another sheet by now
    if (!isMeant || !(this._isShown(state) || (!this._openText() && !this._dialogs.isOpen && this._activateSheet(state, 'user')))) {
      this._notMade(intent, gone ? 'proposalCellsGone' : 'proposalDiscarded', gone);
      return false;
    }
    this._asking = intent;
    const late = this._late;
    this._late = true;
    try {
      return intent.run(cells.in(this));
    } finally {
      this._asking = null;
      this._late = late;
      // Its sheet can have been shown for it: nobody selected anything
      this._selection.times = times;
    }
  }

  /** An undo or redo whose turn has come: made as what the server said is, since the user may be doing something else by now. */
  private _stepInTurn(intent: Extract<Intent, { kind: 'step' }>): boolean {
    const batch = this._nextStep(intent.step, intent.n);
    let made = false;
    this._asking = intent;
    this._make(
      intent,
      () => (made = this._step(intent.step, intent.n)),
      () => (made && !this._proposal && batch ? { sheet: batch.sheetId, at: intent.step === 'undo' ? batch.selectionBefore : batch.selectionAfter } : undefined),
      { sends: true }
    );
    this._asking = null;
    return made;
  }

  /**
   * Make what waited. Other actions that wait for the same selection are for
   * what is selected after it: `selects()`, or the same place.
   */
  private _make(intent: Intent, work: () => void, selects: () => { sheet?: number; at: SelectionSnapshot } | undefined, options: ServedOptions): void {
    const cells = intent.cells!;
    const find = () => this._sheets.find((s) => s.uid === cells.sheet);
    const before = find();
    const was = before && cells.in(this._sheetSize(before));
    // The selection stays with its cells when it is another by now: it was not made for this change
    const { range, activeCell: active, times } = this._selection;
    const follows = this._applyServed(work, { ...options, own: true, follow: !cells.are({ range, active }, this._activeState.uid, times) });
    const state = find();
    if (!was || !state) return;
    const to = selects();
    if (!follows && this._isShown(state)) {
      cells.moveTo({ range: this._selection.range, active: this._selection.activeCell });
      cells.times = this._selection.times;
    } else cells.moveTo(to?.sheet === state.id ? { range: rangeBetween(to.at.anchor, to.at.head), active: to.at.active ?? to.at.head } : was);
  }

  /** The next queued sequenced action, once nothing waits. */
  private _nextProposal(): void {
    while (!this._proposal && this._intents.length > 0) this._emitProposal(this._intents.shift()!);
  }

  /** What a proposal sends: its operations on the workbook as it is now, or null when it no longer fits. */
  private _proposalOps(intent: Intent): Operation[] | null {
    return intentOperations(intent, {
      sheets: this._sheets,
      size: (state) => this._sheetSize(state),
      // Only on the sheet shown, whose filter is known
      order: (state, { range, keys, hasHeader }) => {
        if (!this._isShown(state)) return null;
        const targets = this._rowAxis.visibleBetween(range.start.row + (hasHeader ? 1 : 0), range.end.row);
        return { targets, order: this._computeSortOrder(targets, keys) };
      },
      step: (batch, step) => this._structuralStep(batch, step).ops,
      plan: (run) => this._planCommand(run),
      isName: (name) => this._formulaEngine.getNames().some((n) => foldCase(n.name) === foldCase(name)),
    });
  }

  /** Before a confirmed proposal is applied: show its sheet, unless the user is typing or in a dialog on another by now. Who left the sheet after a row, column or sort stays where they went: the next key is for the cell they see. */
  private _prepareProposal(intent: Intent): void {
    if (intent.kind === 'structure' || intent.kind === 'sort') return;
    const state = this._sheets.find((s) => (intent.kind === 'command' ? s.uid === intent.run.command.sheet : s.id === (intent.kind === 'history' ? intent.batch.sheetId : 'sheet' in intent ? intent.sheet : null)));
    if (state && !this._isShown(state) && !this._served?.typing && !this._dialogs.isOpen) this._activateSheet(state, 'user');
  }

  /** Make a confirmed proposal's change, as the user's (see `confirmTransaction()`), from what was sent. Returns what follows once it is made. */
  private _applyProposal(intent: Intent, ops: Operation[]): (() => void) | void {
    switch (intent.kind) {
      case 'structure': {
        const state = this._sheets.find((s) => s.id === intent.sheet);
        if (!state) return;
        const { axis, kind, index, count } = ops[0] as StructureOperation;
        const change: StructureChange = { axis, kind, index, count };
        const batch = this._structureBatch(change, state, this._selectionFor(intent, state));
        batch.sheetId = state.id;
        this._commitInTurn(batch, state);
        return () => this._afterStructure(change, intent.done, state);
      }
      case 'sort': {
        const state = this._sheets.find((s) => s.id === intent.sheet);
        if (!state) return;
        const { targets, order, ...spec } = ops[0] as SortOperation;
        const selection = this._selectionFor(intent, state);
        const batch: CommandBatch = {
          sheetId: state.id,
          deltas: [],
          selectionBefore: selection,
          selectionAfter: selection,
          operation: 'sort',
          sort: {
            detail: { range: { start: { ...spec.range.start }, end: { ...spec.range.end } }, keys: spec.keys.map((k) => ({ ...k })), hasHeader: spec.hasHeader },
            cells: sortCells(order, targets, spec.range.start.col, spec.range.end.col, this._sheetCells(state)),
            targets: [...targets],
            order: [...order],
          },
        };
        this._commitInTurn(batch, state);
        return () => void (this._modeAnnouncement = sortText(intent.spec, 0, (key, params) => this._t(key, params)));
      }
      case 'history': {
        const { batch, step } = intent;
        if (!this._sheets.some((s) => s.id === batch.sheetId)) return;
        this._applyStructuralStep(batch, step, ops);
        return;
      }
      case 'sheet': {
        // Code can have taken the name at once meanwhile: the session reloads after that
        if (!this._proposalOps(intent)) return;
        const op = intent.op;
        const state = this._sheets.find((s) => s.uid === op.sheet);
        switch (op.type) {
          case 'addSheet':
            this._addSheet(op.name, { id: op.sheet, index: op.index, rows: op.rows, cols: op.cols, activate: !this._served?.typing && !this._dialogs.isOpen }, 'user');
            return () => {
              this._modeAnnouncement = this._t('sheetAdded', { name: op.name });
              intent.done?.();
            };
          case 'removeSheet':
            return state && this._removeSheet(state, 'user') ? () => void (this._modeAnnouncement = this._t('sheetDeleted', { name: state.name })) : undefined;
          case 'renameSheet': {
            const previous = state!.name;
            this._renameSheet(state!, op.name, 'user');
            return () => void (this._modeAnnouncement = this._t('sheetRenamed', { previous, name: op.name }));
          }
          case 'moveSheet':
            if (state) this._moveSheet(state, op.index, 'user');
        }
        return;
      }
      case 'names': {
        const ctx: RemoteContext = { source: 'user', skip: () => {} };
        for (const op of ops) {
          if (op.type === 'setName' || op.type === 'removeName' || op.type === 'renameName') this._applyRemoteName(op, ctx);
        }
        return;
      }
      case 'command':
        return this._applyCommand(intent.run, ops, false);
    }
  }

  /** What was selected on a sheet when an action was asked for: undo selects it again. */
  private _selectionFor({ cells }: Intent, state: SheetState): SelectionSnapshot {
    if (!cells || cells.times === this._selection.times || cells.sheet !== state.uid) return this._sheetSelection(state);
    const { range, active } = cells.in(this._sheetSize(state));
    return { anchor: range.start, head: range.end, active };
  }

  /** A row/column change or a sort was made on a sheet: what waits follows it. */
  private _followWaiting(state: SheetState, over: { change: StructureChange } | { sort: SortOperation }): void {
    const waiting = waitingIntents(this._proposal, this._intents);
    for (const intent of waiting) {
      moveIntent(intent, state, over, this._sheetNames);
      if ('change' in over && this._served && !this._served.own && intent.cells?.sheet === state.uid) intent.cells.inserted(over.change);
    }
  }

  /** Give a recorded batch the id of the transaction emitted for it since `count`, so a refusal can find it. */
  private _tagBatch(batch: CommandBatch | undefined, count: number): void {
    if (batch && this._transactionCount > count) batch.txId = `${this._clientId}:${count + 1}`;
  }

  private _applyRemoteNow(tx: Transaction, options: ApplyRemoteOptions, quiet = false): void {
    const { author } = options;
    const ctx: RemoteContext = { source: 'remote', author, skip: (op, reason) => options.onSkip?.(op, reason), quiet };
    this._applyServed(() => this._keepingCut(tx.ops, () => this._applyOps(tx.ops, ctx)), { author });
    this.requestUpdate();
  }

  /** While what follows a change that waited for the server is done */
  private _late = false;

  /**
   * Make a change that comes from outside: a co-editor's, or (`own`) one of
   * the user's that waited for the server. It can come at any moment, so it
   * ends nothing the user is doing: what is being typed goes on and follows
   * its cell, and the focus stays where it is. Listeners hear of it when all
   * of it is made: what they change is a change of its own, made after it.
   *
   * @returns Whether the selection stayed with its cells
   */
  private _applyServed(work: () => void, { own = false, follow = !own, author, sends = false, confirms, done }: ServedOptions): boolean {
    this._syncPendingData();
    const focused = this.shadowRoot?.activeElement;
    const hadFocus = this._gridHasFocus() || (own && !focused && !this._focusedOutside());
    const at = this._selectionAt();
    const { times } = this._selection;
    const typing = this._openText();
    const served: Served = (this._served = { typing, own, follow: follow || typing !== null || this._dialogs.isOpen, author, sends, confirms, ended: '' });
    const outer = this._heldEvents;
    const events: Event[] = (this._heldEvents = outer ?? []);
    try {
      work();
      if (typing) this._putOpenText(typing, served);
    } finally {
      this._heldEvents = outer;
      this._served = null;
    }
    const now = this._selectionAt();
    // Nobody selected anything
    this._selection.times = times;
    // What went out first, before a listener of the others changes something
    events.sort((a, b) => Number(b.type === 'operation') - Number(a.type === 'operation'));
    if (!outer) for (const event of events) this.dispatchEvent(event);
    this._late = true;
    try {
      done?.();
    } finally {
      this._late = false;
    }
    if (served.ended) this._modeAnnouncement = served.ended;
    // The active cell moved with its content: so does the focus, if the grid had it
    if (hadFocus && (own || (at !== now && parseInt(at) === parseInt(now)))) {
      void this.updateComplete.then(() => {
        const active = this.shadowRoot?.activeElement;
        if (!this._isEditing && (!active || this._gridHasFocus()) && !this._focusedOutside()) this._focusActiveCell();
      });
    }
    return served.follow;
  }

  /** Make a change that is not the user's: cut cells it doesn't touch are still moved by the next paste. */
  private _keepingCut(ops: readonly Operation[], work: () => void): void {
    const shown = this._activeSheetId;
    const follow = this._copied.follow(ops, this._mutationCount, this._pendingCut, this._sheetNames);
    work();
    if (shown === this._activeSheetId) follow(this._mutationCount);
  }

  /** The sheet shown and what is selected on it, to tell whether that changed. */
  private _selectionAt(): string {
    return `${this._activeSheetId}:${JSON.stringify(this._snapshotSelection())}`;
  }

  private get _formulaBar(): Y11nFormulaBar | null | undefined {
    return this.shadowRoot?.querySelector<Y11nFormulaBar>('y11n-formula-bar');
  }

  /** What the user is typing for a cell, in the editor or in the formula bar. */
  private _openText(): OpenText | null {
    if (!this._isEditing || !this._editingCellKey) {
      const bar = this._formulaBar;
      const text = bar?.draft ?? null;
      // With the caret in the formula of a cell, its row is as much what the user is at as with a text
      if (text === null && !bar?.editing) return null;
      return { sheet: this._activeState.uid, key: this._getActiveCellKey(), text: text ?? '', marks: [], untouched: text === null };
    }
    const { selectionStart, selectionEnd } = this._editor;
    const sheet = (this._sheets.find((s) => s.id === this._editSheetId) ?? this._activeState).uid;
    return { sheet, key: this._editingCellKey, text: this._editValue, marks: [this._refInsertStart, this._refInsertEnd, selectionStart, selectionEnd] };
  }

  /** What is being typed follows a row or column change, a sort or a sheet's new name that comes from outside. */
  private _moveOpenText(over: StructureOperation | SortOperation | RenameSheetOperation): void {
    const served = this._served;
    if (!served?.typing) return;
    const { key } = served.typing;
    served.typing = moveOpenText(served.typing, over, this._sheetNames, this._loc);
    if (over.type !== 'structure') return;
    if (!served.typing) {
      this._loseEdit(this._cancelled(key, this._happened(over)));
    } else if (over.sheet === this._activeState.uid) {
      // A reference being picked: so does the cell picked last
      const move = (p: number) => shiftIndex(p, over) ?? over.index;
      if (over.axis === 'row') this._refCursorRow = Math.min(move(this._refCursorRow), this.rows - 1);
      else this._refCursorCol = Math.min(move(this._refCursorCol), this.cols - 1);
    }
  }

  /** After a change from outside: what was being typed goes on where its cell is now, or ends with it. */
  private _putOpenText(was: OpenText, { typing }: Served): void {
    if (!typing || was.untouched) return;
    if (typing.key === was.key && typing.text === was.text) {
      if (!this._isEditing) this._formulaBar?.keepDraft(was.text, this.updateComplete);
      return;
    }
    this._endRefPick?.();
    const asked = this._validation.asking;
    this._validation.stopAsking();
    if (asked && !this._isEditing) void this.updateComplete.then(() => this._formulaBar?.focusFormula());
    if (this._isEditing) {
      const [start, end, from, to] = typing.marks;
      this._editingCellKey = typing.key;
      this._editValue = typing.text;
      this._refInsertStart = start;
      this._refInsertEnd = end;
      void this.updateComplete.then(() => this._isEditing && this._editor.setSelectionRange(from, to));
    } else {
      this._formulaBar?.keepDraft(typing.text, this.updateComplete);
    }
    const cell = parseKey(typing.key);
    const state = this._sheets.find((s) => s.uid === typing.sheet)!;
    if (!this._isShown(state)) state.selection = { anchor: cell, head: cell, active: null };
    else if (this._getActiveCellKey() !== typing.key) {
      this._selection.setSelection(cell, cell, null);
      this._leaveHidden();
      this._dispatchSelectionChange();
      this._ensureCellVisible(cell.row, cell.col);
    }
  }

  /** Remote transactions that waited for a progressive paste to end. */
  private _flushRemoteQueue(): void {
    while (this._remoteQueue.length > 0 && !this._pasteInProgress) {
      const { tx, options } = this._remoteQueue.shift()!;
      this._applyRemoteNow(tx, options);
    }
  }

  private _applyOps(ops: readonly Operation[], ctx: RemoteContext): void {
    eachRun(ops, (op) => this._applyRemoteOp(op, ctx), (run) => this._applyObjectRun(run, ctx));
  }

  /** One remote operation, as `applyOperations()` applies it (see `applyRemote()`). */
  private _applyRemoteOp(op: Exclude<Operation, ObjectOperation>, ctx: RemoteContext): void {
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
      case 'setRowHeights':
      case 'setHidden':
      case 'setDefaultSizes':
        this._setSheetLines(state, writtenLines(state, op, this._sheetSize(state), ctx.skip), ctx.source);
        return;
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
        const message = remoteStructureText(change, size, this._who(ctx.author), (key, params) => this._tc(key, params));
        const scroll = shown ? this._scrollAnchor() : null;
        this._mutationCount++;
        // Coordinates on this sheet went stale: a paste waiting for the clipboard is dropped
        this._bumpGeneration(state.id);
        const rulesBefore = this._sheetRules(state);
        const { tables } = state.objects;
        this._applyStructureBatch(this._structureBatch(change, state, selection), 'after', 'remote', state);
        // The user's own history on the sheet follows the cells (or goes, where it cannot)
        this._transformHistory(state, { change }, rulesBefore, tables);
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
          cells: sortCells(op.order, op.targets, range.start.col, range.end.col, this._sheetCells(state)),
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
      if (write.format !== undefined || write.borders !== undefined) {
        this._applyCellFormat(write.key, writtenFormat(this._sheetCells(state).get(write.key)?.format, write), state);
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
        followRename(this._intents, op);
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

  /** A change that took cells away, in words, with who made it. */
  private _happened(change: PlaceChange): string {
    const by = this._served && !this._served.own ? this._who(this._served.author) : null;
    if (change.type === 'structure') {
      return by === null ? structureText(change, (id, params) => this._t(id, params)) : remoteStructureText(change, 0, by, (id, params) => this._tc(id, params));
    }
    if (change.type === 'sort') return by === null ? this._tc('rowsSorted') : this._tc('sorted', { who: by, range: rangeToA1(change.range) });
    const name = this._sheets.find((s) => s.uid === change.sheet)?.name ?? '';
    return by === null ? this._t('sheetDeleted', { name }) : this._tc('sheetDeleted', { who: by, sheet: name });
  }

  /** Why an edit ended that the user didn't end. */
  private _cancelled(key: string, reason: string): string {
    return this._tc('editCancelled', { ref: coordToRef(parseKey(key)), reason });
  }

  /**
   * End an edit, in the editor or the formula bar, for a reason that is not
   * the user's, and say so. The focus goes to the active cell, where what is
   * still typed for the text goes nowhere (`LostEdit`).
   */
  private _loseEdit(message: string): void {
    this._endRefPick?.();
    const { asking } = this._validation;
    this._validation.stopAsking();
    const bar = this._formulaBar;
    // The editor is beside the grid, not in it
    if (this._gridHasFocus() || bar?.editing || this.shadowRoot?.activeElement?.id === 'editor' || asking) {
      this._lostEdit.begin();
      void this.updateComplete.then(() => this._focusedOutside() || this._focusActiveCell());
    }
    this._refMode = false;
    this._isEditing = false;
    this._editingCellKey = null;
    this._editListMode = false;
    this._validationMessage = '';
    bar?.resetDraft();
    this._modeAnnouncement = this._lostEdit.said(message);
    if (this._served) Object.assign(this._served, { typing: null, ended: this._modeAnnouncement });
  }

  /** What is typed after an edit was lost. */
  private readonly _lostEdit = new LostEdit(
    (message) => this._tc('keysIgnored', { message }),
    () => this._sayAgain(this._modeAnnouncement),
    () => this.requestUpdate()
  );
  private _lostOnLoad = '';

  /** Who a remote change is attributed to in announcements. */
  private _who(author: string | undefined): string {
    return author || this._tc('someone');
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
    const { top, left } = this._place.position;
    const row = this._rowAxis.at(top);
    const col = this._colAxis.at(left);
    return { row, col, dy: top - this._rowAxis.start(row), dx: left - this._colAxis.start(col) };
  }

  /** After a remote row/column change: scroll so the content that was at the top left stays there. */
  private _followScroll(anchor: { row: number; col: number; dy: number; dx: number }, change: StructureChange): void {
    const move = (p: number, size: number) => Math.max(0, Math.min(shiftIndex(p, change) ?? change.index, size - 1));
    this.updateComplete.then(() => {
      const now = this._place.position;
      // Once the rows that moved are fitted again
      const top = change.axis === 'row' ? this._rowAxis.start(move(anchor.row, this.rows)) + anchor.dy : now.top;
      const left = change.axis === 'col' ? this._colAxis.start(move(anchor.col, this.cols)) + anchor.dx : now.left;
      if (Math.abs(now.top - top) >= 1 || Math.abs(now.left - left) >= 1) this._place.to(top, left);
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

  // ─── Slicers API ────────────────────────────────────

  /**
   * Add a slicer: buttons with the values of a column that filter a table, or
   * a pivot table, on any sheet. One undo step.
   *
   * @returns The slicer's id
   * @throws {RangeError} If there is no such table, pivot table or column, or an option is not valid
   */
  addSlicer(options: AddSlicerOptions): string {
    this._syncPendingData();
    return this._slicers.add(this._viewOf(options.sheet, 'addSlicer'), options);
  }

  /** The slicers of a sheet (default: the one shown). */
  getSlicers(sheet?: string): SheetSlicer[] {
    this._syncPendingData();
    return this._slicers.list(this._viewOf(sheet, 'getSlicers'));
  }

  /**
   * Change how a slicer looks or where it is. One undo step.
   *
   * @returns Whether there is such a slicer
   * @throws {RangeError} If a change is not valid
   */
  updateSlicer(id: string, changes: SlicerChanges): boolean {
    this._syncPendingData();
    return this._slicers.update(id, changes);
  }

  /** Remove a slicer. What it filters stays filtered. */
  removeSlicer(id: string): boolean {
    this._syncPendingData();
    return this._slicers.remove(id);
  }

  /** The values chosen in a slicer, as it shows them (`''` for blanks); null when all are. */
  getSlicerSelection(id: string): string[] | null {
    this._syncPendingData();
    return this._slicers.selection(id);
  }

  /**
   * Choose values in a slicer, by the text it shows; null for all.
   *
   * @returns Whether that changed what is filtered
   * @throws {RangeError} If none of the values is in it
   */
  setSlicerSelection(id: string, values: readonly string[] | null): boolean {
    this._syncPendingData();
    return this._slicers.select(id, values);
  }

  /** Open the settings of a slicer of the sheet shown, or the dialog that inserts slicers. */
  async openSlicerDialog(id?: string): Promise<boolean> {
    return this._readyForCommand() && this._slicers.openDialog(id ?? null);
  }

  /** Put the keyboard focus on a slicer of the sheet shown, as Alt+Shift+J does. */
  focusSlicer(id: string): boolean {
    return this._readyForCommand() && this._slicers.focusSlicer(id);
  }

  // ─── Merged cells API ───────────────────────────────

  /**
   * Merge the cells of a range into one, with the merged cells it cuts. The first value is kept, the
   * others are cleared without a question. One undo step.
   * @param kind - `'cells'`, `'center'` (the value is centered too) or `'across'` (the cells of each row)
   * @param sheet - Default: the sheet being shown
   * @returns Whether they were merged
   * @throws {RangeError} If the range is a single cell or not on the sheet, or a table is in it
   */
  mergeCells(range: SelectionRange, kind: MergeKind = 'cells', sheet?: string): boolean {
    this._syncPendingData();
    const view = this._viewOf(sheet, 'mergeCells');
    return this._mergeCells.merge(view, this._normalizeRange(range, 'mergeCells', view.rows, view.cols), kind);
  }

  /** Take the merged cells apart that have cells in a range. Returns whether there were some. */
  unmergeCells(range: SelectionRange, sheet?: string): boolean {
    this._syncPendingData();
    const view = this._viewOf(sheet, 'unmergeCells');
    return this._mergeCells.unmerge(view, this._normalizeRange(range, 'unmergeCells', view.rows, view.cols));
  }

  /** The merged ranges of a sheet (default: the one shown), row by row. */
  getMergedRanges(sheet?: string): SelectionRange[] {
    return this._mergeCells.list(this._viewOf(sheet, 'getMergedRanges'));
  }

  /** The merged cells a cell is one of, or null. */
  mergeAt(cell: CellCoord, sheet?: string): MergedRange | null {
    return this._mergeCells.at(this._viewOf(sheet, 'mergeAt'), cell);
  }

  /** Merge the selected cells as the user does, who is asked when values would be cleared. Returns whether they were merged, or that is asked. */
  async mergeSelection(kind: MergeKind = 'cells'): Promise<boolean> {
    return this._readyForCommand() && this._mergeCells.mergeSelection(kind);
  }

  /** Take the merged cells of the selection apart, as the user does. */
  unmergeSelection(): boolean {
    return this._readyForCommand() && this._mergeCells.unmergeSelection();
  }

  // ─── Comments API ───────────────────────────────────

  /** The comments of a sheet (default: the one shown), replies included, in order of ids. `commentThreads()` makes threads of them. */
  getComments(sheet?: string): SheetComment[] {
    return jsonClone([...this._viewOf(sheet, 'getComments').objects().comments]);
  }

  /**
   * Comment on a cell; where there is a thread, it is a reply in it. One undo step, as for the methods below.
   *
   * @returns The comment's id
   * @throws {RangeError} If the text is empty or too long, the cell isn't on the sheet, or it is full
   */
  addComment(cell: CellCoord, text: string, { sheet, author }: CommentOptions = {}): string {
    this._syncPendingData();
    return this._comments.add(this._viewOf(sheet, 'addComment'), cell, text, author);
  }

  /** Reply in the thread a comment is in. Returns the reply's id, or null when there is no such comment. */
  replyToComment(id: string, text: string, { author }: Pick<CommentOptions, 'author'> = {}): string | null {
    return this._comments.reply(id, text, author);
  }

  /** Change a comment's text. Returns whether there is such a comment. */
  updateComment(id: string, text: string): boolean {
    return this._comments.update(id, text);
  }

  /** Delete a comment; with the first one of a thread, its replies. */
  removeComment(id: string): boolean {
    return this._comments.remove(id);
  }

  /** Resolve the thread a comment is in, or with `false` open it again. Returns whether that changed something. */
  resolveComment(id: string, resolved = true): boolean {
    return this._comments.resolve(id, resolved);
  }

  /** Open the comments of a cell of the sheet shown (default: the active one), as Shift+F2 does. */
  async openComments(cell?: CellCoord): Promise<boolean> {
    if (!this._readyForCommand()) return false;
    if (cell) this.goTo(coordToRef(cell));
    return this._comments.open();
  }

  /** Open the list of all comments in the workbook. */
  async openAllComments(): Promise<boolean> {
    return this._readyForCommand() && this._comments.openAll();
  }

  // ─── Validation API ─────────────────────────────────

  /** The validation rules stored for a sheet (default: the one shown), in order of ids. `validationRules` are not among them. */
  getValidations(sheet?: string): SheetValidation[] {
    this._syncPendingData();
    return this._validation.rules(this._viewOf(sheet, 'getValidations'));
  }

  /**
   * Store a validation rule: what users may enter in some cells, the message
   * shown with them and what happens to other values. It takes the place of
   * other rules on these cells. Its formulas are written for the first cell
   * of the first range. One undo step.
   *
   * @returns Its id
   * @throws {RangeError} If it is not valid, or the sheet has as many as it can have
   */
  addValidation(rule: ValidationInput): string {
    this._syncPendingData();
    return this._validation.add(this._viewOf(rule.sheet, 'addValidation'), rule);
  }

  /**
   * Change a stored rule: what is given replaces what it has, `undefined` takes it away. One undo step.
   *
   * @returns Whether there is such a rule
   * @throws {RangeError} If a change is not valid
   */
  updateValidation(id: string, changes: ValidationChanges): boolean {
    this._syncPendingData();
    return this._validation.update(id, changes);
  }

  /** Remove a stored rule from all of its cells. */
  removeValidation(id: string): boolean {
    this._syncPendingData();
    return this._validation.remove(id);
  }

  /** Take the stored rules out of a range. Returns whether there were any. */
  clearValidation(range: SelectionRange, sheet?: string): boolean {
    this._syncPendingData();
    return this._validation.clear(this._viewOf(sheet, 'clearValidation'), range);
  }

  /** The cells whose value breaks the rule stored for them, in reading order. */
  getInvalidCells(sheet?: string): InvalidCell[] {
    this._syncPendingData();
    return this._validation.invalidCells(this._viewOf(sheet, 'getInvalidCells'));
  }

  /** Select the next cell whose value breaks its rule, as the user does. Returns false when there is none. */
  goToInvalidCell(): boolean {
    return this._readyForCommand() && this._validation.goToInvalid();
  }

  /** Open the data validation dialog for the selected cells. */
  async openValidationDialog(): Promise<boolean> {
    return this._readyForCommand() && this._validation.openDialog();
  }

  // ─── What-if API ────────────────────────────────────

  /**
   * Find the number for a cell with which a formula gives a value (Excel's
   * Goal Seek). Nothing changes unless `apply` is set and a solution was
   * found, which is then written as one undo step.
   *
   * @returns Whether there is a solution near the present value, the number (or the one that came closest) and what the formula gives for it
   * @throws {RangeError} If `cell` has no formula, or `changing` has one or holds text
   */
  goalSeek(options: GoalSeekOptions): GoalSeekResult {
    this._syncPendingData();
    return this._whatIf.goalSeek(options);
  }

  /** Open the goal seek dialog, for the active cell when it has a formula. */
  async openGoalSeek(): Promise<boolean> {
    return this._readyForCommand() && this._whatIf.openGoalSeek();
  }

  /**
   * Insert a data table (`=TABLE(row, col)`): what formulas give when each
   * value of a list is put into a cell. `range` has the values above and to
   * the left, and the formula where they meet; with one input, the formulas
   * are where the values of the other would be. One undo step.
   *
   * @param inputs - `row`: the cell for the values above the results, `col`: the one for those to their left
   * @returns The cell of the formula, the first of the results
   * @throws {RangeError} If something is missing in `range` or in the way
   */
  insertDataTable(range: SelectionRange, { sheet, ...inputs }: { row?: CellCoord; col?: CellCoord; sheet?: string }): CellCoord {
    this._syncPendingData();
    return this._whatIf.insertDataTable(this._viewOf(sheet, 'insertDataTable'), range, inputs);
  }

  /** Open the data table dialog: for the one the active cell is in, or to create one from the selection. */
  async openDataTableDialog(): Promise<boolean> {
    return this._readyForCommand() && this._whatIf.openDataTable();
  }

  /** The scenarios of a sheet (default: the one shown). */
  getScenarios(sheet?: string): SheetScenario[] {
    this._syncPendingData();
    return this._whatIf.scenarios(this._viewOf(sheet, 'getScenarios'));
  }

  /**
   * Add a scenario: named values for some cells of a sheet, to be shown in
   * them or compared. One undo step.
   *
   * @returns Its id
   * @throws {RangeError} If it is not valid, or the sheet has as many as it can have
   */
  addScenario(scenario: ScenarioInput): string {
    this._syncPendingData();
    return this._whatIf.addScenario(this._viewOf(scenario.sheet, 'addScenario'), scenario);
  }

  /**
   * Change a scenario: what is given replaces what it has. One undo step.
   *
   * @returns Whether there is such a scenario
   * @throws {RangeError} If a change is not valid
   */
  updateScenario(id: string, changes: ScenarioChanges): boolean {
    this._syncPendingData();
    return this._whatIf.updateScenario(id, changes);
  }

  /** Remove a scenario. The cells stay as they are. */
  removeScenario(id: string): boolean {
    this._syncPendingData();
    return this._whatIf.removeScenario(id);
  }

  /** Write a scenario's values into its cells. One undo step. Returns whether there is such a scenario. */
  showScenario(id: string): boolean {
    this._syncPendingData();
    return this._whatIf.showScenario(id);
  }

  /** Open the scenarios of the sheet shown: to show, add, edit, delete and compare them. */
  async openScenarioManager(): Promise<boolean> {
    return this._readyForCommand() && this._whatIf.openScenarios();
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
    checkNames([{ name, refersTo }], 'defineName');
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
    return this._names.all();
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
    checkNames(names, 'setNames', true);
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
    this._dialogs.begin();
    await this._names.open();
    return true;
  }

  /**
   * Close the name manager.
   *
   * @param focusCell - Return focus to the active cell. Default: true
   */
  closeNameManager(focusCell = true): void {
    this._names.close(focusCell);
  }

  /** Move the keyboard focus to the Name Box (what Ctrl+G does). */
  focusNameBox(): void {
    this._formulaBar?.focusNameBox();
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
    this._goToActiveCell(start.col);
    this.requestUpdate();
    return true;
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
    if (rename && this._refuseUnstorable({ type: 'renameName', name: rename.from, newName: rename.to }, 'user', '')) return false;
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
      const ops = nameOps(this._sheets, before, wanted, this._formulaEngine.functionNames(), rename);
      return ops.length === 0 || this._propose({ kind: 'names', ops });
    }
    apply();
    this._namesChanged('user', before, rename);
    return true;
  }

  private _handleNameSave(e: CustomEvent<NameSaveDetail>): void {
    this._names.save(e.detail);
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
    this._names.enter(e.detail.value);
    (e.currentTarget as Y11nFormulaBar).resetNameBox();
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
    this._copied.sheetShown();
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
    this._dialogs.closeAll({ names: false, focus: 'held' });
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
    if (this._served && !this._isEditing) this._served.typing = null;
    const bar = this._formulaBar;
    bar?.resetDraft();
    bar?.resetNameBox();
    this.dispatchEvent(
      new CustomEvent<SheetChangeDetail>('sheet-change', {
        detail: { sheet: state.name, previous: previous.name, source },
        bubbles: true,
        composed: true,
      })
    );
    this._leaveHidden();
    this._dispatchSelectionChange();
    this.requestUpdate();
    this.updateComplete.then(() => {
      if (this._activeSheetId !== state.id) return;
      // Where it was left, moved by the rows that were fitted since
      this._place.to(this._scrollTop, this._scrollLeft);
      if (hadFocus && !this._isEditing) this._focusActiveCell();
    });
  }

  /** Show the sheet a recorded change belongs to. False when that sheet no longer exists. */
  private _showSheetOf(batch: CommandBatch, source: 'undo' | 'redo'): boolean {
    if (batch.sheetId === undefined || (batch.shows ?? batch.sheetId) === this._activeSheetId) return true;
    const state = this._sheets.find((s) => s.id === batch.shows) ?? this._sheets.find((s) => s.id === batch.sheetId);
    // Its turn came while the user types or answers a dialog on another sheet: it stays recorded
    if (this._served && (this._served.typing || this._dialogs.isOpen)) return false;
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
  // A sheet's size, frozen panes, widths and rules: the component's own
  // fields for the sheet being shown, the `SheetState` for the others.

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

  private _sheetSize(state: SheetState): { rows: number; cols: number } {
    return { rows: this._sheetRows(state), cols: this._sheetCols(state) };
  }

  private _setSheetFilters(state: SheetState, filters: FilterList): void {
    state.filters = filters;
    this._filterRevision++;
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

  @sendsFirst
  private _addSheet(name: string, options: AddSheetOptions, source: 'user' | 'programmatic' | 'remote'): string {
    const rows = Math.max(1, Math.round(options.rows ?? this.rows));
    const cols = Math.max(1, Math.round(options.cols ?? this.cols));
    const uid = options.id ?? randomUuid();
    const state = newSheetState(this._nextSheetId++, uid, name, this._prepareSheetData(options.data), rows, cols);
    state.local = !!options.local;
    if (options.meta) state.meta = JSON.parse(JSON.stringify(options.meta)) as Record<string, unknown>;
    const index = Math.max(0, Math.min(Math.trunc(options.index ?? this._sheets.length) || 0, this._sheets.length));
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

  @sendsFirst
  private _removeSheet(state: SheetState, source: 'user' | 'programmatic' | 'remote', author?: string): boolean {
    if (this._sheets.length === 1) return false;
    if (this._served) {
      // An edit elsewhere stays open; one on this sheet has nowhere to go
      const { typing } = this._served;
      const reason = this._happened({ type: 'removeSheet', sheet: state.uid });
      if (typing?.sheet === state.uid) this._loseEdit(this._cancelled(typing.key, reason));
      const name = this.shadowRoot?.querySelector<Y11nSheetTabs>('y11n-sheet-tabs')?.loseRename(state.id);
      if (name) this._dialogs.lose(reason, this._tc('renameCancelled', { name, reason }));
    } else {
      if (this._pasteInProgress) return false;
      this._syncPendingData();
      this._endEditForSheetChange();
    }
    const index = this._sheets.indexOf(state);
    this._followPlaces({ type: 'removeSheet', sheet: state.uid });
    if (state.id === this._activeSheetId) {
      if (this._served && this._dialogs.isOpen && !this._names.isOpen) this._dialogs.lose(this._happened({ type: 'removeSheet', sheet: state.uid }));
      const next = this._sheets[index + 1] ?? this._sheets[index - 1];
      if (source === 'remote') {
        this._dialogs.closeAll({ names: false, focus: 'held' });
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

  @sendsFirst
  private _renameSheet(state: SheetState, newName: string, source: 'user' | 'programmatic' | 'remote'): void {
    const oldName = state.name;
    if (oldName === newName) return;
    this.flush();
    this._syncPendingData();
    // One that comes from outside ends no edit
    if (this._isEditing && !this._served) {
      this._exitRefMode();
      this._commitEdit();
    }
    const namesBefore = JSON.stringify(this.getNames());
    // Rewrites the formulas of every sheet, and the defined names
    this._formulaEngine.renameSheet(oldName, newName);
    this._moveOpenText({ type: 'renameSheet', sheet: state.uid, name: newName });
    state.name = newName;

    this._rewriteStoredFormulas((formula) => renameSheetInFormula(formula, oldName, newName));
    this._followPlaces({ type: 'renameSheet', sheet: state.uid, from: oldName, name: newName });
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
    return [...new Set([...this._undoStack, ...this._redoStack, ...waiting])];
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
    for (const intent of history ? waitingIntents(this._proposal, this._intents) : []) {
      if (intent.kind === 'names') for (const op of intent.ops) if (op.type === 'setName') op.refersTo = rewrite(op.refersTo, null);
    }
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
  @sendsFirst
  private _namesChanged(
    source: NamesChangeDetail['source'],
    before?: WorkbookName[],
    rename?: { from: string; to: string }
  ): void {
    this._recalcAll();
    if (before && source !== 'remote') this._emit(nameOps(this._sheets, before, this._workbookNames(), this._formulaEngine.functionNames(), rename), source);
    this._dispatchNamesChange(source);
    this.requestUpdate();
  }

  /** Refuse a change after which an object or a formula could not be stored: said to the user, thrown for code. */
  private _refuseUnstorable(op: Operation | readonly Operation[], source: CommandSource, method: string): boolean {
    const read = () => this._workbookSnapshot({ omitCells: this._sheets.map((s) => s.uid) });
    const cells = this._sheets.map((s) => this._sheetCells(s));
    const problem = objectProblem([op].flat() as Operation[], this._view);
    if (!problem && !growsTooLong([op].flat() as Operation[], read, cells, this._formulaEngine.functionNames())) return false;
    if (source === 'programmatic') throw new RangeError(`${method}: ${problem ?? `a formula would get longer than ${MAX_FORMULA_LENGTH} characters`}`);
    this._modeAnnouncement = this._t(problem ? 'notStorable' : 'formulaWouldBeTooLong', { max: MAX_FORMULA_LENGTH.toLocaleString(this._l10n.locale.tag) });
    return true;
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
    }))(this)
  );

  private readonly _sheetNames = { sheetName: (id: string) => this._sheets.find((s) => s.uid === id)?.name };

  /** Events held back while a command's operations are applied: listeners see the command done, never half of it. */
  private _heldEvents: Event[] | null = null;
  /** While a method marked `@sendsFirst` runs: its events but `operation` and those that ask first */
  private _toldLater: Event[] | null = null;

  dispatchEvent(event: Event): boolean {
    if (this._heldEvents) {
      this._heldEvents.push(event);
      return true;
    }
    if (this._toldLater && event.type !== 'operation' && !event.cancelable) {
      this._toldLater.push(event);
      return true;
    }
    return super.dispatchEvent(event);
  }

  /** The parts of the grid's own interface that hold their state themselves (`grid/parts/`). */
  private readonly _partHost = this._createPartHost();
  private readonly _find = new FindBar(this._partHost);
  private readonly _filterMenu = new FilterMenu(this._partHost);
  private readonly _choicePicker = new ChoicePicker(this._partHost);
  private readonly _valuesCard = new ValuesCard(this._partHost);
  private readonly _pasteSpecial = new PasteSpecial(this._partHost);
  private readonly _cfManager = new ConditionalFormatManager(this._partHost);
  private readonly _names = new NamesPart(this._partHost);

  private _createPartHost(): FindHost &
    FilterMenuHost &
    ChoiceHost &
    ValuesCardHost &
    PasteSpecialHost &
    ConditionalFormatsHost &
    NamesHost {
    // eslint-disable-next-line @typescript-eslint/no-this-alias
    const grid = this;
    return {
      get renderRoot() {
        return grid.renderRoot;
      },
      get updateComplete() {
        return grid.updateComplete;
      },
      get l10n() {
        return grid._l10n;
      },
      get locale() {
        return grid._loc;
      },
      t: (key, params) => grid._t(key, params),
      announce: (text) => void (grid._modeAnnouncement = text),
      requestUpdate: () => grid.requestUpdate(),
      focusCell: (kept) => void grid.updateComplete.then(() => (kept && grid._focusedOutside()) || grid._focusActiveCell(kept)),
      returnFocus: (kept) => grid._dialogs.returnFocus(kept),
      hold: (range) => grid._dialogs.hold(range),
      popupStyle: (cell) => grid._popupStyle(cell),
      get readOnly() {
        return grid.readOnly;
      },
      get selection() {
        return { range: grid._selectedCells, rows: grid.rows, cols: grid.cols };
      },

      // Find bar. Cells in rows hidden by the filter can't be selected, so they don't count
      matches: (query) => grid.findCells(query).map(parseKey).filter(({ row }) => !grid._isRowHidden(row)),
      get activeCell() {
        return grid._selection.activeCell;
      },
      goToCell({ row, col }) {
        grid._selection.moveTo(row, col);
        grid._ensureCellVisible(row, col);
        grid._dispatchSelectionChange();
      },

      // Filter menu
      filterOf: (table) => filterOf(grid._activeState.filters, table),
      columnValues: (filter, col) => grid._columnValues(filter, col),
      cellText: ({ row, col }) => grid._getCellDisplay(row, col),
      filterColumn(filter, col, keep) {
        const criteria = new Map(filter.criteria);
        if (keep) criteria.set(col, new Set(keep));
        else criteria.delete(col);
        grid._filterCommands.refilter([{ ...filter, criteria }]);
      },
      sortByColumn: ({ range }, col, direction) =>
        void (grid._proposal
          ? grid._later({ action: 'actionSort', run: (now) => grid._sortCells(now, direction) }, { start: { row: range.start.row, col }, end: { row: range.start.row, col } })
          : grid._sortRange({ range, keys: [{ col, direction }], hasHeader: true }, 'user')),

      get target() {
        return grid._selection.range;
      },

      // Choice picker
      choiceRule: (key) => grid._input.choicesAt(parseKey(key))?.rule,
      canChoose: (key, rule) =>
        !grid.readOnly &&
        !grid._isEditing &&
        !grid._pasteInProgress &&
        key === grid._getActiveCellKey() &&
        !grid._isCellLocked(key) &&
        rule === grid._input.choicesAt(parseKey(key))?.rule,
      storedValue: (key) => grid._internalData.get(key)?.rawValue,
      choose(key, { rawValue, numberFormat }) {
        const format = grid._internalData.get(key)?.format;
        grid._commitRawValue(key, rawValue, numberFormat && !format?.numberFormat ? { format: { ...format, numberFormat } } : {});
      },
      releaseFocus() {
        if (!grid._isEditing) grid._focusCellUnlessOutside();
      },

      // Values card, Paste Special
      arrayOf: (key) => grid._internalData.get(key)?.array,
      paste: (options) => void grid._handlePaste(options),

      // Conditional formats
      get rules() {
        return grid._cfRules;
      },
      get rulesLocked() {
        return grid.readOnly || grid._activeState.protection !== null;
      },
      checkRule: (rule) => grid._normalizeCfRule(rule, 'conditional format'),
      changeRules: (next) => grid._commitConditional(next, 'user'),

      // Names
      get engine() {
        return grid._formulaEngine;
      },
      get sheets() {
        return grid.sheets;
      },
      get sheetName() {
        return grid._activeState.name;
      },
      get namesLocked() {
        return grid.readOnly || grid.structureProtected;
      },
      renameConflict: (from, to) => grid._renameConflict(from, to),
      renameEverywhere: (from, to, definition) => grid._renameNameEverywhere(from, to, definition),
      changeNames: (next, apply, rename) => grid._changeNamesByUser(next, apply, rename),
      goToRange: (target) => grid._goToRange(target, 'user'),
    };
  }

  /** The features on the grid. Each reaches it only through `ObjectsHost`. */
  private readonly _floating = new FloatingLayer(this._createHost(), () => this.renderRoot, () => this._l10n.t(this._l10n.strings.charts.noCharts));
  private readonly _tables = new TablesExtension(this._createHost());
  private readonly _pivots = new PivotsExtension(this._createHost());
  private readonly _charts = new ChartsExtension(this._createHost(), this._floating);
  private readonly _slicers = new SlicersExtension(this._createHost(), this._floating);
  private readonly _mergeCells = new MergesExtension(this._createHost());
  private readonly _comments = new CommentsExtension(this._createHost());
  private readonly _validation = new ValidationExtension(this._createHost());
  private readonly _whatIf = new WhatIfExtension(this._createHost());
  private readonly _formatHost: CellFormatHost = this._createCellFormatHost();
  private readonly _format = new FormatExtension(this._createHost(), this._formatHost);
  private readonly _lines = new LinesExtension(this._createHost(), {
    axis: (axis) => this._axis(axis),
    ready: () => this._readyForCommand(),
    resizeColumns: (cols, width) => (width === null ? this._autoFitUserColumns(cols) : this._resizeUserColumns(cols, width)),
  });
  private readonly _extensions = combineExtensions([this._mergeCells, this._tables, this._pivots, this._charts, this._slicers, this._comments, this._validation, this._whatIf, this._floating, this._format, this._lines]);

  /** What is asked of every value the user enters */
  private readonly _input = this._createInputCheck();

  private _createInputCheck(): InputCheck {
    // eslint-disable-next-line @typescript-eslint/no-this-alias
    const grid = this;
    return new InputCheck({
      get l10n() { return grid._l10n; },
      get sheet() { return grid._activeState.uid; },
      get validator() { return grid.validateCell; },
      get stored() { return grid._extensions; },
    });
  }

  private _createCellFormatHost(): CellFormatHost {
    // eslint-disable-next-line @typescript-eslint/no-this-alias
    const grid = this;
    return {
      get allowed() { return !grid.readOnly && grid._selectionHasUnlockedCell(); },
      get sheetProtected() { return grid._activeState.protection !== null; },
      refuse: () => void (grid._modeAnnouncement = grid.readOnly ? grid._t('readOnly') : grid._lockedCellMessage(grid._getActiveCellKey())),
      selection: () => grid._formats.summary(),
      change: (change) => grid._formats.changeSelection(change),
      sample({ row, col }) {
        const key = cellKey(row, col);
        const cell = grid._internalData.get(key);
        return { value: cell?.type === 'number' ? plainNumber(grid._formulaEngine, key, cell) : null, text: cell?.displayValue ?? '' };
      },
      codes: () => customCodes(grid._sheets.map((state) => grid._sheetCells(state))),
    };
  }

  /** What is said of the active cell; as it was while the focus is in a dialog or slicer, which says what is done there */
  private _announcement = '';
  /** The active cell and the one before it, for what is said on entering and leaving a table */
  private _spoken: { at: string; cell: CellCoord; from: CellCoord | null } = { at: '', cell: { row: 0, col: 0 }, from: null };

  private _createHost(): ObjectsHost {
    // eslint-disable-next-line @typescript-eslint/no-this-alias
    const grid = this;
    const stateOf = (id: string) => grid._sheets.find((s) => s.uid === id);
    return {
      get view() {
        return grid._view;
      },
      get sheet() {
        return grid._view.sheet(grid._activeState.uid)!;
      },
      get l10n() {
        return grid._l10n;
      },
      get readOnly() {
        return grid.readOnly;
      },
      get connected() {
        return grid.isConnected;
      },
      get locked() {
        return grid.readOnly || grid._activeState.protection !== null;
      },
      get user() {
        return grid.currentUser;
      },
      get mayComment() {
        const { protection } = grid._activeState;
        return (!grid.readOnly || grid.commentsInReadOnly) && (protection === null || protection.allowComments === true);
      },
      shortcut: (id) => (grid.disabledShortcuts.includes(id) ? null : SHORTCUTS[id].keys),
      get autoExpand() {
        return grid.autoExpandTables;
      },
      get computed() {
        return grid._formulaEngine;
      },
      get selection() {
        return { sheet: grid._activeState.uid, range: grid._selectedCells, active: grid._activeAnchor };
      },
      get merges() {
        return grid._merges;
      },
      newId: randomUuid,
      // Renaming a table leaves the undo history as it is
      renameConflict: (from, to) => grid._renameConflict(from, to, false),
      text: ({ row, col }) => grid._getCellDisplay(row, col),
      columns: (table) => grid._formulaEngine.findTable(table.name)?.columns ?? [],
      get viewport() {
        return grid._viewport;
      },
      chartCells: ({ name }) => engineChartCells(grid._formulaEngine, name, (on) => grid._hiddenRowsOf(on), grid._loc, (on) => grid._hiddenColsOf(on)),
      evaluate: (formula, { row, col }) => grid._formulaEngine.evaluate(formula, cellKey(row, col)).displayValue,
      within(work, spent = { ms: 0 }) {
        const budget = grid._budgetMs;
        const start = Date.now();
        grid._formulaEngine.setDeadline(budget === null ? null : start + budget - spent.ms);
        try {
          return grid._reading(work);
        } catch (e) {
          if (e instanceof EvalTimeoutError) return null;
          throw e;
        } finally {
          spent.ms += Date.now() - start;
          grid._formulaEngine.setDeadline(null);
        }
      },
      typed: (text, { row, col }) => grid._interpretInput(cellKey(row, col), text),
      edited(rawValue, { row, col }) {
        const key = cellKey(row, col);
        const { displayValue, type } = grid._formulaEngine.evaluate(rawValue.startsWith('=') ? '' : rawValue);
        const cell: CellData = { format: grid._internalData.get(key)?.format, rawValue, displayValue, type };
        applyDisplay(grid._formulaEngine, '', cell);
        return grid._editTextFor(cell, key);
      },
      // Before the first layout nothing is scrolled away yet
      isRowInView: (row) => !grid._grid?.clientHeight || grid._isCellInView(row, grid._selection.activeCell.col),
      run: (command, { source = 'user', ...options } = {}) => grid._runCommand({ command, source, ...options }),
      allowed: (name, detail) => grid.dispatchEvent(new CustomEvent(name, { detail, bubbles: true, composed: true, cancelable: true })),
      refuse(what = 'cannotChangeObjects') {
        if (what === 'cannotChangeComments' && this.mayComment) return false;
        if (grid.readOnly) grid._modeAnnouncement = grid._t('readOnly');
        return grid.readOnly || grid._refuseOnProtectedSheet(what);
      },
      insertCells: (axis, index, count, done) => grid._readyForCommand() && grid._changeStructure({ axis, kind: 'insert', index, count }, 'user', { after: index > 0 && index === (axis === 'row' ? grid.rows : grid.cols), named: true, done }),
      addSheet: ({ name, rows, cols }, source, done) => grid._addSheetFor({ free: (taken) => freeSheetName(name, taken), rows, cols }, source, done),
      tableFilter(id) {
        const state = grid._sheets.find((s) => findObject(s.objects.tables, id));
        return !state || state === grid._activeState ? grid._filterCommands.forTable(id) : new FilterCommands(grid._createFilterHost(state)).forTable(id);
      },
      protection: (sheet) => stateOf(sheet)?.protection ?? null,
      isCellLocked(sheet, { row, col }) {
        const state = stateOf(sheet);
        return !state || grid._isLockedOn(state, cellKey(row, col));
      },
      slicerSource: (source) => grid._extensions.slicerSource(source),
      filterTable(id, on) {
        const table = findObject(grid._activeState.objects.tables, id);
        return !!table && !grid._pasteInProgress && grid._filterCommands.toggleTable(table, on);
      },
      select(sheet, range, active) {
        // What was confirmed now was asked for a while ago: the user has gone on to something else
        if (grid._late && (grid._openText() || grid._dialogs.isOpen)) return;
        const state = stateOf(sheet);
        if (!state || !grid._activateSheet(state, 'user')) return;
        grid._restoreSelection({ anchor: range.start, head: range.end, active: active ?? null }, undefined, false);
        grid._goToActiveCell(range.start.col);
        grid.requestUpdate();
      },
      focusCells: () => grid._focusCellUnlessOutside(),
      history: (step) => void grid[step](),
      announce(text) {
        grid._modeAnnouncement = text;
      },
      announceRemote: (text) => grid._announceRemote(text),
      hold: (range, options) => grid._dialogs.hold(range, options),
      openDialog: (dialog) => grid._dialogs.open(dialog),
      closeDialog: (focus = true) => grid._dialogs.close(focus),
      requestUpdate: () => grid.requestUpdate(),
    };
  }

  /** Rows of a sheet that are not shown, hidden by a filter or by hand: charts leave them out. */
  private _hiddenRowsOf(sheet: string): ReadonlySet<number> | undefined {
    const state = this._findSheet(sheet);
    if (!state || state.hiddenRows.length === 0) return state && hiddenByFilters(state.filters);
    return lineSet(addLines(linesOf(hiddenByFilters(state.filters) ?? []), effectiveLines(state.hiddenRows, this._sheetRows(state))));
  }

  private _hiddenColsOf(sheet: string): ReadonlySet<number> | undefined {
    const state = this._findSheet(sheet);
    return state && state.hiddenCols.length > 0 ? lineSet(effectiveLines(state.hiddenCols, this._sheetCols(state))) : undefined;
  }

  /** Rows of a sheet that its filters hide. */
  private _filteredRowsOf(sheet: string): ReadonlySet<number> | undefined {
    const state = this._findSheet(sheet);
    return state && hiddenByFilters(state.filters);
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
        return { width: frozenSize(grid._colPane), height: frozenSize(grid._rowPane), rows: grid._frozenRowCount, cols: grid._frozenColCount };
      },
      get rowHeight() {
        return grid._lineSize.height;
      },
      get colWidth() {
        return grid._lineSize.width;
      },
      get scrollStep() {
        return grid._rowsSnap ? grid._lineSize.height : 1;
      },
      left: (col) => grid._colAxis.start(col),
      top: (row) => grid._rowAxis.start(row),
      colAt: (x) => grid._colAxis.at(x),
      rowAt: (y) => grid._rowAxis.at(y),
      box(cell) {
        const { x, y } = grid._placeOfCell(cell);
        return { left: x.start, top: y.start, width: x.size, height: y.size };
      },
      get focused() {
        return grid._isEditing || grid._gridHasFocus();
      },
      scrollBy(x, y) {
        const el = grid._grid;
        if (!el) return false;
        const { scrollTop, scrollLeft } = el;
        const step = this.scrollStep;
        rest = Math.sign(y) === -Math.sign(rest) ? y : rest + y;
        const steps = Math.trunc(rest / step);
        rest -= steps * step;
        const end = scrollTop + el.clientHeight >= el.scrollHeight - 1;
        if (x || steps) grid._place.to(scrollTop + steps * step, scrollLeft + x);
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

  private readonly _dialogs = new GridDialogs(
    this._createDialogsHost(),
    [this._filterMenu, this._pasteSpecial, this._cfManager, this._valuesCard, this._names, this._choicePicker],
    this._names
  );

  private _createDialogsHost(): DialogsHost {
    // eslint-disable-next-line @typescript-eslint/no-this-alias
    const grid = this;
    return {
      get root() { return grid.shadowRoot; },
      get updateComplete() { return grid.updateComplete; },
      get connected() { return grid.isConnected; },
      get l10n() { return grid._l10n; },
      get sheet() { return grid._activeState.uid; },
      menuPlace: () => grid._popupStyle(grid._selection.activeCell),
      get focusedOutside() { return grid._focusedOutside(); },
      get focusOnCells() { return grid._gridHasFocus(); },
      get lostEdit() { return grid._lostEdit; },
      get typed() { return grid._isEditing ? grid._editValue : (grid._formulaBar?.draft ?? null); },
      finishEdit() {
        grid._syncPendingData();
        if (grid._isEditing && !grid._validation.asking) grid._commitEdit();
      },
      // A text that is typed keeps the focus, and so does the caret in a formula while it is there
      focusCells: (kept) => void ((grid._openText()?.untouched ? grid.shadowRoot?.activeElement : grid._openText()) || grid._focusActiveCell(kept)),
      announce(text) {
        grid._modeAnnouncement = text;
        if (grid._served && text) grid._served.ended = text;
      },
      requestUpdate: () => grid.requestUpdate(),
    };
  }

  /** Rows, columns, sheets or their content moved: so does what is open for them. */
  private _followPlaces(change: PlaceChange, n?: number): void {
    this._dialogs.move(change, () => this._happened(change), n);
    this._dialogs.follow(this._movedText(change));
  }

  private _movedText(change: PlaceChange): MoveText | null {
    return movedText(change, this._activeState.name, (id) => this._sheets.find((s) => s.uid === id)?.name, this._loc);
  }

  /** The commands for a cell and what is selected; none with `cell-menu="objects"` on a cell that is part of nothing. */
  private _cellMenuAt(cell: CellCoord): { label: string; sections: CellMenu } {
    const range = this._selection.range;
    const allRows = this.rows > 1 && range.start.row === 0 && range.end.row === this.rows - 1;
    const allCols = this.cols > 1 && range.start.col === 0 && range.end.col === this.cols - 1;
    const whole = allRows && allCols ? 'all' : allRows ? 'cols' : allCols ? 'rows' : null;
    const { protection, name } = this._activeState;
    const state = {
      cell, range, whole, readOnly: this.readOnly, protectedSheet: protection && name, editable: this._selectionHasUnlockedCell(), rows: this.rows, cols: this.cols,
    } as const;
    const commands: CellMenuCommands = {
      cut: () => this.cut(),
      copy: () => this.copy(),
      paste: () => this.paste(),
      pasteSpecial: () => this.openPasteSpecial(),
      insertRows: (where) => this.insertRowsAtSelection(where),
      insertColumns: (where) => this.insertColumnsAtSelection(where),
      deleteRows: () => this.deleteSelectedRows(),
      deleteColumns: () => this.deleteSelectedColumns(),
      describe: (at) => this.announceCellDescription(at),
    };
    const anchor = this._merges.anchorOf(cell);
    const added = this._extensions.menu(anchor, { range: this._selectedCells, whole });
    return { label: cellMenuLabel({ cell: anchor, range: this._selectedCells }, this._l10n), sections: buildCellMenu(state, this.cellMenu === 'objects' ? null : commands, added, this._l10n) };
  }

  /** Shift+F10 and the Menu key: as a right click on the active cell, so that a page's listeners see one too. */
  private _requestCellMenu(e: KeyboardEvent): boolean {
    const { activeCell } = this._selection;
    if (this._cellMenuAt(activeCell).sections.length === 0) return false;
    const target = this._grid?.querySelector(`[data-row="${activeCell.row}"][data-col="${activeCell.col}"]`) ?? (e.target as Element);
    target.dispatchEvent(new MouseEvent('contextmenu', { bubbles: true, composed: true, cancelable: true }));
    return true;
  }

  private _handleContextMenu(e: MouseEvent): void {
    // Shift with a right click always gives the browser's menu
    if (e.shiftKey && e.button === 2) return;
    const el = (e.target as HTMLElement).closest<HTMLElement>('[data-row], [data-header-row], [data-header-col], .ls-corner-header');
    if (!el || this._isEditing || this._pasteInProgress) return;
    const cell = targetOf(el.dataset, this._selection, this, () => this._dispatchSelectionChange());
    // The page comes first: what it prevents opens nothing here either
    const decide = (event: Event) => {
      if (event !== e) return;
      window.removeEventListener('contextmenu', decide);
      if (e.defaultPrevented) return;
      // What is chosen in the menu is for the cells it was opened on
      this._selection.times++;
      const about = this._dialogs.hold({ start: cell, end: cell });
      const shell = this._grid?.parentElement?.getBoundingClientRect();
      // Without a place in it: from the keyboard
      const place = shell && (e.clientX || e.clientY) ? { left: `${e.clientX - shell.left}px`, top: `${e.clientY - shell.top}px` } : undefined;
      if (this._dialogs.openMenu(() => this._cellMenuAt(about.cell), about, place)) e.preventDefault();
    };
    window.addEventListener('contextmenu', decide);
    setTimeout(() => window.removeEventListener('contextmenu', decide));
  }

  /**
   * Open the menu of what can be inserted (what Alt+Shift+N does): a table, a
   * pivot table, a chart, sparklines.
   */
  openInsertMenu(): boolean {
    return this._readyForCommand() && this._dialogs.openMenu(() => ({ label: this._t('insertMenu'), sections: oneSection(this._extensions.insert()) }));
  }

  /**
   * Open the menu of what can be done with the data (what Alt+Shift+D does):
   * data validation, goal seek, data tables, scenarios.
   *
   * @param section - Only a part of it: `'whatIf'` for the what-if analysis
   */
  openDataMenu(section?: DataMenuSection): boolean {
    if (!this._readyForCommand()) return false;
    return this._dialogs.openMenu(() => ({
      label: section === undefined ? this._t('dataMenu') : this._l10n.t(this._l10n.strings.whatif.menu),
      sections: oneSection(this._extensions.data().filter((entry) => section === undefined || entry.section === section)),
    }));
  }

  /**
   * Change a sheet's row heights, hidden rows or columns, or default sizes.
   * The active cell never stays on a hidden row or column.
   */
  private _setSheetLines(state: SheetState, next: Partial<SheetLines>, source: ChangeSource): void {
    if (Object.keys(next).length === 0) return;
    const before: SheetLines = { ...state };
    const shown = this._isShown(state);
    const { row, col } = this._selection.activeCell;
    const activeInView = shown && this._isCellInView(row, col);
    const panes = [this._rowPane, this._colPane];
    Object.assign(state, next);
    // Above or left of what the user looks at a co-editor changes nothing for them
    if (shown && source === 'remote') this._scrollWith(scrollAfterResize(panes[0], this._rowAxis), scrollAfterResize(panes[1], this._colAxis));
    let changes: Map<string, Set<string>> | undefined;
    if (next.hiddenRows) {
      // `SUBTOTAL` leaves them out, also in rules and names
      this._contentChanged([]);
      this._names.invalidate();
      if (this._budgeted(() => this._formulaEngine.recalculateFilters([state.name]))) {
        this._formatChangedCells();
        changes = this._formulaEngine.changes;
      }
    }
    // What charts show can stand on any sheet
    if (next.hiddenRows || next.hiddenCols) this._contentRevision++;
    if (changes) this._emitRecalculate(changes);
    this.requestUpdate();
    if (!shown) return;
    const focused = this._gridHasFocus();
    if (this._leaveHidden()) {
      this._dispatchSelectionChange();
      // The focused cell is about to go
      if (focused && !this._isEditing) this.updateComplete.then(() => this._focusActiveCell());
    }
    this._summaryCache = null;
    this.updateComplete.then(() => {
      // As after a column resize: the active cell stays in view, and the scroll range may have shrunk
      if (activeInView && source !== 'programmatic' && source !== 'remote') this._ensureCellVisible(row, col);
      const grid = this._grid;
      if (!grid) return;
      if (grid.scrollTop !== this._scrollTop) this._scrollTop = grid.scrollTop;
      if (grid.scrollLeft !== this._scrollLeft) this._scrollLeft = grid.scrollLeft;
    });
    this._reportLines(state, before, source);
  }

  /** Fire the events for what differs from `before` in the lines of the sheet shown. */
  private _reportLines(state: SheetState, before: SheetLines, source: ChangeSource): void {
    if (!this._isShown(state)) return;
    const { columns, rows, visibility } = lineChanges(before, state, this._cellSize, source);
    const fire = (type: string, detail: unknown) => this.dispatchEvent(new CustomEvent(type, { detail, bubbles: true, composed: true }));
    if (rows) fire('row-resize', rows);
    if (columns) fire('column-resize', columns);
    for (const detail of visibility) fire('visibility-change', detail);
  }

  /** Replace a sheet's objects. With a `source`, fires the change event of each list that changed. */
  private _setSheetObjects(state: SheetState, objects: SheetObjects, source: ChangeSource | null): void {
    const before = state.objects;
    if (before === objects) return;
    state.objects = objects;
    if (before.tables !== objects.tables) this._formulaEngine.setTables(objects.tables, state.name);
    if (before.merges !== objects.merges) this._formulaEngine.setMerges(objects.merges, state.name);
    if (before.pivots !== objects.pivots) {
      setPivotFormats(this._formulaEngine, objects.pivots, state.name, [...before.pivots, ...objects.pivots]);
    }
    this.requestUpdate();
    if (!source) return;
    this._extensions.objectsChanged(state.uid, before, objects, source);
    for (const list of OBJECT_KEYS) {
      if (before[list] === objects[list]) continue;
      const detail: ObjectsChangeDetail = { list, sheet: state.name, source };
      this.dispatchEvent(new CustomEvent<ObjectsChangeDetail>(OBJECT_EVENTS[list], { detail, bubbles: true, composed: true }));
    }
  }

  /** The host replaced a sheet's data or size: objects, heights and hidden lines that no longer fit are clipped or dropped. */
  private _fitObjects(state: SheetState): void {
    Object.assign(state, fittedLines(state, this._sheetSize(state)));
    if (state.objects === NO_OBJECTS) return;
    this._setSheetObjects(state, fitSheetObjects(state.objects, this._sheetRows(state), this._sheetCols(state)), 'programmatic');
  }

  private _applyObjectRun(run: readonly ObjectOperation[], ctx: RemoteContext): void {
    const state = this._sheets.find((s) => s.uid === run[0].sheet);
    if (!state || (state.local && ctx.source === 'remote')) {
      const why = state ? 'the sheet is local: its content is not shared' : `there is no sheet "${run[0].sheet}"`;
      return run.forEach((op) => ctx.skip(op, why));
    }
    const next = objectsAfterRun(state.objects, run, this._sheetSize(state), ctx.skip);
    if (next === state.objects) return;
    const { merges } = state.objects;
    const focused = this._isShown(state) && !this._isEditing && this._gridHasFocus() ? this._getActiveCellKey() : null;
    this._setSheetObjects(state, next, ctx.source);
    if (next.merges === merges) return;
    this._recalcAffectedOn(state, []); // Spills
    // The cell a merge was reached at can be hidden, now that it is taken apart
    if (this._isShown(state) && this._leaveHidden()) this._dispatchSelectionChange();
    // The focused cell may be under a merge now
    if (focused && focused !== this._getActiveCellKey()) this.updateComplete.then(() => this._focusActiveCell());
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
    if (op.type === 'renameTableColumn') followColumn(this._intents, op);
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
    const filters = followTables(state.filters, change.tables, (range, criteria) =>
      filteredRows(this._sheetCells(state), this._sheetRows(state), range, criteria)
    );
    if (filters !== state.filters) {
      const before = state.filters;
      this._setSheetFilters(state, filters);
      if (this._isShown(state)) this._reportFilters(state, before, ctx.source);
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
    const outer = this._heldEvents;
    const held: Event[] = (this._heldEvents = outer ?? []);
    const served = this._served;
    const sends = served?.sends ?? false;
    if (served) served.sends = false;
    try {
      const ctx: RemoteContext = { source, skip: () => {} };
      this._applyOps(ops, ctx);
    } finally {
      this._heldEvents = outer;
      if (served) served.sends = sends;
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
    if (!outer) for (const event of held) this.dispatchEvent(event);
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
    if (!ops || !sheet) return ops;
    if (run.source === 'programmatic') checkWrites(writtenCells(ops, sheet), 'y11n-spreadsheet');
    if ((run.source === 'user' || run.source === 'programmatic') && this._refuseUnstorable(ops, run.source, 'y11n-spreadsheet')) return null;
    if (run.source !== 'user') return ops;
    const deltas = run.vetted ? [] : writtenCells(ops, sheet);
    if (deltas.length === 0) return ops;
    const state = this._sheets.find((s) => s.uid === sheet.id)!;
    if (!this._isShown(state)) {
      // The user's checks are of the cells of the sheet shown
      const locked = deltas.find((d) => this._isLockedOn(state, d.id));
      const tooLong = deltas.map((d) => (d.after === d.before ? null : lengthProblem(d.after, this._l10n))).find(Boolean);
      if (tooLong) this._modeAnnouncement = tooLong;
      if (locked) this._refuseOnProtectedSheet('cannotChangeObjects', state) || (this._modeAnnouncement = this._t('cellReadOnly', { ref: coordToRef(parseKey(locked.id)) }));
      return this.readOnly || locked || tooLong ? null : ops;
    }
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
    this._applyCommand(run, vetted, true)();
    return true;
  }

  /** Apply a command's operations. Returns what follows: saying it, and what waits for it. */
  private _applyCommand(run: CommandRun, ops: Operation[], emit: boolean): () => void {
    const { source, batch } = run;
    const selection = this._snapshotSelection();
    const sheetId = batch?.sheetId ?? this._sheets.find((s) => s.uid === run.command.sheet)?.id;
    const count = this._transactionCount;
    let recorded: CommandBatch | null = null;
    const state = this._sheets.find((s) => s.id === sheetId);
    const filters = state?.filters ?? [];
    this._runOperations(ops, source, emit, (commands) => {
      recorded = batch
        ? { ...batch, commands }
        : { sheetId, deltas: [], selectionBefore: selection, selectionAfter: selection, operation: run.operation ?? 'edit', commands, ...(run.stays && sheetId !== this._activeSheetId ? { shows: this._activeSheetId } : {}) };
      if (emit) recorded.txId = `${this._clientId}:${count + 1}`;
      else delete recorded.txId;
      if (batch) this._take(batch);
      if (source === 'undo') this._redoStack.push(recorded);
      else if (source === 'redo') this._undoStack.push(recorded);
      else this._pushHistory(recorded, this._generationOf(sheetId ?? this._activeSheetId));
      while (this._undoStack.length > this._maxHistory) this._undoStack.shift();
    });
    const lost = lostFilters(filters, state?.filters ?? [], state?.objects.tables ?? []);
    if (source === 'undo' && batch?.filter) this._applyFilterBatch(batch, 'before', 'undo');
    else if (recorded) (recorded as CommandBatch).filter = lost.length > 0 ? { before: lost, after: [] } : undefined;
    // Nothing went out (a local sheet's): the number is the next transaction's
    if (recorded && this._transactionCount === count) delete (recorded as CommandBatch).txId;
    if (batch) {
      this._restoreSelection(source === 'undo' ? batch.selectionBefore : batch.selectionAfter, undefined, !this._extensions.holdsFocus());
    }
    return () => {
      const by = batch?.operation;
      const what = by === 'paste' || by === 'fill' ? this._t(by === 'paste' ? 'aPaste' : 'aFill') : batch && this._extensions.names(ops);
      if (what) this._sayStep(source as 'undo' | 'redo', what);
      if (run.announce) this._modeAnnouncement = typeof run.announce === 'string' ? run.announce : run.announce();
      run.done?.();
    };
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
    if (!made) {
      this._take(batch);
      this._passOver(batch, step);
    }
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
    { free = nextSheetName, rows, cols }: { free?: (taken: readonly string[]) => string; rows: number; cols: number },
    source: 'user' | 'programmatic',
    done?: (id: string) => void
  ): boolean {
    const id = randomUuid();
    const name = free(this.sheets);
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
      return this._propose({ kind: 'sheet', op, free, done: () => done?.(id) });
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
    if (this._refuseUnstorable({ type: 'renameSheet', sheet: state.uid, name: newName }, 'user', '')) return;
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
      const order = this._sheets.map((s) => s.uid);
      if (order[index] !== state.uid) this._propose({ kind: 'sheet', op: { type: 'moveSheet', sheet: state.uid, index }, to: sheetTarget(order, state.uid, index) });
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
    this._filterMenu.close(false);
    const coord = parseKey(key);
    if (key !== this._getActiveCellKey()) {
      this._selection.setSelection(coord, coord, null);
      this._dispatchSelectionChange();
    }
    this._ensureCellVisible(coord.row, coord.col);
    await this._valuesCard.open(key);
    return true;
  }

  /** Close the values popup. */
  closeCellValues(focusCell = true): void {
    this._valuesCard.close(focusCell);
  }

  // ─── Paste API ───────────────────────────────────────

  /**
   * Paste the clipboard at the selection, as Ctrl+V does, with Paste Special
   * options: `mode: 'values'` pastes values without formulas or formats (what
   * Ctrl+Shift+V does), `mode: 'formats'` only the formats,
   * `'validation'` and `'comments'` only those, and `transpose`
   * swaps rows and columns. Reads the system clipboard, so browsers may ask
   * for permission or require a user gesture. Undoable.
   */
  async paste(options: PasteSpecialOptions = {}): Promise<void> {
    if (!this._readyForCommand()) return;
    await this._handlePaste({ mode: options.mode ?? 'all', transpose: options.transpose ?? false });
  }

  /**
   * Open the Paste Special dialog (what Ctrl+Alt+V does): choose All, Values,
   * Formats, Validation or Comments, and whether to transpose. Returns false in read-only mode.
   */
  async openPasteSpecial(): Promise<boolean> {
    if (this.readOnly || !this._readyForCommand()) return false;
    this._dialogs.begin();
    await this._pasteSpecial.open();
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
      if (!haystack.includes(needle) && !onOneLine(haystack).includes(needle)) continue;
      const coord = parseKey(key);
      if (coord.row < this.rows && coord.col < this.cols) hits.push(coord);
    }
    hits.sort((a, b) => a.row - b.row || a.col - b.col);
    return hits.map((c) => cellKey(c.row, c.col));
  }

  /** Open the find bar (as Ctrl/Cmd+F does) and focus its input. */
  async openFind(): Promise<void> {
    if (this._isEditing) this._commitEdit();
    await this._find.open();
  }

  /** Close the find bar and return focus to the active cell. */
  closeFind(): void {
    this._find.close();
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
   * @param format - Format properties to merge. Borders are merged side by side; `null` removes one
   */
  setCellFormat(cellId: string, format: CellFormatChange): void {
    checkKey(cellId, this.rows, this.cols, 'setCellFormat');
    checkFormat(format, 'setCellFormat');
    this._formats.apply([cellId], format, 'programmatic');
  }

  /**
   * Applies format to all cells in a rectangular range.
   *
   * @param range - The selection range to format
   * @param format - Format properties to apply
   */
  setRangeFormat(range: SelectionRange, format: CellFormatChange): void {
    checkFormat(format, 'setRangeFormat');
    this._formats.apply(keysOf(this._normalizeRange(range, 'setRangeFormat')), format, 'programmatic');
  }

  /**
   * Removes all formatting from a single cell.
   *
   * @param cellId - Cell key in `"row:col"` format
   */
  clearCellFormat(cellId: string): void {
    this._formats.clear([cellId], 'programmatic');
  }

  /**
   * Removes all formatting from every cell in a range.
   *
   * @param range - The selection range to clear formatting from
   */
  clearRangeFormat(range: SelectionRange): void {
    this._formats.clear(keysOf(range), 'programmatic');
  }

  /**
   * Toggles a boolean format property on the current selection.
   * If all selected cells have the property set, it is removed; otherwise it is applied to all.
   *
   * @param prop - The boolean format property to toggle
   */
  toggleFormat(prop: 'bold' | 'italic' | 'underline' | 'strikethrough'): void {
    if (this.readOnly || this._pasteInProgress || !this._readyForCommand()) return;
    this._formats.toggle(prop);
  }

  /**
   * The format that the selected cells share: a property is set when every
   * selected cell has the same value for it, and left out when they differ
   * (or none has it). Rows hidden by the filter don't count, as they are
   * left alone by formatting. Use it to show the state of formatting
   * controls; `<y11n-toolbar>` does.
   */
  getSelectionFormat(): CellFormat {
    return this._formats.shared();
  }

  /**
   * Merge format properties into the selected cells, as a user action: like
   * `toggleFormat()` it is refused in read-only mode, leaves read-only cells
   * and rows hidden by the filter alone, can be vetoed (`before-format-change`)
   * and is one undo step. A property set to `undefined` is removed; borders
   * are merged side by side.
   *
   * @param format - Format properties to merge, e.g. `{ textAlign: 'center' }`
   */
  formatSelection(format: CellFormatChange): void {
    checkFormat(format, 'formatSelection');
    if (this.readOnly || this._pasteInProgress || !this._readyForCommand()) return;
    this._formats.applyToSelection(format);
  }

  /**
   * Draw or remove lines around and between the selected cells, as a user
   * action (see `formatSelection()`). The cells beside the selection share
   * its outer lines and are changed too. The outcome is announced.
   *
   * @param preset - `'all'`, `'outline'`, `'inside'`, one line (`'top'`, `'insideHorizontal'`, ...), or `'none'` to remove them all
   * @param edge - The line; null removes those of the preset. Default: thin, in the text color
   * @returns Whether it was done
   */
  setSelectionBorders(preset: BorderPreset, edge: BorderEdge | null = { style: 'thin' }): boolean {
    checkEdge(edge, 'setSelectionBorders');
    if (this._pasteInProgress || !this._readyForCommand()) return false;
    if (!this._formatHost.allowed) {
      this._formatHost.refuse();
      return false;
    }
    const done = this._formats.setBorders(preset, edge);
    const { format } = this._l10n.strings;
    if (done?.locked === 0) {
      const removed = preset === 'none' || edge === null;
      this._modeAnnouncement = this._l10n.t(removed ? format.bordersRemoved : format.bordersSet, { borders: this._l10n.t(format.presetNames[preset]) });
    }
    return done !== null && done.count > 0;
  }

  /**
   * Open the Format cells dialog for the selected cells (what Ctrl+1 does).
   * What is chosen there is one undo step; locking cells is not undoable.
   *
   * @param tab - Default: `'number'`
   * @returns Whether it was opened: not in read-only mode, or when all selected cells are locked
   */
  openFormatDialog(tab: FormatTab = 'number'): Promise<boolean> {
    return this._readyForCommand() ? this._format.openDialog(tab) : Promise.resolve(false);
  }

  /** Remove all formatting from the selected cells, as a user action (see `formatSelection()`). */
  clearSelectionFormat(): void {
    if (this.readOnly || this._pasteInProgress || !this._readyForCommand()) return;
    const { cellIds } = this._formats.selected();
    if (cellIds.length > 0) this._formats.clear(cellIds, 'user');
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
    const done = this._formats.changeDecimals(Math.trunc(delta));
    if (done?.locked === 0) this._modeAnnouncement = done.shown === null ? this._t('noNumbers') : this._t('decimalPlaces', { count: done.shown });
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
      activeCell: { ...this._activeAnchor },
    };
  }

  /**
   * Whether there is a change to undo. `history-change` reports when this or
   * `canRedo` changes, and when new data (`setData()`) starts a fresh history.
   */
  get canUndo(): boolean {
    return this._stepsLeft.undo > 0;
  }

  /** Whether there is an undone change to redo. */
  get canRedo(): boolean {
    return this._stepsLeft.redo > 0;
  }

  /** How many changes can be undone and redone, once what waits for the server is made. */
  private get _stepsLeft(): { undo: number; redo: number } {
    return stepsAfter(this._undoStack, this._redoStack, waitingIntents(this._proposal, this._intents));
  }

  /**
   * Undo the last change, as Ctrl+Z does. Refused in read-only mode.
   *
   * @returns Whether a change was undone
   */
  undo(): boolean {
    return this._stepFor('undo');
  }

  /**
   * Redo the change that was undone last, as Ctrl+Y does.
   *
   * @returns Whether a change was redone
   */
  redo(): boolean {
    return this._stepFor('redo');
  }

  /** Undo or redo for a button, which can keep the focus: the cell is brought into view all the same. */
  private _stepFor(step: 'undo' | 'redo'): boolean {
    const made = this._readyForCommand() && this._step(step);
    if (made && !this._proposal && this._focusedOutside()) this._goToActiveCell();
    return made;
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
    this._sayAgain(this._contextText(this._activeAnchor));
  }

  /** Announce a cell (default: the active one) as `describeCell()` describes it, as Alt+Shift+H pressed twice and the cell menu do. */
  announceCellDescription(at: CellCoord = this._selection.activeCell): void {
    this._sayAgain(this.describeCell(at));
  }

  /**
   * A cell in words: its headings and value, its format and what else is known
   * about it (whether it is locked, its input rule, its conditional formats).
   *
   * @param at - Default: the active cell
   */
  describeCell(at: CellCoord = this._selection.activeCell): string {
    const cell = this._merges.anchorOf(at);
    const key = cellKey(cell.row, cell.col);
    const locked = this._isCellLocked(key);
    const lines = lineBreaks(this._getCellDisplay(cell.row, cell.col)) + 1;
    return [
      this._contextText(cell),
      lines > 1 ? this._l10n.t(this._l10n.strings.format.saidLines, { count: lines }) : '',
      ...this._extensions.describe(cell),
      ...(this._cf.resultFor(cell.row, cell.col)?.labels ?? []),
      this._validationHint(cell),
      locked ? this._lockedCellMessage(key) : this._activeState.protection ? this._l10n.t(this._l10n.strings.format.saidUnlocked) : '',
    ].filter(Boolean).join(', ');
  }

  /** Announce something that may be what was announced last. */
  private _sayAgain(text: string): void {
    this._contextRequest++;
    this.announce(text);
  }

  /** Alt+Shift+H: the headings, and pressed again on the same cell its format too. */
  private _hearCell(): void {
    const { at } = this._spoken;
    if (this._headingsHeardAt === at) this.announceCellDescription();
    else this.announceCellContext();
    this._headingsHeardAt = this._headingsHeardAt === at ? null : at;
  }

  private _headingsHeardAt: string | null = null;

  /** A cell's reference and value, with its headings. */
  private _contextText({ row, col }: CellCoord): string {
    const { headerRow, labelColumn } = this;
    const labels = new Set<string>();
    const value = this._saidText({ row, col });
    const addLabel = (label: string) => {
      const text = saidLines(label.trim());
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
    const ref = [coordToRef({ row, col }), ...labels].join(', ');
    return value ? this._t('cellValue', { ref, value }) : ref;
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
  isCommandAllowed(command: ToolbarItem | ToolbarAction | LineCommand): boolean {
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
      case 'whatIf':
      case 'columnWidth':
        return true;
      case 'filter':
      case 'reapplyFilter':
        return protection?.allowFilter !== false;
      case 'comments':
        // The list of them
        return true;
    }
    if (this.readOnly) return false;
    switch (command) {
      case 'undo':
      case 'redo': {
        const last = this._nextStep(command);
        return this._stepsLeft[command] > 0 && (!last || this._protectedSheetOf(last) === null);
      }
      case 'pivotTable':
        // It can go on a sheet of its own
        return protection === null || !this._structureProtected;
      case 'table':
      case 'validation':
      case 'chart':
      case 'sparklines':
      case 'slicer':
      case 'merge':
      case 'mergeCenter':
      case 'mergeCells':
      case 'mergeAcross':
      case 'unmerge':
      case 'conditionalFormat':
      case 'insert':
      case 'delete':
      case 'insertRowAbove':
      case 'insertRowBelow':
      case 'insertColumnLeft':
      case 'insertColumnRight':
      case 'deleteRow':
      case 'deleteColumn':
      case 'rowHeight':
      case 'hideRows':
      case 'unhideRows':
      case 'hideColumns':
      case 'unhideColumns':
        return protection === null;
      default:
        // The rest write to the selected cells
        return protection === null || this._selectionHasUnlockedCell();
    }
  }

  private _refuseReadOnly(): false {
    this._modeAnnouncement = this._t('readOnly');
    return false;
  }

  private _changeStructureAtSelection(axis: 'row' | 'col', kind: 'insert' | 'delete', after = false): boolean {
    if (this._pasteInProgress) return false;
    if (this.readOnly) return this._refuseReadOnly();
    if (!this._readyForCommand()) return false;
    if (this._refuseOnProtectedSheet(structureRefusal(kind, axis))) return false;
    const { start, end } = this._selection.range;
    const first = axis === 'row' ? start.row : start.col;
    const last = axis === 'row' ? end.row : end.col;
    const count = last - first + 1;
    return this._changeStructure({ axis, kind, index: after ? last + 1 : first, count }, 'user', { after });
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
    checkRuleCount(this._cfRules.length + 1, 'addConditionalFormat');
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
    const next = moveRule(this._cfRules, id, index);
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
    checkRuleCount(next.length, 'setConditionalFormats');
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
        : this._t(result === 'full' ? 'cfTooMany' : 'cfCancelled');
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
    this._dialogs.begin();
    await this._cfManager.open();
    return true;
  }

  /**
   * Close the rule manager.
   *
   * @param focusCell - Return focus to the active cell. Default: true
   */
  closeConditionalFormatManager(focusCell = true): void {
    this._cfManager.close(focusCell);
  }

  // ─── Format Internals ────────────────────────────────

  private readonly _formats: FormatCommands = new FormatCommands(this._createFormatHost());

  private _createFormatHost(): FormatHost {
    // eslint-disable-next-line @typescript-eslint/no-this-alias
    const grid = this;
    return {
      get cells() { return grid._internalData; },
      get range() { return grid._selection.range; },
      get active() { return grid._activeAnchor; },
      get rows() { return grid._dataRows; },
      get cols() { return grid._dataCols; },
      get merges() { return grid._merges; },
      isLocked: (key) => grid._isCellLocked(key),
      finish: () => grid.flush(),
      commit(deltas, source) {
        const selection = grid._snapshotSelection();
        const batch: CommandBatch = { deltas, selectionBefore: selection, selectionAfter: selection, operation: 'format' };
        if (source === 'user') grid._executeUserBatch(batch);
        else grid._commitBatch(batch, source);
      },
      setUnlocked: (range, unlocked) => grid.setCellsUnlocked(range, unlocked),
      allowed: (detail) =>
        grid.dispatchEvent(new CustomEvent<FormatChangeDetail>('before-format-change', { detail, bubbles: true, composed: true, cancelable: true })),
      changed: (detail) => grid._dispatchFormatChange(detail),
      skipped: (count) => grid._announceSkipped(count, []),
    };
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
    checkRule(rule, this.rows, this.cols, method);
    return rule;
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
  ): RulesOutcome {
    const before = this._cfRules;
    if (conditionalRulesEqual(before, next)) return 'unchanged';

    if (source === 'user') {
      if (tooManyRules(next.length)) return 'full';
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

  // ─── Data Sync ──────────────────────────────────────

  private _syncData(): void {
    const oldData = this._internalData;
    const { data: newData, changedKeys } = incomingCells(oldData, this.data);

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
    if (this.data === this._lastSyncedDataRef) return;
    if (isStorableData(this.data, this._activeState.local)) this._syncData();
    else this._lastSyncedDataRef = this.data;
  }

  /**
   * Tell the engine the grid's size, which bounds spills and whole-column
   * references. Returns whether it changed.
   */
  private _syncEngineSize(): boolean {
    const resized = this._formulaEngine.setSheetSize(sheetSize(this.rows, 'rows'), sheetSize(this.cols, 'cols'));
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
    this._names.invalidate();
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

  private readonly _mergeMemo = new MergeMemo();

  /** The merged cells of the sheet shown. The active cell is the first visible one of a merge; what is read and written is its anchor's. */
  private get _merges(): MergeIndex {
    return this._mergeMemo.get(this._activeState.objects.merges, () => this._rowAxis, () => this._colAxis);
  }

  /** The cell that has the content of the active one. */
  private get _activeAnchor(): CellCoord {
    return this._merges.anchorOf(this._selection.activeCell);
  }

  /** Whether a range is one cell to the user. */
  private _isOneCell({ start, end }: SelectionRange): boolean {
    return (start.row === end.row && start.col === end.col) || this._merges.isOneMerge({ start, end });
  }

  /** The selection to what works on cells: merged ones alone are their anchor. */
  private get _selectedCells(): SelectionRange {
    const { range } = this._selection;
    return this._merges.isOneMerge(range) ? { start: { ...range.start }, end: { ...range.start } } : range;
  }

  /** The key of the cell that has the content of a cell. */
  private _contentKey(row: number, col: number): string {
    const cell = this._merges.anchorOf({ row, col });
    return cellKey(cell.row, cell.col);
  }

  private _getCell(row: number, col: number): CellData | undefined {
    return this._internalData.get(this._contentKey(row, col));
  }

  /** The text a cell shows the reader (localised; `displayValue` stays canonical). */
  private _getCellDisplay(row: number, col: number): string {
    const key = this._contentKey(row, col);
    return this._shownText(key, this._internalData.get(key));
  }

  /** `_getCellDisplay()` for those who hear it: with the minus that a color or brackets stand for. */
  private _saidText({ row, col }: CellCoord): string {
    const key = this._contentKey(row, col);
    return this._texts.said(key, this._internalData.get(key));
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

  private _createTextHost(): TextHost {
    // eslint-disable-next-line @typescript-eslint/no-this-alias
    const grid = this;
    return {
      get engine() { return grid._formulaEngine; },
      get l10n() { return grid._l10n; },
      get locale() { return grid._loc; },
      get overflowNumbers() { return grid.overflowNumbers; },
      get probe() { return grid._probe; },
    };
  }

  /**
   * What `cell` shows the reader: its canonical `displayValue`, or with a
   * locale, its numbers, dates and values in that locale (`1.234,5`, `%15`).
   * Every place that shows a cell's value to the user goes through here.
   */
  private _shownText(key: string, cell: CellData | undefined, sheet?: string): string {
    return this._texts.shown(key, cell, sheet);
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
    const { row, col } = this._activeAnchor;
    return cellKey(row, col);
  }

  private _getActiveCellRef(): string {
    return coordToRef(this._activeAnchor);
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

  /**
   * The active cell holds the focus, so it must be on a row and in a column
   * that are shown. Returns whether it moved. With `keepRange`, it moves
   * within the selection when anything of that is shown.
   */
  private _leaveHidden(keepRange = false): boolean {
    const { row, col } = this._selection.activeCell;
    if (!this._rowAxis.isHidden(row) && !this._colAxis.isHidden(col)) return false;
    if (keepRange) {
      const { start, end } = this._selection.range;
      const active = { row: this._rowAxis.nearestIn(row, start.row, end.row), col: this._colAxis.nearestIn(col, start.col, end.col) };
      if (active.row >= 0 && active.col >= 0) {
        this._selection.setSelection(this._selection.anchor, this._selection.head, active);
        return true;
      }
    }
    const cell = { row: this._rowAxis.nearest(row), col: this._colAxis.nearest(col) };
    this._selection.setSelection(cell, cell, null);
    return true;
  }

  private _restoreSelection(snapshot: SelectionSnapshot, beforeNotify?: () => void, focus = true): void {
    // One from outside, or the user's own from before: what is selected now stays
    const stays = this._served?.follow;
    if (!stays) this._selection.setSelection(snapshot.anchor, snapshot.head, snapshot.active);
    const left = this._leaveHidden();
    beforeNotify?.();
    if (!stays || left) this._dispatchSelectionChange();
    if (stays) return;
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
    // Moving the focus out of an open editor would commit what is typed so far
    if (this._served || this._isEditing) return;
    this.updateComplete.then(() => {
      if (!this._focusLeaving && !this._focusedOutside()) this._focusActiveCell();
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

  private _runProgressive(whole: CommandBatch): Promise<void> {
    const { rest, steps } = this._divertEdit(whole);
    const batch = rest ?? { ...whole, deltas: [] };
    const { deltas } = batch;
    const sheetId = (batch.sheetId = this._activeSheetId);
    const generation = this._generationOf(sheetId);
    // Stage mixed batches off-grid. A render between frames must never see
    // new inputs beside uncalculated formulas. Literal-only fills stay progressive.
    const staged: GridData | undefined = deltas.some((d) => d.after.startsWith('=')) ? new Map() : undefined;
    const at = this._selectionAt();
    this._pasteInProgress = true;
    this._progressive = new Progressive({
      size: deltas.length,
      chunk: Y11nSpreadsheet.PASTE_CHUNK_SIZE,
      // The data was replaced between frames: the rest of this batch (and
      // its history entry) would apply to cells it was never built for
      valid: () => generation === this._generationOf(sheetId),
      apply: (from, to) => {
        this._mutationCount++;
        const chunk = deltas.slice(from, to);
        for (const delta of chunk) {
          this._applyRawValueByString(delta.id, delta.after, this._activeState, staged);
          if ('formatAfter' in delta) this._applyCellFormat(delta.id, delta.formatAfter, this._activeState, staged);
        }
        if (staged) return;
        // Frames drawn before the batch is finalized must not show stale conditional formats
        this._contentChanged(chunk.map((d) => d.id));
        if (to < deltas.length) this.requestUpdate();
      },
      end: (made) => {
        const count = this._transactionCount;
        try {
          for (const { id } of made && staged ? deltas : []) {
            const cell = staged!.get(id);
            if (cell) this._internalData.set(id, cell);
            else this._internalData.delete(id);
          }
          // The user went on elsewhere meanwhile, and may be typing there
          const moved = at !== this._selectionAt() || !!this._openText();
          if (made) this._finalizeBatch(moved ? { ...batch, selectionAfter: this._snapshotSelection() } : batch, 'user', 'after', !moved);
          this._tagBatch(batch, count);
          if (made && rest) this._pushHistory(batch, generation);
        } finally {
          this._pasteInProgress = false;
          this._progressive = null;
          if (made) this._afterUserEdit(rest, steps);
          // Remote changes that arrived meanwhile
          this._flushRemoteQueue();
          // A formula bar commit made meanwhile
          const waiting = this._barCommitAfterPaste;
          this._barCommitAfterPaste = null;
          if (waiting && !this._applyFormulaBarCommit(waiting)) this._formulaBar?.resetDraft();
        }
      },
    });
    return this._progressive?.done ?? Promise.resolve();
  }

  /**
   * Record a batch for undo, unless the data was replaced (which clears the
   * history) since `generation` was captured, before the batch was applied.
   */
  private _pushHistory(batch: CommandBatch, generation: number): void {
    batch.sheetId ??= this._activeSheetId;
    if (generation !== this._generationOf(batch.sheetId)) return;
    const { confirms } = this._served ?? {};
    batch.n = confirms ?? ++this._recorded;
    this._undoStack.push(batch);
    // What was undone while rows or columns waited can still be redone after them
    this._redoStack = confirms !== undefined && (batch.structure || batch.sort) ? this._redoStack.filter((b) => b.n! > confirms) : [];
    if (this._undoStack.length > this._maxHistory) {
      this._undoStack.shift();
    }
    // `history-change` is fired from updated()
    this.requestUpdate();
  }

  @sendsFirst
  private _finalizeBatch(
    batch: CommandBatch,
    source: ChangeSource,
    valueSide: 'before' | 'after',
    focus = source !== 'programmatic' || !this._openText()
  ): void {
    // Both recalculate and selection-change listeners must see the final selection and results.
    const selection = valueSide === 'after' ? batch.selectionAfter : batch.selectionBefore;
    this._restoreSelection(selection, () => this._recalcAffected(batch.deltas.map((d) => d.id)), focus);
    const state = this._activeState;
    if (this._emitsFor(state, source)) {
      const other = valueSide === 'after' ? 'before' : 'after';
      this._emit(cellOps(batch, valueSide, state.uid), source, cellOps(batch, other, state.uid));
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

  /** Whether a change of a sheet is emitted: not a remote one, and not one of a local sheet's content. */
  private _emitsFor(state: SheetState, source: string): boolean {
    return source !== 'remote' && !state.local && this._sending;
  }

  /** Not while a command runs, whose operations go out as one transaction afterwards, or for a confirmed proposal, which has gone out. */
  private get _sending(): boolean {
    return !this._heldEvents || this._served?.sends === true;
  }

  /** Fire `operation` for a change made here (never for a remote one). */
  private _emit(ops: Operation[], source: TransactionSource, inverse?: Operation[]): void {
    if (ops.length === 0 || source === 'remote' || !this._sending) return;
    this._proposal?.newer.push(...ops.filter((op) => !isSequenced(op)));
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

  @sendsFirst
  private _applyBatch(batch: CommandBatch, source: ChangeSource): void {
    // Column widths and filters are views, not data: they must not make pending writes look stale
    if (!this._isViewBatch(batch)) this._mutationCount++;
    const state = this._sheets.find((s) => s.id === batch.sheetId);
    if (batch.structure) {
      this._applyStructureBatch(batch, 'after', source, state);
      return;
    }
    if (batch.sort) {
      this._applySortBatch(batch, 'after', source, state);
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

  @sendsFirst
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

  /** What to say after clearing or filling cells that are hidden by hand: nobody saw them change. */
  private _hiddenAmong({ operation, deltas }: CommandBatch): string {
    if (operation !== 'clear' && operation !== 'fill') return '';
    const hidden = deltas.filter(({ id }) => {
      const { row, col } = parseKey(id);
      return this._rowAxis.isHidden(row) || this._colAxis.isHidden(col);
    }).length;
    const { clearedHidden, filledHidden } = this._l10n.strings.sizes;
    return hidden === 0 ? '' : this._l10n.t(operation === 'clear' ? clearedHidden : filledHidden, { count: deltas.length, hidden });
  }

  /** `along` is made with it, as one undo step */
  private _executeUserBatch(batch: CommandBatch, along: readonly Command[] = []): void {
    const { rest, steps } = this._divertEdit(batch);
    if (along.length > 0) this._runWithCells(rest, along);
    else if (rest) this._commitBatch(rest, 'user');
    this._afterUserEdit(rest, steps);
  }

  /** Make commands, with checked cells of the sheet shown, in one step. */
  private _runWithCells(batch: CommandBatch | null, along: readonly Command[], operation = batch?.operation): boolean {
    const state = this._activeState;
    const cells = batch ? cellOps(batch, 'after', state.uid) : [];
    const plan = (view: WorkbookView) => {
      const ops = [...cells, ...along.flatMap((command) => command.plan(view) ?? [])];
      return ops.length > 0 ? ops : null;
    };
    return this._runCommand({ command: { sheet: state.uid, plan }, source: 'user', vetted: true, operation });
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
    this._statusNote = rest ? this._hiddenAmong(rest) : '';
    // With what was left out, when that was said
    const left = this._modeAnnouncement === this._skipped ? this._skipped : '';
    if (this._statusNote) this._modeAnnouncement = [left, this._statusNote].filter(Boolean).join('. ');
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
  private _refuseOnProtectedSheet(what: keyof GridStrings, state = this._activeState): boolean {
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

  private _protectedSheetOf(batch: CommandBatch): SheetState | null {
    const state = batch.sheetId === undefined ? this._activeState : this._sheets.find((s) => s.id === batch.sheetId);
    if (!state) return null;
    return protectedSheetOf(batch, state, this._sheets, { isLocked: (on, key) => this._isLockedOn(on, key), stored: (on) => this._sheetCells(on).size });
  }

  /**
   * Whether the selection has a cell the user can change, leaving out rows
   * hidden by the filter (which user changes skip). Only stored cells can be
   * unlocked, or read-only on a sheet that isn't protected, so a selection
   * larger than the stored cells is checked through those.
   */
  private _selectionHasUnlockedCell(): boolean {
    const { start, end } = this._selection.range;
    if (this._merges.isOneMerge({ start, end })) return !this._isCellLocked(this._getActiveCellKey());
    const area = (end.row - start.row + 1) * (end.col - start.col + 1);
    if (area > this._internalData.size) {
      if (this._activeState.protection === null) return true;
      for (const [key, cell] of this._internalData) {
        if (cell.unlocked !== true || cell.readOnly) continue;
        const { row, col } = parseKey(key);
        if (row >= start.row && row <= end.row && col >= start.col && col <= end.col && !this._dataRows.isHidden(row)) {
          return true;
        }
      }
      return false;
    }
    for (const r of this._unfilteredRows(start.row, end.row)) {
      for (let c = start.col; c <= end.col; c++) {
        if (!this._isCellLocked(cellKey(r, c))) return true;
      }
    }
    return false;
  }

  /** Refuse a user filter change on a protected sheet that does not allow filtering, saying so. */
  private _refuseFilter(state = this._activeState): boolean {
    return state.protection?.allowFilter === false && this._refuseOnProtectedSheet('cannotFilter', state);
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
    if (state.id === this._activeSheetId && state.protection?.allowFilter === false) this._dialogs.outdated(this._filterMenu);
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

  /** What the last user change left out, as it was said */
  private _skipped = '';

  private _announceSkipped(locked: number, errors: ValidationErrorDetail['errors'], kept: InputProblem[] = [], left = ''): void {
    const parts = left ? [left] : [];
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
    if (kept.length > 0) parts.push(this._keptText(kept));
    this._skipped = parts.join('. ');
    if (parts.length > 0) this._modeAnnouncement = this._skipped;
  }

  /** What is said of values that were kept though they break a rule. */
  private _keptText([first, ...others]: InputProblem[]): string {
    const { validation } = this._l10n.strings;
    const message = problemText(first, this._l10n);
    return this._l10n.t(others.length > 0 ? validation.keptSeveral : validation.kept, { count: others.length + 1, message });
  }

  /**
   * Prepare a user batch for applying: drop read-only cells and values that
   * validation rejects, then fire the cancelable `before-change` event
   * and apply the host's rewrites. Returns null when nothing is left to apply.
   */
  private _vetUserBatch(
    batch: CommandBatch,
    options: { validate?: boolean; validatedCell?: string; along?: readonly Command[]; left?: string } = {}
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
    const free = batch.deltas.filter((d) => !this._isCellLocked(d.id));
    const { passed, errors, kept } = validate ? this._input.check(free, options.along, options.validatedCell) : { passed: free, errors: [], kept: [] };
    let deltas = passed;

    if (errors.length > 0) this._dispatchValidationError({ errors, operation: batch.operation });
    this._announceSkipped(batch.deltas.length - free.length, errors, kept, options.left);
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
        if (after !== d.after && isTooLong(after, d.id)) return [];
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
  private _changeStructure(change: StructureChange, source: 'user' | 'programmatic', { after = false, named = false, done }: StructureOptions = {}): boolean {
    const { axis, kind, index, count } = change;
    const size = axis === 'row' ? this.rows : this.cols;
    const noun = axis === 'row' ? 'row' : 'column';
    if (!Number.isInteger(index) || !Number.isInteger(count) || index < 0 || count < 1) {
      throw new RangeError(`${kind} ${noun}s: index must be a non-negative integer and count a positive integer`);
    }
    if (kind === 'insert' ? index > size : index + count > size) {
      throw new RangeError(`${kind} ${noun}s: ${index}+${count} is outside the grid (${size} ${noun}s)`);
    }
    if (kind === 'delete' && count >= size && source === 'user') {
      this._modeAnnouncement = this._t(axis === 'row' ? 'cannotDeleteEveryRow' : 'cannotDeleteEveryColumn');
      return false;
    }
    if (kind === 'delete' && count >= size) {
      throw new RangeError(`delete ${noun}s: at least one ${noun} must remain`);
    }
    if (kind === 'insert' && sheetSize(size + count, axis === 'row' ? 'rows' : 'cols') !== size + count) {
      if (source === 'programmatic') throw new RangeError(`insert ${noun}s: the sheet can't have more ${noun}s`);
      this._modeAnnouncement = this._t(axis === 'row' ? 'noMoreRows' : 'noMoreColumns');
      return false;
    }
    if (this._pasteInProgress) return false;
    // Import a pending data assignment first, so the edit commits into it
    this._syncPendingData();
    // Not one begun since the change was asked for
    if (this._isEditing && !this._late) this._commitEdit();

    if (source === 'user') {
      // It can have become so while this waited
      if (this.readOnly) return this._refuseReadOnly();
      if (this._refuseOnProtectedSheet(structureRefusal(kind, axis))) return false;
      if (this._proposal) {
        const run = ({ range: { start, end } }: Cells) => {
          const [first, last] = axis === 'row' ? [start.row, end.row] : [start.col, end.col];
          return this._changeStructure({ axis, kind, index: after ? last + 1 : first, count: named ? count : last - first + 1 }, 'user', { after, named, done });
        };
        const line = after ? index - 1 : index;
        const at = axis === 'row' ? { start: { row: line, col: 0 }, end: { row: line, col: 0 } } : { start: { row: 0, col: line }, end: { row: 0, col: line } };
        return this._later({ action: 'actionStructure', deletes: kind === 'delete', run }, named ? at : undefined);
      }
      if (kind === 'delete' && this._hasLockedCellIn(change)) {
        this._modeAnnouncement = this._t(axis === 'row' ? 'deleteRowsReadOnly' : 'deleteColumnsReadOnly');
        return false;
      }
      if (kind === 'delete' && axis === 'row' && this._unfilteredRows(index, index + count - 1).length < count) {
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

    if (source === 'user' && (this.collaborative || this._late)) {
      // Sequenced: applied when the server confirms it (`confirmTransaction()`)
      return this._propose({ kind: 'structure', sheet: this._activeSheetId, change: { axis, kind, index, count }, after, named, done });
    }
    this._commitBatch(this._structureBatch(change, this._activeState, this._snapshotSelection()), source);
    if (source === 'user') this._afterStructure(change, done);
    return true;
  }

  /** After the user's row or column change: say it, and let what is on the sheet follow (a table fills its new rows). */
  private _afterStructure(change: StructureChange, done?: () => void, state = this._activeState): void {
    this._modeAnnouncement = structureText(change, (key, params) => this._t(key, params));
    this._runSteps(this._extensions.restructured(change, this._view.sheet(state.uid)!));
    done?.();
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
      selectionAfter: remapSelection(selectionBefore, rowsBefore, colsBefore, rowsAfter, colsAfter),
      operation: structureOperation(kind, axis),
      structure: {
        change,
        cells: structureCells(change, this._sheetCells(state), state.name),
        rowsBefore,
        colsBefore,
        rowsAfter,
        colsAfter,
        colWidths: this._computeStructureWidths(change, state),
        ...movedLines(state, change, axis === 'row' ? rowsBefore : colsBefore),
      },
    };
    const rules = this._sheetRules(state);
    const rulesAfter = adjustRulesForStructureChange(rules, change, state.name);
    if (rulesAfter !== rules) batch.conditional = { before: rules, after: rulesAfter };
    this._addCrossSheetStructure(batch.structure!, state);
    const objects = batch.structure!.objects?.find((o) => o.sheetId === state.id);
    const { filters, objects: { tables } } = state;
    if (filters.length > 0) batch.filter = { before: filters, after: moveFilters(filters, change, tables, objects?.after.tables ?? tables) };
    if (objects) {
      const { cells } = batch.structure!;
      const now = this._sheetCells(state);
      const after = (row: number, col: number) => storedCell(now.get(cellKey(row, col - (col >= change.index ? change.count : 0))));
      for (const { row, col, rawValue } of insertedHeaders(objects.after.tables, change, after)) {
        const id = cellKey(row, col);
        const cell: CellData = { rawValue, displayValue: rawValue, type: 'text' };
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
        .map((c) => ({ col: c, width: to.get(c) ?? this._lineSize.width }));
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
    const linesBefore: SheetLines = { ...state };
    if (structure.rowHeights) state.rowHeights = structure.rowHeights[side];
    if (structure.hidden) state[structure.hidden.axis === 'row' ? 'hiddenRows' : 'hiddenCols'] = structure.hidden[side];
    const filtersBefore = state.filters;
    if (batch.filter) {
      this._setSheetFilters(state, batch.filter[side]);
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
    const op: StructureOperation = { type: 'structure', sheet: state.uid, ...applied };
    this._moveOpenText(op);
    this._dialogs.move(op, () => this._happened(op), batch.n);
    this._followWaiting(state, { change: applied });
    if (this._served?.follow || !shown || this._dialogs.isOpen) this._followStructure(state, selection, applied, rowsWere, colsWere);
    else this._restoreSelection(side === 'after' ? batch.selectionAfter : batch.selectionBefore);
    this._dialogs.follow(this._movedText(op));
    if (workbookBefore) {
      this._emitStructural(workbookBefore, op, source);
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
    this._reportFilters(state, filtersBefore, source);
    this._reportLines(state, linesBefore, source);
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
   * was on (a deleted one goes to the row or column that took its place, or
   * at the end of a selection to the one before it, so that nothing more is
   * selected), and one of whole rows or columns stays whole. The focus is left alone.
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
    const isLast = (p: number) => p === Math.max(...ends) && Math.min(...ends) < change.index;
    const move = (p: number) => Math.max(0, Math.min(shiftIndex(p, change) ?? change.index - (isLast(p) ? 1 : 0), size - 1));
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
    const same = JSON.stringify(next) === JSON.stringify(snapshot);
    if (!same) this._selection.setSelection(next.anchor, next.head, next.active);
    // What came to be where the selection still is can be hidden
    if (this._leaveHidden() || !same) this._dispatchSelectionChange();
  }

  // ─── Sorting ────────────────────────────────────────

  private _sortRange(spec: Omit<SortDetail, 'source'>, source: 'user' | 'programmatic'): boolean {
    if (this._pasteInProgress) return false;
    this._syncPendingData();
    if (this._isEditing && !this._late) this._commitEdit();
    if (source === 'user' && this.readOnly) return this._refuseReadOnly();

    const { range, hasHeader } = spec;
    const first = range.start.row + (hasHeader ? 1 : 0);
    // Hidden rows stay where they are, by a filter or by hand: only the visible rows are sorted
    const targets = this._rowAxis.visibleBetween(first, range.end.row);
    const blocker = sortBlocker(this._merges, { start: { row: first, col: range.start.col }, end: range.end });
    if (blocker) {
      if (source === 'user') this._modeAnnouncement = this._mergeCells.says('sortBlocked', blocker);
      return false;
    }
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
      const event = new CustomEvent<SortDetail>('before-sort', {
        // A copy, so a listener that mutates the detail can't change what is sorted
        detail: { ...copiedSort(spec), source },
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

    if (source === 'user' && (this.collaborative || this._late)) {
      return this._propose({ kind: 'sort', sheet: this._activeSheetId, spec: copiedSort(spec), targets, order });
    }
    const cells = sortCells(order, targets, range.start.col, range.end.col, this._sheetCells(this._activeState));
    const selection = this._snapshotSelection();
    const batch: CommandBatch = {
      deltas: [],
      selectionBefore: selection,
      selectionAfter: selection,
      operation: 'sort',
      sort: { detail: copiedSort(spec), cells, targets, order },
    };
    this._commitBatch(batch, source);
    if (source === 'user') this._modeAnnouncement = sortText(spec, skipped, (key, params) => this._t(key, params));
    return true;
  }

  /** Source row for each of the `targets` rows, in sorted order. Text in the reader's order (their locale's collator). */
  private _computeSortOrder(targets: number[], keys: SortDetail['keys']): number[] {
    return sortedOrder(targets, keys, (key) => this._cfValue(key), this._userTextOrder());
  }

  /** The number behind a number cell, whose display may be formatted. */
  private _sortNumber(key: string, cell: CellData, sheet?: string): number {
    return numberFormatOf(this._formulaEngine, key, cell, sheet) ? plainNumber(this._formulaEngine, key, cell, sheet) : Number(cell.displayValue);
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
    const { targets, order, detail: { range } } = sort;
    // Undone: each row's content goes back where it came from
    const rows = side === 'before' ? orderBack(order, targets) : order;
    const data = this._sheetCells(state);
    for (const cell of sort.cells) {
      const value = side === 'after' ? cell.after : cell.before;
      if (value) {
        data.set(cell.id, cloneCell(value));
      } else {
        data.delete(cell.id);
      }
    }

    // Comments and rules on single cells go with what is in them
    this._setSheetObjects(state, permuteSheetObjects(state.objects, { range, targets, order: rows }), source);

    const ids = sort.cells.map((cell) => cell.id);
    if (shown) {
      this._lastSyncedDataRef = this.data;
      this._formulaEngine.updateData(this._internalData, ids);
      this._recalcAffected(ids);
      this._applyNumberFormatsToKeys(new Set(ids));
      // One from outside moves content under the selection, which stays where it is
      this._restoreSelection(side === 'after' ? batch.selectionAfter : batch.selectionBefore);
    } else {
      this._formulaEngine.updateData(data, ids, state.name);
      this._recalcAffectedOn(state, ids);
    }
    const op: SortOperation = { type: 'sort', sheet: state.uid, ...copiedSort(sort.detail), targets: [...targets], order: [...rows] };
    this._moveOpenText(op);
    this._followPlaces(op, batch.n);
    this._followWaiting(state, { sort: op });
    const served = this._served;
    // Selected while the user's own sort waited, with the server's answer at once it would have been the same content
    if (shown && served?.own && served.follow && !served.typing && !this._dialogs.isOpen) {
      const now = sortedRange(this._selection.range, op);
      const { row, col } = this._selection.activeCell;
      const active = now && sortedRange({ start: { row, col }, end: { row, col } }, op);
      if (active) this._selection.setSelection(now!.start, now!.end, active.start);
    }
    if (workbookBefore) this._emitStructural(workbookBefore, op, source);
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
    this._dispatchSortChange({ ...copiedSort(sort.detail), source });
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

  // ─── Filtering ──────────────────────────────────────

  /** Normalize a range given to an API method; throws if it isn't inside the grid. */
  private _normalizeRange(range: SelectionRange, method: string, rows = this.rows, cols = this.cols): SelectionRange {
    return checkedRange(range, rows, cols, method);
  }

  private readonly _filterCommands: FilterCommands = new FilterCommands(this._createFilterHost());

  /** @param other - The sheet whose filters they are, instead of the one shown */
  private _createFilterHost(other?: SheetState): FilterHost {
    // eslint-disable-next-line @typescript-eslint/no-this-alias
    const grid = this;
    const on = () => other ?? grid._activeState;
    return {
      sheet: other?.name,
      get filters() { return on().filters; },
      get tables() { return on().objects.tables; },
      get cells() { return grid._sheetCells(on()); },
      get rows() { return grid._sheetRows(on()); },
      get active() { return grid._selection.activeCell; },
      get range() { return grid._selectedCells; },
      get busy() { return grid._formulaEngine.hasBusyCells; },
      isFilled: (row, col) => grid._isCellFilled(row, col),
      distinct: (cells) => grid._distinctValues(cells, on()),
      blockAround: (cell) => grid._extensions.dataRegion(cell) ?? grid._currentRegion(cell.row, cell.col),
      clipped: (range) => clipToData(range, grid._selection.activeCell, grid._internalData),
      t: (key, params) => grid._t(key, params),
      announce: (text) => void (grid._modeAnnouncement = text),
      refuse: () => grid._refuseFilter(on()),
      get locked() { return on().protection?.allowFilter === false; },
      settle() {
        if (grid._pasteInProgress) return false;
        grid._syncPendingData();
        if (grid._isEditing && !grid._late) grid._commitEdit();
        return true;
      },
      revision: () => `${grid._mutationCount}:${grid._filterRevision}:${grid.data === grid._lastSyncedDataRef}`,
      allowed: (detail) =>
        grid.dispatchEvent(new CustomEvent<FilterChangeDetail>('before-filter', { detail, bubbles: true, composed: true, cancelable: true })),
      commit(before, after, source) {
        const selectionBefore = grid._snapshotSelection();
        if (other) {
          const batch: CommandBatch = { sheetId: other.id, shows: grid._activeSheetId, deltas: [], selectionBefore, selectionAfter: selectionBefore, operation: 'format', filter: { before, after } };
          return grid._commitBatch(batch, source);
        }
        let selectionAfter = selectionBefore;
        const active = grid._selection.activeCell;
        const rows = grid._rowAxisWith(after);
        if (rows.isHidden(active.row)) {
          // The active cell's row is about to hide: move to the nearest visible row
          const cell = { row: rows.nearest(active.row), col: active.col };
          selectionAfter = { anchor: { ...cell }, head: { ...cell }, active: null };
        }
        // `operation` is never reported for filter batches: they fire filter-change, not data-change
        grid._commitBatch({ deltas: [], selectionBefore, selectionAfter, operation: 'format', filter: { before, after } }, source);
      },
    };
  }

  /** Say what was undone or redone. */
  private _sayStep(step: 'undo' | 'redo', what: string): void {
    this._modeAnnouncement = this._t(step === 'undo' ? 'undone' : 'redone', { what });
    this._slicers.undone(this._modeAnnouncement);
  }

  private _applyFilterBatch(batch: CommandBatch, side: 'before' | 'after', source: ChangeSource): void {
    const hadFocus = this._gridHasFocus();
    const state = this._sheets.find((s) => s.id === batch.sheetId) ?? this._activeState;
    const shown = this._isShown(state);
    const previous = state.filters;
    const { before, after } = batch.filter!;
    const evaluate = (range: SelectionRange, criteria: FilterState['criteria']) => filteredRows(this._sheetCells(state), this._sheetRows(state), range, criteria);
    this._setSheetFilters(state, stepFilters(previous, side === 'after' ? before : after, side === 'after' ? after : before, state.objects.tables, evaluate));
    let changes: Map<string, Set<string>> | undefined;
    if (hiddenByFilters(previous) || hiddenByFilters(state.filters) || this._formulaEngine.hasBusyCells) {
      // Conditional rules and defined names can call SUBTOTAL even when no stored formula does.
      this._contentChanged([]);
      this._names.invalidate();
      if (this._budgeted(() => this._formulaEngine.recalculateFilters([state.name]))) {
        this._formatChangedCells();
        changes = this._formulaEngine.changes;
      }
    }
    this._dialogs.outdated(this._filterMenu);
    const selection = side === 'after' ? batch.selectionAfter : batch.selectionBefore;
    // In a slicer the focus and the view stay where they are
    const cells = !this._extensions.holdsFocus();
    if (source === 'undo' || source === 'redo') {
      this._restoreSelection(selection, undefined, cells);
      this._sayStep(source, this._l10n.t(this._l10n.strings.slicers.filterOn, { sheet: state.name }));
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
      if (source === 'user' && shown && cells) {
        const { row, col } = this._selection.activeCell;
        this._ensureCellVisible(row, col);
      }
    });
    this._reportFilters(state, previous, source);
  }

  /** Fire `filter-change` for each filter of a sheet that is another than before. Those of a sheet that isn't shown only a slicer changes. */
  private _reportFilters(state: SheetState, before: FilterList, source: ChangeSource): void {
    const sheet = this._isShown(state) ? undefined : state.name;
    for (const { table, after } of filterChanges(before, state.filters)) this._dispatchFilterChange(filterDetail(after, table, source, sheet));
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

  /** The values of a column to choose from: those of the rows that pass the other columns' criteria. */
  private _columnValues(filter: FilterState, col: number): ColumnValues {
    return this._distinctValues(this._filterCommands.choices(filter, col), this._activeState);
  }

  private _distinctValues(cells: Iterable<{ key: string; cell: CellData | undefined }>, state: SheetState): ColumnValues {
    const sheet = this._isShown(state) ? undefined : state.name;
    return distinctValues(cells, {
      locale: this._loc,
      sortValue: (key, cell) => sortValueOf(cell, (c) => this._sortNumber(key, c, sheet)),
      shownText: (key, cell) => this._shownText(key, cell, sheet),
      order: this._userTextOrder(),
    });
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
    for (const r of this._unfilteredRows(range.start.row, range.end.row)) {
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
        this._modeAnnouncement = this._t('editingList', { ref: this._getActiveCellRef() });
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
    for (const r of this._unfilteredRows(range.start.row, Math.min(range.end.row, this.rows - 1))) {
      for (let c = range.start.col; c <= Math.min(range.end.col, this.cols - 1); c++) {
        const id = cellKey(r, c);
        const value = listConversion(this._internalData.get(id)?.rawValue ?? '', toList);
        if (value !== null) updates.push({ id, value });
      }
    }
    const selection = this._snapshotSelection();
    let batch = this._buildCommandBatch(updates, 'edit', selection, selection);
    if (batch && source === 'user') batch = this._vetUserBatch(batch);
    if (!batch) {
      if (source === 'user') this._modeAnnouncement = this._t(toList ? 'noTextToList' : 'noListsToText');
      return 0;
    }
    if (source === 'programmatic') checkWrites(batch.deltas, 'convertToList');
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

  /** What is said of a cell's rule: its limits, or the keys that open its list. */
  private _validationHint({ row, col }: CellCoord, offers?: boolean): string {
    return this._input.hint({ row, col }, () => (this._isFilterHeader(row, col) || this._getCell(row, col)?.array ? 'Alt+Shift+L' : 'Alt+Down'), offers);
  }

  private _activeValidationHint(): string {
    const cell = this._activeAnchor;
    return this.readOnly || this._isCellLocked(cellKey(cell.row, cell.col)) ? '' : this._validationHint(cell);
  }

  private _handleChoicePointerDown(e: PointerEvent): void {
    if (e.button !== 0) return;
    e.preventDefault();
    e.stopPropagation();
    const key = (e.currentTarget as HTMLElement).closest<HTMLElement>('.ls-cell')!.dataset.key!;
    if (this._choicePicker.key === key) {
      this._choicePicker.close(true);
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
    const choices = this._input.choicesAt(parseKey(key));
    if (this.readOnly) {
      this._modeAnnouncement = this._t('readOnly');
      return;
    }
    if (!choices || !this._canStartEdit(key)) return;
    this._filterMenu.close(false);
    this._valuesCard.close(false);
    if (!this._choicePicker.open(key, choices)) this._modeAnnouncement = this._l10n.t(this._l10n.strings.validation.emptyList);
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
    if (this._valuesCard.key === key) {
      this.closeCellValues(true);
      return;
    }
    if (this._isEditing) this._commitEdit();
    const coord = parseKey(key);
    this._selection.setSelection(coord, coord, null);
    this._dispatchSelectionChange();
    void this.showCellValues(key);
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
    const { row, col } = parseKey((e.currentTarget as HTMLElement).closest<HTMLElement>('.ls-cell')!.dataset.key!);
    const filter = filterHeaderAt(this._activeState.filters, row, col);
    if (!filter) return;
    if (this._filterMenu.isOpenFor(filter, col)) this._filterMenu.close(true);
    else void this.openFilterMenu(col, { table: filter.table });
  }

  /** Whether cell (row, col) is a header cell of the filter, with a filter button. */
  private _isFilterHeader(row: number, col: number): boolean {
    return filterHeaderAt(this._activeState.filters, row, col) !== undefined;
  }

  /** What cells show changed: those given, or any. Charts and conditional formats are worked out again. */
  private _contentChanged(keys?: Iterable<string>): void {
    this._cf.invalidate(keys);
    this._reading = this._formulaEngine.reader();
    this._fitter.invalidate(keys ? this._fitSheet : null, keys);
    this._contentRevision++;
  }

  // ─── Row and column geometry ────────────────────────

  /** Whether a row takes no space: a filter hides it, or the user did. */
  private _isRowHidden(row: number): boolean {
    return this._rowAxis.isHidden(row);
  }

  /** The size of a row and a column without one of their own; the headers always have the cells' size of the style sheet. */
  private get _lineSize(): { width: number; height: number } {
    const { defaultRowHeight, defaultColWidth } = this._activeState;
    const { width, height } = this._cellSize;
    return { width: defaultColWidth ?? width, height: defaultRowHeight ?? height };
  }

  /** Where the rows are; hidden ones take no height. */
  private get _rowAxis(): AxisLayout {
    return this._rowMemo.get(this._rowLines(this._activeState.filters));
  }

  private _stickyTop(row: number): string {
    return stickyTop(this._rowAxis, row, this._activeState.defaultRowHeight !== null);
  }

  /** Where the rows are with other filters. */
  private _rowAxisWith(filters: FilterList): AxisLayout {
    return new AxisLayout(this._rowLines(filters));
  }

  private _rowLines(filters: FilterList): AxisLines {
    const { rowHeights, hiddenRows } = this._activeState;
    const sizes = this.autoFitRows ? this._fitter.sizes(this._activeState, rowHeights) : rowHeights;
    const preview = this._resizePreview?.axis === 'row' ? this._resizePreview.lines : null;
    return { count: this.rows, size: this._lineSize.height, sizes, preview, hidden: [hiddenByFilters(filters), hiddenRows] };
  }

  private _axis(axis: Axis): AxisLayout {
    return axis === 'row' ? this._rowAxis : this._colAxis;
  }

  /**
   * Whether the grid stops at rows as it scrolls: only on a sheet where all
   * have the default height, since no stop suits a row taller than the view.
   * Decided from the cells, so it never changes while scrolling.
   */
  private get _rowsSnap(): boolean {
    return this._activeState.rowHeights.size === 0 && !(this.autoFitRows && this._fitter.hasTall(this._fitSheet));
  }

  /** The sheet shown, as its rows are fitted. */
  private get _fitSheet(): FitSheet {
    return {
      id: this._activeState,
      data: this._internalData,
      height: this._lineSize.height,
      cell: (row, col, stored) => {
        const merge = this._merges.mergeAt({ row, col });
        const place = merge ? merge.display : { row, col };
        // Merged rows share the height of their text in no particular way
        if (!place || this._colAxis.isHidden(place.col) || (merge && !mergedInRow(merge, row, col))) return null;
        const { cf, filter, choice, added, look, text, width } = this._inCell(place, cellKey(row, col), stored, merge);
        if (cf && conditionalHidesValue(cf)) return null;
        return {
          text: text.shown,
          width,
          classes: `${filter ? 'filter-header' : ''} ${choice ? 'choice-cell' : ''} ${added?.classes ?? ''}`,
          styles: { ...added?.style, ...cellStyles(stored.format, cf?.format, look) },
          beside: (cf?.icon ? 20 : 0) + (stored.array ? 20 : 0),
        };
      },
    };
  }

  /** Make the rows to be drawn as tall as the wrapped and large text in them needs. What is in view stays where it is. */
  private _fitRows(): void {
    if (!this.autoFitRows || !this._fitter.hasWork(this._fitSheet)) return;
    const { row, col } = this._selection.activeCell;
    const shown = scrollToShow(this._rowPane, row) === this._scrollTop && scrollToShow(this._colPane, col) === this._scrollLeft;
    let changed = false;
    // Others come into view when some turn out lower: a few rounds settle it
    for (let round = 0; round < 3; round++) {
      const before = this._rowPane;
      this._borders = borderGrid(this._internalData, before.axis, this._colAxis);
      if (!this._fitter.fit(this._fitSheet, this._getVisibleRange().rows)) break;
      changed = true;
      this._scrollWith(scrollAfterResize(before, this._rowAxis), this._scrollLeft);
    }
    // Rows above the active cell that grew would push it out of view
    if (changed && shown) {
      this.updateComplete.then(() => {
        const active = this._selection.activeCell;
        this._ensureCellVisible(active.row, active.col);
      });
    }
  }

  /** Go to a scroll position with the next render, when the grid has the size for it. */
  private _scrollWith(top: number, left: number): void {
    this._scrollShift.top += top - this._scrollTop;
    this._scrollShift.left += left - this._scrollLeft;
    this._scrollTop = top;
    this._scrollLeft = left;
  }

  /**
   * The rows and columns as copying, filling, clearing and formatting take
   * them: without the rows a filter hides, but with what was hidden by hand,
   * as in Excel. For everything else there are `_rowAxis` and `_colAxis`.
   */
  private get _dataRows(): AxisLayout {
    if (this._activeState.hiddenRows.length === 0) return this._rowAxis;
    return this._dataRowMemo.get({ count: this.rows, size: 1, hidden: [hiddenByFilters(this._activeState.filters)] });
  }

  private get _dataCols(): AxisLayout {
    return this._activeState.hiddenCols.length === 0 ? this._colAxis : this._dataColMemo.get({ count: this.cols, size: 1 });
  }

  /** Where the columns are, with the widths of a resize in progress. */
  private get _colAxis(): AxisLayout {
    const { hiddenCols } = this._activeState;
    const lines = { count: this.cols, size: this._lineSize.width, sizes: this._colWidths, preview: this._resizePreview?.axis === 'col' ? this._resizePreview.lines : null, hidden: [hiddenCols] };
    return this._colMemo.get(lines, this._colWidthsRevision);
  }

  /** The scrolled view on the rows and on the columns, for `grid/window.ts`. */
  private get _rowPane(): Pane {
    return {
      axis: this._rowAxis,
      scroll: this._scrollTop,
      view: this._grid?.clientHeight ?? 0,
      initial: this._lineSize.height * Y11nSpreadsheet.INITIAL_VIEW_ROWS,
      header: this._cellSize.height,
      frozen: this._frozenRowCount,
    };
  }

  private get _colPane(): Pane {
    return {
      axis: this._colAxis,
      scroll: this._scrollLeft,
      view: this._grid?.clientWidth ?? 0,
      initial: this._lineSize.width * Y11nSpreadsheet.INITIAL_VIEW_COLS,
      header: Y11nSpreadsheet.ROW_HEADER_WIDTH,
      frozen: this._frozenColCount,
    };
  }

  /** The rows from `from` to `to` (inclusive) that no filter hides, ascending. */
  private _unfilteredRows(from: number, to: number): number[] {
    return this._dataRows.visibleBetween(from, to);
  }

  /** The rows of a range that no filter hides, or undefined when that is all of them. */
  private _unfilteredRowsIn(range: SelectionRange): number[] | undefined {
    if (!hiddenByFilters(this._activeState.filters)) return undefined;
    const rows = this._unfilteredRows(range.start.row, range.end.row);
    return rows.length === range.end.row - range.start.row + 1 ? undefined : rows;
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
    // Leave at least two rows (one column) of scrolling area, when the grid has a size
    if (
      gridEl?.clientHeight &&
      (!canFreeze(this._rowPane, row) ||
        this._colAxis.start(col) > gridEl.clientWidth - Y11nSpreadsheet.ROW_HEADER_WIDTH - this._colWidth(col))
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
      'scroll-padding-top': this._stickyTop(this._frozenRowCount),
      'scroll-padding-left': stickyLeft(this._colAxis, this._frozenColCount),
    };
  }

  /** Classes marking a cell or header as frozen (pass -1 for a header's other axis). Merged cells have the freeze line where they end at it. */
  private _frozenClasses(row: number, col: number, merge: MergedCell | null = null): string {
    const classes: string[] = [];
    const add = (name: string, frozen: number, axis: AxisLayout, line: number, last = line) => {
      if (line < 0 || line >= frozen) return;
      classes.push(name);
      // Under the last frozen line that isn't hidden
      if (axis.toward(last, -1) === axis.toward(frozen - 1, -1)) classes.push(`${name}-edge`);
    };
    add('frozen-row', this._frozenRowCount, this._rowAxis, row, merge?.range.end.row);
    add('frozen-col', this._frozenColCount, this._colAxis, col, merge?.range.end.col);
    return classes.join(' ');
  }

  // ─── Column Widths ──────────────────────────────────

  private _colWidth(col: number): number {
    return this._colAxis.size(col);
  }

  private _clampWidth(width: number): number {
    return lineSize('col', width);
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
    return deltas.map((d) => ({ col: d.col, width: d[side] ?? this._lineSize.width }));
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
    const { start, end } = this._merges.spanOf({ row, col });
    return !!this._grid && isLineInView(this._colPane, start.col, end.col) && isLineInView(this._rowPane, start.row, end.row);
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

  /** Give columns a width as the user does, announced. */
  private _resizeUserColumns(cols: number[], width: number): void {
    this._announceWidths(cols, this._resizeColumns(cols.map((col) => ({ col, width })), 'user'));
  }

  /** Alt+Shift+Left/Right: resize the selected columns from the active column's width. */
  private _resizeSelectedColumns(delta: number): void {
    const { start, end } = this._selection.range;
    const active = this._selection.activeCell.col;
    const width = this._clampWidth(this._colWidth(active) + delta);
    const cols = Array.from({ length: end.col - start.col + 1 }, (_, i) => start.col + i);
    this._resizeUserColumns(cols, width);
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
    const widest = fitWidths(this._internalData, cols, this.rows, (key, cell) => this._shownText(key, cell), this._probe, this, this._merges);
    return Array.from(widest, ([col, width]) => ({ col, width: width === 0 ? null : this._clampWidth(width) }));
  }

  /** Dragging the edges of headers. */
  private readonly _resizer = new LineResizer({
    ready: () => this._readyForCommand(),
    size: (axis, line) => this._axis(axis).size(line),
    linesWith: (axis, line) => {
      if (axis === 'col') return this._columnsToResize(line);
      const [from, to] = this._lines.rowsWith(line);
      // Of a million rows only the one that is dragged shows it
      return to - from < MAX_SIZED_ROWS ? this._rowAxis.visibleBetween(from, to) : [line];
    },
    preview: (axis, lines) => {
      this._resizePreview = lines && { axis, lines };
      this.requestUpdate();
    },
    resize: (axis, line, size) => {
      if (axis === 'row') this._lines.resizeRows(...this._lines.rowsWith(line), size);
      else if (size === null) this._autoFitUserColumns(this._columnsToResize(line));
      else this._resizeUserColumns(this._columnsToResize(line), size);
    },
    follow: (controller, cancel) => this._followGesture(controller, cancel),
  });

  private _undo(): boolean {
    return this._step('undo');
  }

  private _redo(): boolean {
    return this._step('redo');
  }

  /** The change that undo or redo takes next; null when none is recorded, or when it waits for one that is on its way. */
  private _nextStep(step: 'undo' | 'redo', asked?: number): CommandBatch | null {
    const stack = step === 'undo' ? this._undoStack : this._redoStack;
    if (asked !== undefined) return stack.filter((b) => b.n! <= asked).pop() ?? null;
    const last = stack[stack.length - 1];
    const waiting = waitingIntents(this._proposal, this._intents).pop();
    return last && !(waiting && last.n! <= waiting.n!) ? last : null;
  }

  /** A change that is undone or redone is off the stacks; it stays on them while it waits. Returns where it was. */
  private _take(batch: CommandBatch): number {
    const same = (b: CommandBatch) => b.n === batch.n;
    const at = this._undoStack.findIndex(same);
    this._undoStack = this._undoStack.filter((b) => !same(b));
    this._redoStack = this._redoStack.filter((b) => !same(b));
    return at;
  }

  /**
   * Undo or redo a change. In collaborative mode, steps are taken in turn:
   * one waits for what is on its way to the server, unless it is for a change
   * made after that. With `asked`, its turn has come: what was recorded after
   * it was asked for is not meant.
   */
  private _step(step: 'undo' | 'redo', asked?: number): boolean {
    if (this.readOnly || this._pasteInProgress) return false;
    const last = this._nextStep(step, asked);
    if (!last && asked === undefined && this._stepsLeft[step] > 0) {
      this._modeAnnouncement = this._tc('stepWaits', { action: this._tc(step === 'undo' ? 'actionUndo' : 'actionRedo') });
      return this._propose({ kind: 'step', step });
    }
    // Left on the stack: it can be undone once the protection allows it again
    if (!last || this._refuseHistoryStep(last, step)) return false;
    this.requestUpdate();
    // A change made on another sheet is undone there, in view
    if (!this._showSheetOf(last, step)) return false;

    // Rows, columns and sorts are sequenced: in collaborative mode, a proposal
    if (last.structure || last.sort) {
      if (this.collaborative) return this._propose({ kind: 'history', step, batch: last, n: asked });
      this._applyStructuralStep(last, step);
      return true;
    }
    if (last.commands) return this._stepCommand(last, step);
    this._take(last);
    // Only what is still as the change left it (others may have changed it since)
    const { batch, stale } = this._staleChecked(last, step);
    if (!batch) {
      this._modeAnnouncement = this._staleMessage(step, stale, true);
      return false;
    }
    // Recorded before it is made, for the same reason as in _commitBatch: a
    // change a listener makes meanwhile clears the redo stack
    if (step === 'undo') this._redoStack.push(batch);
    else this._undoStack.push(batch);
    const count = this._transactionCount;
    if (step === 'undo') this._revertBatch(batch);
    else this._applyBatch(batch, 'redo');
    this._tagBatch(batch, count);
    this._dispatchFormatChangeForBatch(batch, step);
    if (stale.cells > 0) this._modeAnnouncement = this._staleMessage(step, stale, false);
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
   * With `sent`, the server took it: what was sent is made, and no more.
   */
  @sendsFirst
  private _applyStructuralStep(batch: CommandBatch, step: 'undo' | 'redo', sent?: Operation[]): void {
    const { batch: fresh } = this._structuralStep(batch, step, !sent);
    const above = this._take(batch);
    // One made again has the place in the history that it was asked for in
    fresh.n = (step === 'redo' && sent && this._served?.confirms) || batch.n;
    (step === 'undo' ? this._redoStack : this._undoStack).push(step === 'undo' ? batch : fresh);
    if (this._undoStack.length > this._maxHistory) this._undoStack.shift();
    this._mutationCount++;
    const state = this._sheets.find((s) => s.id === batch.sheetId) ?? this._activeState;
    fresh.sheetId = state.id;
    const rules = this._sheetRules(state);
    const { tables } = state.objects;
    if (fresh.structure) this._applyStructureBatch(fresh, 'after', step, state);
    else this._applySortBatch(fresh, 'after', step, state);
    if (sent) this._applyOps(sent.slice(1), { source: step, skip: () => {} });
    // What the user did while the undo waited was done to the rows as they were
    if (step === 'undo' && above >= 0 && above < this._undoStack.length) {
      this._transformHistory(state, changeOf(fresh), rules, tables, above);
    } else if (step === 'redo' && sent) this._putInTurn(fresh, state);
  }

  /**
   * The batch that undoes (or redoes) a structure or sort batch now, and the
   * operations it is replayed with elsewhere: the structural operation, then
   * the writes it needs beyond it (what an undo puts back, with `restores`).
   */
  private _structuralStep(batch: CommandBatch, step: 'undo' | 'redo', restores = true): { batch: CommandBatch; ops: Operation[] } {
    const state = this._sheets.find((s) => s.id === batch.sheetId) ?? this._activeState;
    const selection = this._sheetSelection(state);
    const target = step === 'undo' ? batch.selectionBefore : batch.selectionAfter;
    if (batch.sort) {
      const { targets, order, detail } = batch.sort;
      const rows = step === 'undo' ? orderBack(order, targets) : order;
      const { start, end } = detail.range;
      const fresh: CommandBatch = {
        deltas: [],
        selectionBefore: selection,
        selectionAfter: target,
        operation: 'sort',
        sort: { detail: copiedSort(detail), cells: sortCells(rows, targets, start.col, end.col, this._sheetCells(state)), targets: [...targets], order: rows },
      };
      const op: Operation = { type: 'sort', sheet: state.uid, ...copiedSort(detail), targets: [...targets], order: [...rows] };
      const writes: CellWrite[] = [];
      if (step === 'undo' && restores) {
        // Where each row's content is now: the row the sort moved it to
        const to = new Map(order.map((src, i) => [src, targets[i]]));
        this._restoreOver(fresh.sort!.cells, batch.sort.cells, state, writes, (row, col, before) => {
          const now = to.get(row) ?? row;
          return { key: cellKey(now, col), raw: shiftFormula(before.rawValue, now - row, 0) };
        }, true);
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
    // The filter is this viewer's own: back as it was, if it is as the change left it
    if (batch.filter && sameFilters(state.filters, batch.filter.after)) {
      fresh.filter = { before: state.filters, after: batch.filter.before };
    }
    if (!restores) return { batch: fresh, ops };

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
    // What a deleted row or column was like
    ops.push(...restoreLines(state, freshStructure, structure, state.uid));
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
    now: (row: number, col: number, before: CellData) => { key: string; raw: string } | null,
    bordersStay = false
  ): void {
    restoreOverCells(cells, recorded, this._sheetCells(state), writes, now, bordersStay);
  }

  /**
   * After a co-editor's row/column change or sort on a sheet: the history of
   * that sheet down to the newest local row/column change or sort there
   * follows the cells (keys move, writes to deleted cells go, formulas are
   * rewritten as the stored ones were); that batch and everything older on
   * the sheet are dropped, as their snapshots no longer fit, and so is the
   * sheet's redo history. Formulas other sheets' batches hold that refer to
   * the sheet are rewritten too, so they still match what is stored.
   * With `from`, over an undo of the user's that waited for the server: only
   * the batches recorded meanwhile, from that one on.
   */
  private _transformHistory(state: SheetState, over: HistoryChange, rulesBefore: readonly ConditionalFormatRule[], tablesBefore: readonly SheetTable[] = state.objects.tables, from = -1): void {
    const sid = state.id;
    let newest = -1;
    this._undoStack.forEach((b, i) => {
      if (b.sheetId === sid && (b.structure || b.sort) && from < 0) newest = i;
    });
    const move = this._mover(state, over, rulesBefore, tablesBefore);
    const kept: CommandBatch[] = [];
    this._undoStack.forEach((b, i) => {
      if (i < from) return void kept.push(b);
      if (i <= newest && (b.sheetId === sid || (b.commands && JSON.stringify(b.commands).includes(state.uid)))) return;
      const moved = move(b);
      if (moved) kept.push(moved);
    });
    this._undoStack = kept;
    if (from >= 0) return;
    this._redoStack = this._redoStack.filter((b) => b.sheetId !== sid).flatMap((b) => move(b) ?? []);
    this._remoteWriters.delete(sid);
    this.requestUpdate();
  }

  /** Moves one batch over a change of a sheet's rows, columns or order that was just made; null when nothing is left of it. */
  private _mover(state: SheetState, over: HistoryChange, rulesBefore: readonly ConditionalFormatRule[], tablesBefore: readonly SheetTable[]): (batch: CommandBatch) => CommandBatch | null {
    const rulesAfter = this._sheetRules(state);
    const by = 'change' in over ? { sheet: state.uid, change: over.change } : ({ type: 'sort', sheet: state.uid, ...over.sort } as SortOperation);
    return (b) => {
      if (b.commands) {
        const commands = followBatch(b.commands, by, this._sheetNames);
        const filter = b.sheetId === state.id && b.filter && 'change' in over ? { before: moveLostFilters(b.filter.before, over.change), after: [] } : b.filter;
        return commands && { ...b, commands, filter };
      }
      if (b.sheetId === state.id) {
        const tables = { before: tablesBefore, after: state.objects.tables };
        return transformBatchOverRemote(b, state.name, this._sheetRows(state), this._sheetCols(state), over, rulesBefore, rulesAfter, tables, shiftFormula);
      }
      return 'change' in over ? this._rewriteBatchFormulas(b, state.name, over.change) : b;
    };
  }

  /** Makes a row or column change or a sort that waited, in its turn. */
  private _commitInTurn(batch: CommandBatch, state: SheetState): void {
    this._commitBatch(batch, 'user');
    this._putInTurn(batch, state);
  }

  /** What was written while a change waited stays after it in the history, where it can (`inTurn()`). */
  private _putInTurn(made: CommandBatch, state: SheetState): void {
    const over = changeOf(made);
    const [move, back] = [over, oppositeOf(over)].map((by) => this._mover(state, by, this._sheetRules(state), state.objects.tables));
    ({ undo: this._undoStack, redo: this._redoStack } = inTurn({ undo: this._undoStack, redo: this._redoStack }, made, move, back));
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
    this._modeAnnouncement = this._t('editing', { ref: this._getActiveCellRef() });
  }

  /**
   * Commit the inline edit. Returns false if validation rejected the
   * value: with `onInvalid: 'keep'` (keyboard commits) the editor stays open
   * and shows the message; with `'cancel'` (focus moving away) the edit is
   * discarded and the message announced. A value that a rule only warns of
   * is asked about after a keyboard commit; `then` runs when it is written,
   * now or after the answer.
   */
  private _commitEdit(onInvalid: 'keep' | 'cancel' = 'cancel', then?: () => void): boolean {
    if (!this._isEditing || !this._editingCellKey) {
      then?.();
      return true;
    }
    if (this._validation.asking) return false;
    if (this._pasteInProgress && onInvalid === 'keep') {
      // A key that commits (Enter, Tab) keeps the editor open, as for a rejected value: the write would be refused
      this._modeAnnouncement = this._t('editWaitsForPaste');
      return false;
    }
    this._returnToEditSheet();

    const key = this._editingCellKey;
    const { value: newValue, format, problem } = this._interpretInput(key, this._editValue, this._editListMode);
    if (problem) return this._refuseEditText(problem, onInvalid);
    const kept = this._checkEditValue(key, newValue, onInvalid, () => this._commitEdit('keep', then));
    if (kept === false) return false;

    this._isEditing = false;
    this._editingCellKey = null;
    this._validationMessage = '';
    this._modeAnnouncement = this._t('editCommitted');

    if (this._commitRawValue(key, newValue, { validate: false, format }) && kept) this._noteKept(key, kept);

    // Return focus to the grid, unless the edit ended because the focus went
    // to something outside it
    this._focusCellUnlessOutside();
    then?.();
    return true;
  }

  /** Show and say what is wrong with a value that was kept. */
  private _noteKept(key: string, problem: InputProblem): void {
    this._validation.showNote(key, problem);
    this._modeAnnouncement = this._keptText([problem]);
  }

  /** The value the user wants to keep, asked about already */
  private _accepted: string | null = null;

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
   * Validate the value being edited in `key`. A rejected one fires
   * `validation-error` and either keeps the editor open with the message or
   * cancels the edit; one a rule warns of is asked about, and `again` commits
   * it. Unchanged values are not validated.
   *
   * @returns False when it isn't to be written (yet), or what is wrong with it if it is all the same
   */
  private _checkEditValue(key: string, value: string, onInvalid: 'keep' | 'cancel', again: () => void): InputProblem | null | false {
    const accepted = this._accepted === `${key}=${value}`;
    this._accepted = null;
    if (value === (this._internalData.get(key)?.rawValue ?? '')) return null;
    const problem = this._input.problem(key, value);
    if (!problem || (accepted && problem.style !== 'stop')) return null;
    const message = problemText(problem, this._l10n);
    if (problem.style === 'warning' && onInvalid === 'keep') {
      this._validation.ask(key, this._editValue, problem, {
        keep: () => {
          this._accepted = `${key}=${value}`;
          again();
        },
        // The editor gets the focus with the next update
        edit: () => undefined,
        // As when the focus goes elsewhere
        leave: (answered) => (answered ? this._cancelEdit() : void this._commitEdit()),
      });
      return false;
    }
    if (problem.style !== 'stop') return problem;
    this._dispatchValidationError({ errors: [{ cellId: key, value, message: problem.message }], operation: 'edit' });
    if (onInvalid === 'keep') {
      this._validationMessage = message;
      this._modeAnnouncement = this._t('invalidValue', { message });
    } else {
      this._cancelEdit(this._t('invalidValueCancelled', { message }));
    }
    return false;
  }

  /** Typed text as it is stored in `key` (see `readTyped()`). `asList`: the items of a list were edited, or Ctrl+J. */
  private _interpretInput(
    key: string,
    value: string,
    asList = false
  ): { value: string; format?: CellFormat; problem?: string } {
    const { row, col } = parseKey(key);
    const above = () => (row > 0 ? this._internalData.get(cellKey(row - 1, col))?.rawValue ?? '' : '');
    const { problem, ...read } = readTyped(value, { ...this._inputCell(key, this._internalData.get(key)), asList, above });
    if (read.value.startsWith('=')) read.value = this._extensions.interpret(read.value, { row, col });
    return problem ? { ...read, problem: this._t(problem, { separator: this._loc!.formula.argSep }) } : read;
  }

  /** The text the inline editor starts with for a cell (see `editText()`). */
  private _editTextFor(cell: CellData | undefined, key = this._getActiveCellKey()): string {
    return editText(this._inputCell(key, cell));
  }

  private _inputCell(key: string, cell: CellData | undefined): InputCell {
    return {
      cell,
      rule: this._input.ruleAt(parseKey(key)),
      locale: this._loc,
      rawInput: this.rawInput,
      shownText: () => this._shownText('', cell),
    };
  }

  private _cancelEdit(announcement?: string): void {
    this._validation.stopAsking();
    this._returnToEditSheet();
    this._isEditing = false;
    this._editingCellKey = null;
    this._validationMessage = '';
    this._modeAnnouncement = announcement ?? this._t('editCancelled');
    this.updateComplete.then(() => this._focusActiveCell());
  }

  // ─── Reference Selection ────────────────────────────

  /** Whether a cell reference can be put into the formula being edited, at the caret. */
  private _isRefPositionInFormula(): boolean {
    return isReferencePosition(this._editValue, this._editor?.selectionStart ?? this._editValue.length, this._loc);
  }

  /**
   * Handle an arrow key press during formula editing to insert or move
   * a cell reference.
   */
  private _handleRefArrow(key: string): void {
    const dRow = key === 'ArrowDown' ? 1 : key === 'ArrowUp' ? -1 : 0;
    const dCol = key === 'ArrowRight' ? 1 : key === 'ArrowLeft' ? -1 : 0;

    const first = !this._refMode;
    // Reference mode starts from the edited cell and goes on from the last one picked
    const from = first ? this._selection.point : { row: this._refCursorRow, col: this._refCursorCol };
    const next = this._selection.stepFrom(from, dRow, dCol);
    this._refCursorRow = next.row;
    this._refCursorCol = next.col;
    const ref = this._refText(next);
    this._modeAnnouncement = first ? this._t('refMode', { ref: coordToRef(this._merges.anchorOf(next)) }) : this._t('selecting', { ref });
    if (first) {
      this._refMode = true;
      this._refInsertStart = this._refInsertEnd = this._editor?.selectionStart ?? this._editValue.length;
    }
    this._editValue = this._editValue.substring(0, this._refInsertStart) + ref + this._editValue.substring(this._refInsertEnd);
    this._refInsertEnd = this._refInsertStart + ref.length;
    this._ensureCellVisible(next.row, next.col);
  }

  /** The cell the reference cursor is on, as it is shown. */
  private get _refCell(): CellCoord {
    return this._merges.displayOf({ row: this._refCursorRow, col: this._refCursorCol });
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
    const picked = this._merges.growRange(rangeBetween(a, b));
    // Merged cells are one, whose value their anchor has
    const { start, end } = this._merges.isOneMerge(picked) ? { start: picked.start, end: picked.start } : picked;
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
    // Not the user's next step, but the rest of one from before
    if (this._late) return true;
    this._lostEdit.end();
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
    const next = cycleReference(this._editValue, this._editor?.selectionStart ?? this._editValue.length);
    if (!next) return;
    this._editValue = next.text;
    // A reference that is being picked stays the one the next pick replaces
    if (this._refMode && next.start >= this._refInsertStart && next.start + next.before <= this._refInsertEnd) {
      this._refInsertEnd += next.after - next.before;
    }
    // The caret stays at the end of the reference
    const caret = next.start + next.after;
    this.updateComplete.then(() => this._editor?.setSelectionRange(caret, caret));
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

  /** `preventScroll`: the page stays where it is, since the user did nothing */
  private _focusActiveCell(preventScroll = false): void {
    const { row, col } = this._selection.activeCell;
    this._ensureCellVisible(row, col);
    this._activeCellElement?.focus({ preventScroll });
  }

  private get _activeCellElement(): HTMLElement | null | undefined {
    const { row, col } = this._selection.activeCell;
    return this.shadowRoot?.querySelector<HTMLElement>(`[data-row="${row}"][data-col="${col}"]`);
  }

  // ─── Keyboard Handling ──────────────────────────────

  private _handleGridKeydown(e: KeyboardEvent): void {
    if (this._isEditing) {
      this._handleEditorKeydown(e);
      return;
    }
    if (this._lostEdit.takes(e)) return;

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
      else this.reapplyFilterAsUser();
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
      if (this._input.choicesAt(this._activeAnchor)) {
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
          const from = shift ? this._selection.head : this._selection.point;
          const { start, end } = this._merges.mergeAt(from)?.range ?? { start: from, end: from };
          const edge = { row: dRow > 0 ? end.row : dRow < 0 ? start.row : from.row, col: dCol > 0 ? end.col : dCol < 0 ? start.col : from.col };
          const target = findDataEdge(
            edge,
            dRow,
            dCol,
            this.rows,
            this.cols,
            (r, c) => this._isCellFilled(r, c),
            (r, c) => this._isRowHidden(r) || this._colAxis.isHidden(c)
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
        this._copied.settle();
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
          this._selection.moveTo(this._rowAxis.toward(this._frozenRowCount, 1), this._colAxis.toward(this._frozenColCount, 1), shift);
        } else {
          this._selection.moveTo(this._selection.point.row, this._colAxis.toward(0, 1), shift);
        }
        this._dispatchSelectionChange();
        this.updateComplete.then(() => this._focusActiveCell());
        break;

      case 'End':
        e.preventDefault();
        if (ctrl) {
          this._selection.moveTo(this._rowAxis.toward(this.rows - 1, -1), this._colAxis.toward(this.cols - 1, -1), shift);
        } else {
          this._selection.moveTo(this._selection.point.row, this._colAxis.toward(this.cols - 1, -1), shift);
        }
        this._dispatchSelectionChange();
        this.updateComplete.then(() => this._focusActiveCell());
        break;

      case 'PageDown':
      case 'PageUp': {
        e.preventDefault();
        const dir = key === 'PageDown' ? 1 : -1;
        const within = shift ? null : pageWithin(this._rowPane, this._selection.activeCell.row, dir);
        if (within !== null) {
          // At once, for a key that is held down: the scroll event comes later
          this._place.to(within, this._scrollLeft);
          break;
        }
        const from = shift ? this._selection.head : this._selection.point;
        this._selection.move(dir * pageStep(this._rowPane, from.row, dir), 0, shift);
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
          // Not prevented: the `paste` event brings what the page may not read itself. Ctrl+Shift+V: paste values only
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
          if (shift) this._redo();
          else this._undo();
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
      this._hearCell();
      return true;
    }
    switch (shortcutOf(e, this.disabledShortcuts)) {
      case 'formatCells':
        void this.openFormatDialog();
        return true;
      case 'hideRows':
        this.hideSelectedRows();
        return true;
      case 'unhideRows':
        this.unhideSelectedRows();
        return true;
      case 'comments':
        void this.openComments();
        return true;
      case 'dataMenu':
        this.openDataMenu();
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
    if (!ctrl && !alt && (e.key === 'ContextMenu' || (shift && e.key === 'F10'))) return this._requestCellMenu(e);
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
    const { cellIds, locked } = this._formats.selected();
    if (cellIds.length === 0 || !this._formats.apply(cellIds, { numberFormat }, 'user')) return;
    if (locked === 0) this._modeAnnouncement = announcement;
  }

  /**
   * Ctrl+' / Ctrl+Shift+': start editing with the formula (raw value) or the
   * displayed value of the nearest visible cell above, as in Excel.
   */
  private _editFromCellAbove(what: 'formula' | 'value'): void {
    if (this.readOnly) return;
    const { row, col } = this._activeAnchor;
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
    const plan = planAutoSum({ ...this._fillSheet(), rows: this._rowAxis }, this._selectedCells, (r, c) => this._getCell(r, c)?.type === 'number');
    if ('edit' in plan) this._startEditing(this.toLocalFormula(plan.edit));
    else if ('problem' in plan) this._modeAnnouncement = this._t(plan.problem);
    else {
      const batch = this._buildCellBatch(plan.updates, 'edit', this._snapshotSelection());
      const vetted = batch && this._vetUserBatch(batch);
      if (!vetted) return;
      this._modeAnnouncement = this._t('insertedSums', { count: vetted.deltas.length });
      void this._runUserBatch(vetted);
    }
  }

  /** What the status bar shows for the selection. Cached until the data or selection changes. */
  private _selectionSummary(): SelectionSummary | null {
    const { start, end } = this._selection.range;
    const cacheKey = `${start.row}:${start.col}:${end.row}:${end.col}:${this._mutationCount}:${this._filterRevision}:${this._loc?.tag ?? ''}`;
    if (this._summaryCache?.key === cacheKey) return this._summaryCache.value;

    const value = summarizeSelection(
      {
        data: this._internalData,
        rows: this._dataRows,
        number: (key, cell) => this._sortNumber(key, cell),
        format: (key, cell) => numberFormatOf(this._formulaEngine, key, cell),
        show: (n, format) =>
          format ? formatNumber(n, format, this._loc ?? undefined) : this._localNumber(formatSeriesNumber(n)),
      },
      this._selectedCells
    );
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
    this._presenceCache = buildPresenceCache(this._presenceCache, this.collaborators, this._activeState.uid, this._merges);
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
    const active = editing && this._editingCellKey ? this._editingCellKey : this._getActiveCellKey();
    const { start, end } = this._selection.range;
    const range = { start: { row: start.row, col: start.col }, end: { row: end.row, col: end.col } };
    const detail: PresenceChangeDetail = { sheet, activeCell: active, range, editing };
    const signature = JSON.stringify(detail);
    if (signature === this._reportedPresence) return;
    this._reportedPresence = signature;
    this.dispatchEvent(new CustomEvent<PresenceChangeDetail>('presence-change', { detail, bubbles: true, composed: true }));
  }

  /** About the last change, until the selection moves */
  private _statusNote = '';

  private _renderStatusBar() {
    const summary = this._selectionSummary();
    const hint = this._activeValidationHint();
    return html`
      <div class="ls-status" part="status-bar" title="${this._t('statusTitle')}">
        ${hint ? html`<span class="ls-validation-hint" title=${hint}>${hint}</span>` : nothing}
        ${this._statusNote ? html`<span class="ls-status-note">${this._statusNote}</span>` : nothing}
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

  /** Go to the next cell after an edit. */
  private _moveOn(rows: number, cols: number): void {
    this._selection.move(rows, cols);
    this._dispatchSelectionChange();
    this.updateComplete.then(() => this._focusActiveCell());
  }

  private _handleEditorKeydown(e: KeyboardEvent): void {
    e.stopPropagation();
    if (isComposing(e)) return;
    // The question about what was typed is on its way
    if (this._validation.asking && e.key !== 'Escape') return e.preventDefault();

    // Ctrl+; / Ctrl+Shift+;: insert today's date / the current time at the caret
    if ((e.ctrlKey || e.metaKey) && !e.altKey && e.code === 'Semicolon') {
      e.preventDefault();
      insertText(this._editor, e.shiftKey ? currentTimeText() : todayText(this._loc));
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
        if (isLineBreakKey(e) && !this.disabledShortcuts.includes('lineBreak')) {
          insertText(this._editor, '\n');
          this._sayAgain(this._t('newLine'));
          break;
        }
        if (e.ctrlKey || e.metaKey) {
          // Ctrl/Cmd+Enter: write the value into every selected cell, stay put
          this._commitEditToSelection();
          break;
        }
        // Enter moves down after committing, Shift+Enter moves up
        this._commitEdit('keep', () => this._moveOn(e.shiftKey ? -1 : 1, 0));
        break;

      case 'Tab':
        e.preventDefault();
        this._exitRefMode();
        this._commitEdit('keep', () => this._moveOn(0, e.shiftKey ? -1 : 1));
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
        // Up and Down go to another line of the text first, unless a reference is being picked
        if (this._refMode || (this._isRefPositionInFormula() && !canMoveLine(this._editor, e.key))) {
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
    if (this._changeStructure({ axis, kind: insert ? 'insert' : 'delete', index, count }, 'user')) this.updateComplete.then(() => this._focusActiveCell());
    return true;
  }

  private _isCellFilled(row: number, col: number): boolean {
    return hasContent(this._getCell(row, col));
  }

  /**
   * Ctrl+Space: select the full columns spanned by the selection.
   * Shift+Space: select the full rows. Both: select all.
   * The active cell stays where it is.
   */
  private _selectWholeRowsOrColumns(columns: boolean, rows: boolean): void {
    const sel = this._selection;
    const active = sel.activeCell;
    const { start, end } = sel.range;
    if (columns && rows) {
      sel.selectAll();
    } else if (columns) {
      sel.selectColumns(...((sel.anchor.col <= sel.head.col ? [start.col, end.col] : [end.col, start.col]) as [number, number]), active);
    } else {
      sel.selectRows(...((sel.anchor.row <= sel.head.row ? [start.row, end.row] : [end.row, start.row]) as [number, number]), active);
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
    if (e.button !== 0 || opensMenu(e)) return;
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

    // A right click selects when its `contextmenu` comes, which a drag must not do
    if (opensMenu(e)) return;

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
    this._clipboardManager.mergesOf = (range, rows) => copiedMerges(this._merges, range, rows);
  }

  private readonly _copied = new CopiedCells();

  private async _handleCopy(): Promise<void> {
    this._pendingCut = null;
    const range = this._selection.range;
    this._copied.copy({ sheet: this._activeState.uid, objects: this._activeState.objects }, range);
    this._syncClipboardLocale();
    // Rows hidden by the filter are not copied
    await this._clipboardManager.copy(this._internalData, range, this._unfilteredRowsIn(range), this._computedValue);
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

    // The clear itself accounts for one mutation. Any other edit made here (including
    // one made by a change listener), undo or sheet switch cancels the move.
    const cut = new PendingCut(this._mutationCount + 1);
    this._pendingCut = cut;
    const source = { sheet: this._activeState.uid, objects: this._activeState.objects };
    const range = this._selection.range;
    this._copied.copy(source, range);
    this._syncClipboardLocale();
    const keysToDelete = await this._clipboardManager.cut(
      this._internalData,
      range,
      this._unfilteredRowsIn(range),
      this._computedValue
    );
    if (this._pendingCut !== cut) return; // Escaped or superseded during the write
    // The grid changed while the clipboard was being written (rows moved, data
    // replaced, cells edited): clearing the saved coordinates could erase
    // something other than what was copied, so leave the data alone.
    if (this._changedSince(cut.mutations - 1)) {
      this._modeAnnouncement = this._t('cutStale');
      return;
    }
    if (this._pasteInProgress) {
      this._modeAnnouncement = this._t('cutBusy');
      return;
    }

    const updates: Array<{ id: string; value: string }> = [];
    const selection = this._snapshotSelection();
    for (const copied of keysToDelete) {
      const cell = this._merges.contentAt(parseKey(copied));
      const key = cell && cellKey(cell.row, cell.col);
      if (key && this._internalData.has(key)) updates.push({ id: key, value: '' });
    }

    const batch = this._buildCommandBatch(updates, 'cut', selection, selection);
    const vetted = batch && this._vetUserBatch(batch);
    if (vetted && this._pendingCut === cut) {
      for (const { id, before, after } of vetted.deltas) {
        if (after === '' && before.startsWith('=')) cut.formulas.set(id, before);
      }
      cut.cleared = true;
      this._executeUserBatch(vetted);
    }
    // What is on the cells goes with them once they were cleared, or had nothing to clear
    if (keysToDelete.length > 0 && (vetted || !batch)) this._copied.cut(source, (batch?.deltas ?? []).map((d) => d.id).filter((id) => this._internalData.get(id)?.rawValue), this._mutationCount);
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
    this._clipboardManager.given = null;
    return this._whilePending(this._paste(options));
  }

  private async _paste(options: Required<PasteSpecialOptions>): Promise<void> {
    if (this.readOnly || this._pasteInProgress) return;
    if (options.mode === 'comments' && !this._activeState.protection?.allowComments && this._refuseOnProtectedSheet('cannotChangeComments')) return;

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
    const targets = hiddenByFilters(this._activeState.filters) ? this._unfilteredRows(row, this.rows - 1) : null;
    const rowFor = targets ? (i: number) => targets[i] ?? -1 : undefined;
    this._syncClipboardLocale();
    const cut = this._pendingCut;
    // Keep the destination captured at paste time, but wait until the source
    // has actually been cleared before choosing move or copy semantics.
    if (this._cutInFlight) {
      await this._cutInFlight;
      if (this._pendingCut && this._pendingCut !== cut) return;
    }
    const copied = this._copied.source;
    const placed: Array<PastedCells['cells'][number]> = [];
    const merged: SelectionRange[] = [];
    const copiedFrom: Array<CopiedMerge['merge']> = [];
    const pasted = await this._clipboardManager.paste(row, col, this.rows, this.cols, rowFor, {
      placed: (from, to) => void placed.push({ from, to }),
      merged: (range, from) => void (merged.push(range), from && copiedFrom.push(from)),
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

    if (!pasted && this._clipboardManager.unreadable) this._modeAnnouncement = this._t('pasteUnreadable', { keys: /mac/i.test(navigator.platform) ? 'Cmd+V' : 'Ctrl+V' });
    if (!pasted || pasted.length === 0) return;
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

    const { mode } = options;
    // Merges come with whole cells; others are written into the merged cells there are
    const mutations = this._mutationCount;
    const moves = mode === 'all' && placed.length > 0 ? this._copied.moves(copied, mutations) : null;
    const onto = this._mergeCells.place(pasted, mode === 'all' ? merged : undefined, moves && { sheet: copied!.sheet, merges: this._copied.merges(copiedFrom.filter((m) => moves(m.range.start))) });
    if (!onto) return;
    const { updates } = onto;
    const cells = mode === 'comments' ? placed : placed.filter(({ to }) => !this._isCellLocked(cellKey(to.row, to.col)));
    const parts = copied && cells.length > 0 && mode !== 'values' && mode !== 'formats' ? this._extensions.pasted({ ...copied, moves, mode, cells }) : [];
    if (this._changedSince(mutations)) {
      this._modeAnnouncement = this._t('changeStale');
      return;
    }
    const along = [...parts.flatMap((part) => part.command ?? []), ...onto.along];
    const left = [...parts.map((part) => part.left), onto.left].filter(Boolean).join('. ');
    if (mode === 'validation' || mode === 'comments') {
      const [done, none] = mode === 'validation' ? (['pastedValidation', 'noValidationToPaste'] as const) : (['pastedComments', 'noCommentsToPaste'] as const);
      this._modeAnnouncement = this._t(this._runWithCells(null, along) ? done : none);
      this._announceSkipped(placed.length - cells.length, [], [], left);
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
    if (!batch && along.length > 0) this._runWithCells(null, along, 'paste');
    this._modeAnnouncement = left;
    const vetted = batch && this._vetUserBatch(batch, { along, left });
    if (!vetted) return;
    // Not over what was said about values that were skipped or are not valid
    if (!this._modeAnnouncement && (options.mode !== 'all' || options.transpose)) {
      const what = options.mode === 'values' ? 'Values' : options.mode === 'formats' ? 'Formats' : 'Cells';
      this._modeAnnouncement = this._t(`pasted${what}${options.transpose ? 'Transposed' : ''}` as const);
    }
    if (this._pendingCut === cut) this._pendingCut = null;
    this._copied.settle(copied);
    if (along.length > 0) this._executeUserBatch(vetted, along);
    else await this._runUserBatch(vetted);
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
        const at = parseKey(key);
        // Merged cells are where they are shown, and what they cover is kept
        const { row, col } = this._merges.displayOf(at);
        if (this._contentKey(at.row, at.col) !== key) continue;
        if (row < start.row || row > end.row || col < start.col || col > end.col || this._dataRows.isHidden(row)) continue;
        selected.push(at);
      }
      selected.sort((a, b) => a.row - b.row || a.col - b.col);
      for (const { row, col } of selected) updates.push({ id: cellKey(row, col), value: '' });
    } else {
      for (const r of this._unfilteredRows(start.row, end.row)) {
        for (let c = start.col; c <= end.col; c++) {
          const cell = this._merges.contentAt({ row: r, col: c });
          const key = cell && cellKey(cell.row, cell.col);
          if (key && this._internalData.has(key)) updates.push({ id: key, value: '' });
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
    const sheet = this._fillSheet();
    const { range, activeCell } = this._selection;
    // Merged cells alone are filled as one
    const cells = this._merges.isOneMerge(range) ? { start: activeCell, end: activeCell } : range;
    const updates = planFill(sheet, cells, direction);
    if (updates) this._writeCells(updates, 'fill', undefined, filledMerges(sheet, cells, direction));
  }

  /** The sheet as `grid/fill.ts` reads it to plan what to write. */
  private _fillSheet(): FillSheet {
    return {
      rows: this._dataRows,
      cols: this.cols,
      locale: this._loc,
      isFilled: (row, col) => this._isCellFilled(row, col),
      source: (key, inSource) => this._fillSource(key, inSource),
      literalNumber: (cell) => this._literalNumber(cell),
      merges: this._merges,
    };
  }

  /**
   * Write cells as the user does (locked cells and invalid values are left out). Gives what is written, if anything.
   *
   * @param merges - The ranges to merge where they are written, in place of what is merged there; without them, that stays
   */
  private _writeCells(updates: CellUpdate[], operation: DataChangeOperation, selectionAfter?: SelectionSnapshot, merges?: SelectionRange[]): CommandBatch | null {
    const placed = this._mergeCells.place(updates, merges);
    if (!placed) return null;
    const batch = this._buildCellBatch(placed.updates, operation, this._snapshotSelection());
    const vetted = batch && this._vetUserBatch(batch, placed);
    if (!vetted) return null;
    if (selectionAfter) vetted.selectionAfter = selectionAfter;
    if (placed.along.length > 0) this._executeUserBatch(vetted, placed.along);
    else void this._runUserBatch(vetted);
    return vetted;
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
    const { seeds, of, last } = seedLines(this._fillSheet(), range, direction);
    if (down && seeds > 0 && seeds === of && this._fillDownToAdjacentData()) {
      this.updateComplete.then(() => this._focusActiveCell());
      return;
    }
    if (seeds === 0 || seeds === of) {
      this._modeAnnouncement = this._t(down ? 'fillNeedsSeedsBelow' : 'fillNeedsSeedsRight');
      return;
    }
    const source: SelectionRange = {
      start: { ...range.start },
      end: down ? { row: last, col: range.end.col } : { row: range.end.row, col: last },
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
      const next = fillTargetFor(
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
    const source = this._selection.range;
    const target = fillDownTarget(this._fillSheet(), source);
    if (target) this._autoFill({ start: { ...source.start }, end: { ...source.end } }, target);
    return target !== null;
  }

  /** Fill `target`, which contains `source`, from `source` (see `planAutoFill()`), and select it. */
  private _autoFill(source: SelectionRange, target: SelectionRange): void {
    if (this.readOnly || this._pasteInProgress) return;
    const sheet = this._fillSheet();
    const updates = planAutoFill(sheet, source, target);
    const down = target.start.row < source.start.row || target.end.row > source.end.row;
    const merges = filledMerges(sheet, source, down ? 'down' : 'right', target);
    const selectionAfter: SelectionSnapshot = {
      anchor: { ...target.start },
      head: { ...target.end },
      active: { ...this._selection.activeCell },
    };
    this._modeAnnouncement = this._t('filled', { count: updates.length });
    if (!this._writeCells(updates, 'fill', selectionAfter, merges)) this._restoreSelection(selectionAfter);
  }

  /** The number a cell holds as a literal (not a formula), or null. */
  private _literalNumber(cell: CellData | undefined): number | null {
    if (!cell || cell.rawValue === '' || cell.rawValue.startsWith('=')) return null;
    const evaluated = this._formulaEngine.evaluate(cell.rawValue);
    if (evaluated.type !== 'number') return null;
    const n = Number(evaluated.displayValue);
    return Number.isFinite(n) ? n : null;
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

    if (this._isOneCell({ start, end })) {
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
    const kept = this._checkEditValue(originKey, value, 'keep', () => this._commitEditToSelection());
    if (kept === false) return;

    this._isEditing = false;
    this._editingCellKey = null;
    this._validationMessage = '';

    const updates: CellUpdate[] = [];
    for (const r of this._unfilteredRows(start.row, end.row)) {
      for (let c = start.col; c <= end.col; c++) {
        const at = this._merges.contentAt({ row: r, col: c });
        if (!at) continue;
        const id = cellKey(at.row, at.col);
        // A percent cell turns 13 into 13%. A choice keeps the exact label,
        // even when it looks like a reference that would otherwise move.
        const own = id === originKey ? edited : this._interpretInput(id, typed, asList);
        const shift = typed.startsWith('=') && this._input.ruleAt(at)?.type !== 'list';
        const update: CellUpdate = {
          id,
          value: shift ? shiftFormula(own.value, at.row - origin.row, at.col - origin.col) : own.value,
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
    if (!this._place.isKnown) return;
    const target = e.target as HTMLElement;
    this._scrollTop = target.scrollTop;
    this._scrollLeft = target.scrollLeft;
  }

  // ─── Editor Input ───────────────────────────────────

  private _handleEditorInput(e: Event): void {
    this._editValue = (e.target as HTMLTextAreaElement).value;
    this._validationMessage = '';
    this._exitRefMode();
  }

  /** Enter from a touch keyboard or an input method. */
  private _handleEditorBeforeInput(e: InputEvent): void {
    if (!isEnterInput(e)) return;
    e.preventDefault();
    this._exitRefMode();
    this._commitEdit('keep', () => this._moveOn(1, 0));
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
    if (this._validation.asking) return;
    if (this._pasteInProgress) {
      // The write would be refused: it waits for the paste, which applies it when done
      this._barCommitAfterPaste = { ...e.detail };
      this._modeAnnouncement = this._t('editWaitsForPaste');
      return;
    }
    if (!this._applyFormulaBarCommit(e.detail)) {
      // Rejected: drop the draft so it can't be committed into another cell later
      this._formulaBar?.resetDraft();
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
    const found = value === oldValue ? null : this._input.problem(targetKey, value);
    if (found?.style === 'stop') {
      this._dispatchValidationError({ errors: [{ cellId: targetKey, value, message: found.message }], operation: 'edit' });
      this._modeAnnouncement = this._t('invalidValue', { message: problemText(found, this._l10n) });
      return false;
    }
    const accepted = this._accepted === `${targetKey}=${value}`;
    this._accepted = null;
    const bar = this._formulaBar;
    // Enter keeps the focus in the bar; when it has left, the value is kept and the problem said
    if (found?.style === 'warning' && !accepted && bar?.matches(':focus-within')) {
      this._validation.ask(targetKey, detail.value, found, {
        keep: () => {
          this._accepted = `${targetKey}=${value}`;
          this._applyFormulaBarCommit(detail);
          this._focusActiveCell();
        },
        edit: () => bar.focusFormula(),
        leave: (answered) => {
          bar.resetDraft();
          if (answered) this._focusActiveCell();
        },
      });
      return true;
    }

    if (this._isEditing) {
      this._isEditing = false;
      this._editingCellKey = null;
      this._validationMessage = '';
    }

    // An unchanged value is a successful no-op, not a rejection
    const written = this._commitRawValue(targetKey, value, { validate: false, format });
    if (written && found && !accepted) this._noteKept(targetKey, found);
    return written || value === oldValue;
  }

  // ─── Event Dispatching ──────────────────────────────

  private _dispatchCellChange(detail: CellChangeDetail): void {
    this.dispatchEvent(new CustomEvent('cell-change', { detail, bubbles: true, composed: true }));
  }

  private _dispatchSelectionChange(): void {
    this._statusNote = '';
    this._valuesCard.selected(this._getActiveCellKey());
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
   * The rows and columns to render. The active cell (the roving tab stop) and
   * the reference cursor must be in the DOM wherever the view is.
   */
  private _getVisibleRange(): { rows: number[]; cols: number[] } {
    const active = this._selection.activeCell;
    return linesToRender(this._rowPane, this._colPane, this._refMode ? [active, this._refCell] : [active], this._merges);
  }

  private _ensureCellVisible(row: number, col: number): void {
    const { start, end } = this._merges.spanOf({ row, col });
    const top = scrollToShow(this._rowPane, start.row, end.row, this._rowsSnap);
    const left = scrollToShow(this._colPane, start.col, end.col);
    if (top !== this._scrollTop || left !== this._scrollLeft) this._place.to(top, left);
    this._place.shown();
  }

  /** Bring the active cell into view, also where it doesn't get the focus: now, and once its sheet is drawn, which can leave less room (scrollbars). */
  private _goToActiveCell(col = this._selection.activeCell.col): void {
    const show = () => this._ensureCellVisible(this._selection.activeCell.row, col);
    show();
    void this.updateComplete.then(show);
  }

  private readonly _place = new ScrollPlace(this._createScrolledGrid());

  private _createScrolledGrid(): ScrolledGrid {
    // eslint-disable-next-line @typescript-eslint/no-this-alias
    const grid = this;
    return {
      get element() { return grid._grid; },
      get updateComplete() { return grid.updateComplete; },
      get top() { return grid._scrollTop; },
      set top(top) { grid._scrollTop = top; },
      get left() { return grid._scrollLeft; },
      set left(left) { grid._scrollLeft = left; },
      requestUpdate: () => grid.requestUpdate(),
      showActive: () => grid._ensureCellVisible(grid._selection.activeCell.row, grid._selection.activeCell.col),
    };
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
    this._viewObserver ??= new ResizeObserver(() => {
      this._place.resized();
      // The first render goes by a usual size, and the grid may be made larger later. A few more lines than are in view are there
      const { rows, cols } = this._getVisibleRange();
      if (Math.max(rows.length - this._renderedLines.rows, cols.length - this._renderedLines.cols) > BUFFER) this.requestUpdate();
      this._extensions.viewChanged();
    });
    if (this._grid) this._viewObserver.observe(this._grid);
    return true;
  }

  // ─── Editor Positioning ─────────────────────────────

  /** Where a cell is in the view; merged ones as large as they are drawn. */
  private _placeOfCell(cell: CellCoord): { x: ReturnType<typeof placeOf>; y: ReturnType<typeof placeOf> } {
    const { start, end } = this._merges.spanOf(cell);
    return { x: placeOf(this._colPane, start.col, end.col), y: placeOf(this._rowPane, start.row, end.row) };
  }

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

    // Below the header row; frozen cells don't move with the scroll position
    const { x, y } = this._placeOfCell(this._selection.activeCell);
    const styles: Record<string, string> = {
      display: 'block',
      position: 'absolute',
      top: `${y.start}px`,
      left: `${x.start}px`,
      width: `${x.size}px`,
      height: `${y.size}px`,
      'z-index': '10',
    };
    // A scrolling cell can slide under the headers and frozen panes: clip the
    // editor to what's left of the cell, so it never covers them
    if (y.covered > 0 || x.covered > 0) styles['clip-path'] = `inset(${y.covered}px 0 0 ${x.covered}px)`;

    // Inherit cell formatting into the editor (via inlineStyle for safety)
    const fmtStyles = cellStyles(this._internalData.get(this._getActiveCellKey())?.format);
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
    return {
      top: `${parseFloat(editor.top) + parseFloat(editor.height) + this._editorGrowth.extra - this._editorGrowth.up}px`,
      left: editor.left,
    };
  }

  // ─── Render ─────────────────────────────────────────

  static styles = [conditionalIconStyles, gridStyles, tableStyles, pivotStyles, floatingStyles, chartStyles, slicerStyles, mergeStyles];

  /** Where the borders of the cells being drawn come from */
  private _borders: BorderGrid | null = null;

  protected render() {
    this._renderedCellSize = this._cellSize;
    const { rows, cols } = this._getVisibleRange();
    this._renderedLines = { rows: rows.length, cols: cols.length };
    this._borders = borderGrid(this._internalData, this._rowAxis, this._colAxis);
    const activeCell = this._selection.activeCell;
    const at = `${this._activeSheetId}:${cellKey(activeCell.row, activeCell.col)}`;
    if (this._spoken.at !== at) this._headingsHeardAt = null;
    if (this._spoken.at !== at) this._spoken = { at, cell: activeCell, from: at.startsWith(`${this._spoken.at.split(':')[0]}:`) ? this._spoken.cell : null };
    // Percent and date cells show as typed (15%, 2026-01-05), like the inline editor
    const activeRawValue = this._editTextFor(this._getCell(activeCell.row, activeCell.col));
    const activeDisplayValue = this._getCellDisplay(activeCell.row, activeCell.col);
    this._activeSpill = this._spillRangeAt(activeCell.row, activeCell.col);
    // A spilled value shows the formula it comes from, greyed out, as in Excel
    const spilledFrom = this._formulaBarMode === 'raw' ? this._getCell(activeCell.row, activeCell.col)?.spilledFrom : undefined;

    return html`
      <div class="ls-wrapper" @pointerdown="${this._lostEdit.end}" @focusout="${this._lostEdit.left}" lang="${this._loc ? this._loc.tag : nothing}">
        <y11n-formula-bar
          .l10n=${this._l10n}
          cell-ref="${this._getActiveCellRef()}"
          raw-value="${activeRawValue}"
          display-value="${activeDisplayValue}"
          placeholder="${spilledFrom !== undefined ? this._internalData.get(spilledFrom)?.rawValue ?? '' : ''}"
          selection-label="${this._names.ofSelection()}"
          .names="${this._names.list()}"
          @name-box-commit="${this._handleNameBoxCommit}"
          @name-box-cancel="${() => this._focusActiveCell()}"
          .mode="${this._formulaBarMode}"
          .readOnly="${this.readOnly || this._isCellLocked(this._getActiveCellKey())}"
          .maxFieldHeight=${(this._grid?.clientHeight ?? 0) / 2}
          .lineBreaks=${!this.disabledShortcuts.includes('lineBreak')}
          @formula-bar-line-break="${() => this._sayAgain(this._t('newLine'))}"
          @formula-bar-mode-change="${this._handleFormulaBarModeChange}"
          @formula-bar-commit="${this._handleFormulaBarCommit}"
        ></y11n-formula-bar>

        <div class="ls-grid-shell">
          <div class="ls-size-probe" aria-hidden="true"></div>
          <div class="ls-cell-probe" aria-hidden="true" @transitionend="${this._probe.themeChanged}"></div>
          <textarea
            id="editor"
            part="editor"
            rows="1"
            enterkeyhint="done"
            style=${inlineStyle(this._getEditorStyle())}
            .value="${this._editValue}"
            @beforeinput="${this._handleEditorBeforeInput}"
            @input="${this._handleEditorInput}"
            @paste="${pasteLine}"
            @keydown="${this._handleEditorKeydown}"
            @blur="${this._handleEditorBlur}"
            ?readonly=${this._validation.asking}
            aria-label="${this._t('cellEditor')}"
            aria-invalid="${this._validationMessage ? 'true' : nothing}"
            aria-describedby="${this._validationMessage ? 'editor-error' : nothing}"
          ></textarea>
          ${this._isEditing && this._validationMessage
            ? html`<div
                id="editor-error"
                class="ls-validation-message"
                part="validation-message"
                style=${inlineStyle(this._getValidationMessageStyle())}
              >${this._validationMessage}</div>`
            : nothing}
          ${this._find.render()} ${this._filterMenu.render()} ${this._pasteSpecial.render()}
          ${this._valuesCard.render()} ${this._choicePicker.render()}
          ${this._names.render(this._handleNameSave)} ${this._cfManager.render()}

          ${this._dialogs.render()} ${this._lostEdit.render(notePlace(this._rowPane, activeCell.row, this._merges.spanOf(activeCell).end.row))}

          <div
            class="ls-grid ${this._rowsSnap ? '' : 'free-scroll'}"
            role="grid"
            aria-label="${this.gridLabel === 'Spreadsheet' ? this._t('gridLabel') : this.gridLabel}"
            aria-rowcount="${this.rows + 1}"
            aria-colcount="${this.cols + 1}"
            aria-readonly="${this.readOnly || (this._activeState.protection !== null && !this._hasUnlockedCell())}"
            aria-multiselectable="true"
            style=${inlineStyle({
              '--cols': String(this.cols),
              ...this._defaultSizeStyles(),
              'grid-template-columns': gridTemplateColumns(this._colAxis),
              ...this._scrollPadding(),
            })}
            tabindex="-1"
            @keydown="${this._handleGridKeydown}"
            @contextmenu="${this._handleContextMenu}"
            @paste="${({ clipboardData: d }: ClipboardEvent) => (this._clipboardManager.given = d && { html: d.getData('text/html'), text: d.getData('text/plain') })}"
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
          ${this._dialogs.shown || this._extensions.holdsFocus() ? this._announcement : (this._announcement = this._getAnnouncement(activeCell))}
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

  /** The sheet's own default sizes, for the cells and row headers. */
  private _defaultSizeStyles(): Record<string, string> {
    const { defaultRowHeight, defaultColWidth } = this._activeState;
    const styles: Record<string, string> = {};
    if (defaultRowHeight !== null) styles['--_cell-height'] = `${defaultRowHeight}px`;
    if (defaultColWidth !== null) styles['--_cell-width'] = `${defaultColWidth}px`;
    return styles;
  }

  /** Place a menu or popup under a cell. */
  private _popupStyle(cell: CellCoord): Record<string, string> {
    const { start, end } = this._merges.spanOf(cell);
    return popupStyle(this._rowPane, this._colPane, start.row, start.col, end.row);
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
            const edges = this._lines.heading('col', c);
            return html`
            <div
              class="ls-col-header ${c >= range.start.col && c <= range.end.col ? 'in-selection' : ''} ${this._frozenClasses(-1, c)} ${edges.classes}"
              style=${inlineStyle(c < this._frozenColCount ? { left: stickyLeft(this._colAxis, c) } : {})}
              role="columnheader"
              aria-colindex="${c + 2}"
              aria-label="${this._t('columnHeader', { col: colToLetter(c) })}${name ? `, ${name}` : ''}${edges.label}"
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
                @pointerdown="${this._resizer.start}"
                @dblclick="${this._resizer.fit}"
              ></div>
              ${edges.handle}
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
      (start, size) => ({ key: `g${start}`, row: start, gap: this._rowAxis.start(start + size) - this._rowAxis.start(start) })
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

  /** A row's height as a style, when it isn't the default one. */
  private _rowHeightStyle(row: number): Record<string, string> {
    const axis = this._rowAxis;
    const height = axis.size(row);
    return height === axis.defaultSize ? {} : { height: `${height}px` };
  }

  /** What is in a cell beside its text, and so the text that fits: for drawing it and for fitting its row. A merged cell has what its first cell has. */
  private _inCell(place: CellCoord, key: string, stored: CellData | undefined, merge: MergedCell | null) {
    const at = merge?.anchor ?? place;
    const cf = this._cf.resultFor(at.row, at.col);
    const filter = filterHeaderAt(this._activeState.filters, place.row, place.col);
    const locked = this._isCellLocked(key);
    const writable = !this.readOnly && !locked;
    const choice = writable && this._input.choicesAt(at) !== null;
    const added = this._extensions.cell(at, stored);
    const format = stored?.format;
    const room = cellRoom(format, filter || choice ? (filter && choice ? 48 : 26) : 0);
    const span = merge && mergedStyles(this._rowPane, this._colPane, merge);
    const width = span ? parseFloat(span.width) : this._colWidth(place.col);
    const text = this._texts.view(key, stored, {
      width: width - room.left - room.right - (cf?.icon ? 20 : 2),
      font: (cf?.format ? { ...format, ...cf.format } : format) ?? {},
    });
    const edges = merge ? mergedEdges(merge, this._borders!, this._rowAxis, this._colAxis) : edgesOf(place.row, place.col, this._borders!);
    return { cf, filter, locked, writable, choice, added, look: { room, edges }, text, span, width };
  }

  private _renderCell(row: number, c: number) {
    const merge = this._merges.mergeAt({ row, col: c });
    // What a merge covers is only room in the row
    if (merge && (merge.display?.row !== row || merge.display.col !== c)) return this._renderColumnSpacer(1);
    const isSelected = this._selection.isCellSelected(row, c);
    const isActive = this._selection.isCellActive(row, c);
    const isRefTarget = this._refMode && row === this._refCell.row && c === this._refCell.col;
    const at = merge?.anchor ?? { row, col: c };
    const key = cellKey(at.row, at.col);
    const stored = this._internalData.get(key);
    const { cf, filter, locked, writable, choice, added, look, text, span } = this._inCell({ row, col: c }, key, stored, merge);
    const corner = this._merges.displayOf(this._selection.range.end);
    // Not on a locked cell: what it would fill starts there
    const showFillHandle =
      !this.readOnly && !this._isEditing && !locked && row === corner.row && c === corner.col;
    const preview = this._fillPreview;
    const inFillPreview =
      preview !== null &&
      !isSelected &&
      row >= preview.start.row &&
      row <= preview.end.row &&
      c >= preview.start.col &&
      c <= preview.end.col;

    const filterHeader = filter !== undefined;
    const format = stored?.format;
    const apart = saidApart(text);
    const color = text.color && this._texts.colorOn(
      text.color,
      `${added?.classes ?? ''} ${stored?.readOnly ? 'read-only-cell' : ''} ${!locked && this._activeState.protection ? 'unlocked-cell' : ''}`,
      cf?.format.backgroundColor ?? format?.backgroundColor ?? added?.style?.['background-color']
    );
    const styles = cellStyles(format, cf?.format, { ...look, color });
    Object.assign(styles, span ?? this._rowHeightStyle(row));
    if (row < this._frozenRowCount) styles.top = this._stickyTop(row);
    if (c < this._frozenColCount) styles.left = stickyLeft(this._colAxis, c);
    const filtered = filter?.criteria.has(c) === true;
    const array = stored?.array;
    const hint = writable ? this._validationHint(at, choice) : '';
    const hasPopup = filterHeader || !!array || choice;
    const expanded = (filterHeader && this._filterMenu.isOpenFor(filter, c)) ||
      this._valuesCard.key === key || this._choicePicker.key === key;
    const presence = this._presenceAt(key);
    if (added?.style) for (const [name, value] of Object.entries(added.style)) styles[name] ??= value;

    return html`
      <div
        class="ls-cell ${isActive ? 'active-cell' : ''} ${isRefTarget ? 'ref-highlight' : ''} ${stored?.readOnly ? 'read-only-cell' : ''} ${!locked && this._activeState.protection ? 'unlocked-cell' : ''} ${inFillPreview ? 'fill-preview' : ''} ${filterHeader ? 'filter-header' : ''} ${choice ? 'choice-cell' : ''} ${cf ? conditionalClasses(cf) : ''} ${styles['background-color'] ? 'has-fill' : ''} ${array ? 'array-cell' : ''} ${added?.classes ?? ''} ${merge ? 'merged-cell' : ''} ${this._spillClasses(row, c)} ${this._frozenClasses(row, c, merge)}"
        role="gridcell"
        aria-colindex="${c + 2}"
        aria-colspan="${merge && merge.cols > 1 ? merge.cols : nothing}"
        aria-rowspan="${merge && merge.rows > 1 ? merge.rows : nothing}"
        aria-selected="${isSelected}"
        aria-readonly="${this.readOnly || locked}"
        aria-current="${isActive ? 'true' : nothing}"
        aria-invalid="${added?.invalid ? 'true' : nothing}"
        aria-haspopup="${hasPopup ? 'dialog' : nothing}"
        aria-expanded="${hasPopup ? String(expanded) : nothing}"
        data-row="${row}"
        data-col="${c}"
        data-key="${key}"
        tabindex="${isActive ? 0 : -1}"
        style=${inlineStyle(styles)}
        @pointerdown="${this._handleCellPointerDown}"
        @dblclick="${this._handleCellDblClick}"
      >
        ${cf ? conditionalGraphics(cf) : nothing}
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
        <span
          class="cell-text ${textClasses(text)} ${cf && conditionalHidesValue(cf) ? 'sr-only' : ''}"
          aria-hidden="${apart ? 'true' : nothing}"
          title="${text.title ?? nothing}"
        >${drawnText(text)}</span>
        ${apart ? html`<span class="sr-only ls-spoken">${text.said}</span>` : nothing}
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
    const filteredRow = this._activeState.filters.some(
      ({ criteria, range: { start, end } }) => criteria.size > 0 && row > start.row && row <= end.row
    );
    const height = this._rowHeightStyle(row);
    const edges = this._lines.heading('row', row);
    return html`
      <div class="ls-row" role="row" aria-rowindex="${row + 2}">
        <div
          class="ls-row-header ${inSelection ? 'in-selection' : ''} ${filteredRow ? 'filtered-row' : ''} ${this._frozenClasses(row, -1)} ${edges.classes}"
          style=${inlineStyle(row < this._frozenRowCount ? { ...height, top: this._stickyTop(row) } : height)}
          role="rowheader"
          aria-colindex="1"
          aria-label="${this._t('rowHeader', { row: row + 1 })}${edges.label}"
          aria-selected="${fullRow ? 'true' : nothing}"
          data-header-row="${row}"
          @pointerdown="${this._handleHeaderPointerDown}"
        >${row + 1}
          <div
            class="ls-row-resizer"
            aria-hidden="true"
            title="${this._l10n.t(this._l10n.strings.sizes.resizeRow)}"
            data-resize-row="${row}"
            @pointerdown="${this._resizer.start}"
            @dblclick="${this._resizer.fit}"
          ></div>
          ${edges.handle}
        </div>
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

  private _getAnnouncement(shown: CellCoord): string {
    const activeCell = this._merges.anchorOf(shown);
    const ref = `${colToLetter(activeCell.col)}${activeCell.row + 1}`;
    const display = this._saidText(activeCell);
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
      const last = needs && { row: activeCell.row + needs.rows - 1, col: activeCell.col + needs.cols - 1 };
      if (last && this._merges.intersecting({ start: activeCell, end: last }).length > 0) {
        base += `, ${this._l10n.t(this._l10n.strings.merges.spillBlocked)}`;
      } else if (needs) {
        base += `, ${this._t(
          activeCell.row + needs.rows > this.rows || activeCell.col + needs.cols > this.cols ? 'spillNoFit' : 'spillBlocked'
        )}`;
      }
    }
    const cf = this._cf.resultFor(activeCell.row, activeCell.col);
    if (cf && cf.labels.length > 0) base += `, ${cf.labels.join(', ')}`;
    const filterHeader = filterHeaderAt(this._activeState.filters, shown.row, shown.col);
    if (filterHeader) {
      base += `, ${this._t(filterHeader.criteria.has(shown.col) ? 'filterHeaderFilteredHint' : 'filterHeaderHint')}`;
    }
    const hint = this._activeValidationHint();
    if (hint) base += `, ${hint}`;

    const range = this._selection.range;
    return this._isOneCell(range) ? base : selectionText(base, range, this, (key, params) => this._t(key, params));
  }

  protected updated(): void {
    const { top, left } = this._scrollShift;
    if ((top || left) && this._grid) {
      this._scrollShift = { top: 0, left: 0 };
      if (top) this._grid.scrollTop += top;
      if (left) this._grid.scrollLeft += left;
    }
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
      const height = this._grid?.clientHeight ?? 0;
      const top = parseFloat(this._editor.style.top);
      this._editorGrowth = growField(this._editor, height / 2, Number.isFinite(top) ? height - top : Infinity);
    }
    if (this._isEditing && this._editor && !this._validation.asking) {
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
