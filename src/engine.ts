/**
 * `y11n-spreadsheet/engine`: everything that works without a browser. The
 * formula engine, the cell and workbook types and the pure utilities, with
 * no custom elements, no Lit and no DOM globals, so a server can compute
 * workbooks in Node (or a worker) with exactly the grid's results.
 *
 * Keep it that way: `tsconfig.engine.json` compiles this file without the DOM
 * library, `src/__tests__/engine-entry.test.ts` walks its imports, and
 * `scripts/check-engine-dist.mjs` loads the built file in plain Node.
 */
export { FormulaEngine, EvalTimeoutError, EvalLimitError, RangeValue, RefValue, LambdaValue, isValidName } from './engine/formula-engine.js';
export type { CellOverride, EngineCell, FormulaEngineOptions, EngineSheetInput, RowSet } from './engine/formula-engine.js';
export { HeadlessWorkbook, renderWorkbook } from './engine/headless.js';
export type { HeadlessCell, HeadlessGoal, HeadlessLoadOptions, HeadlessFunction, HeadlessOverride, InvalidCell, RenderedCell, RenderedChart, RenderedRow, RenderedSheet, SheetCellsInput } from './engine/headless.js';
export { displayCell, displayText, plainNumber } from './engine/display.js';
export type { DisplayOptions } from './engine/display.js';
export { parseWorkbook, migrateWorkbook, WorkbookError, WORKBOOK_VERSION, DEFAULT_WORKBOOK_LIMITS } from './engine/workbook.js';
export type {
  Workbook,
  WorkbookSheet,
  WorkbookCell,
  WorkbookName,
  WorkbookLimits,
  WorkbookProblem,
  WorkbookVersion,
} from './engine/workbook.js';
export { sheetFilters } from './engine/sheet-filters.js';
export type { SheetFilter } from './engine/sheet-filters.js';
export { effectiveMerges } from './merges/merge.js';
export { ruleAt } from './validation/rule.js';
export { commentThreads, threadsAt } from './comments/comment.js';
export type { CommentThread } from './comments/comment.js';
export type { LineRange } from './utils/line-ranges.js';
export { literalCell } from './utils/literal.js';
export type { LiteralCell, LiteralValue } from './utils/literal.js';
export { parseFormula, tokenizeFormula, sheetPrefix } from './engine/parser.js';
export { foldCase } from './engine/values.js';
export { isPivotFormula } from './pivot/formula.js';
export { goalSeek, goalSeekAsync } from './whatif/goal-seek.js';
export type { GoalSeekDriver, GoalSeekProblem, GoalSeekResult, GoalSeekStep } from './whatif/goal-seek.js';
export { scenarioSummary } from './whatif/scenarios.js';
export type { ScenarioSummaryLabels, ScenarioSummaryOptions, ScenarioSummaryRow } from './whatif/scenarios.js';
export type { ChartData, ChartSeriesData } from './charts/data.js';
export { PIVOT_SUMMARIES } from './pivot/model.js';
export type {
  PivotField,
  PivotFilter,
  PivotGrouping,
  PivotItem,
  PivotModel,
  PivotShareOf,
  PivotSummary,
  PivotTotals,
  PivotValue,
  PivotValueSort,
} from './pivot/model.js';
export type { ArrayLayout, LayoutGroup } from './engine/arrays.js';
export type { Node as FormulaNode, Token as FormulaToken, RefInfo, RefEnd, StructRef, StructItem } from './engine/parser.js';
export type {
  CellCoord,
  CellData,
  CellFormat,
  CellValue,
  GridData,
  SelectionRange,
  FormulaContext,
  FormulaFunction,
  FormulaArgumentKind,
  FormulaFunctionOptions,
  CellArray,
  CellArrayItem,
  ListConversionDetail,
  AddSheetOptions,
  SheetSizeOptions,
  SheetInfo,
  PivotTarget,
  BeforePivotChangeDetail,
  WorkbookLoadDetail,
  ResolvedName,
  RecalculateDetail,
  ViewportRange,
  SheetChangeDetail,
  SheetsChangeDetail,
  SheetProtection,
  ProtectionChangeDetail,
  DefinedName,
  NamesChangeDetail,
  CellChangeDetail,
  SelectionChangeDetail,
  SelectionInfo,
  HistoryChangeDetail,
  DataChangeDetail,
  FormatChangeDetail,
  OperationDetail,
  ApplyRemoteOptions,
  RejectTransactionOptions,
  Collaborator,
  PresenceChangeDetail,
  NumberFormatType,
  NumberFormatOptions,
  CellBorders,
  BorderEdge,
  BorderSide,
  BorderStyle,
  OverflowNumbers,
  RangeBorderChange,
  RangeEdge,
  DataChangeOperation,
  CellEditStartDetail,
  ProposedChange,
  BeforeChangeDetail,
  CellValidator,
  ValidationRule,
  ValidationErrorDetail,
  StructureChangeDetail,
  SortDirection,
  SortKey,
  SortOptions,
  SortDetail,
  ColumnResizeDetail,
  RowResizeDetail,
  VisibilityChangeDetail,
  FreezeChangeDetail,
  FilterColumn,
  FilterInfo,
  FilterTarget,
  FilterChangeDetail,
  ConditionalFormatRule,
  ConditionalFormatRuleInput,
  ConditionalFormatCondition,
  ConditionalFormatStyle,
  ConditionalFormatResult,
  ConditionalFormatPreset,
  ConditionalFormatChangeDetail,
  ConditionalOperand,
  ConditionalComparison,
  ConditionalTextOperator,
  ConditionalDatePeriod,
  ConditionalThreshold,
  ConditionalColorStop,
  ConditionalIconSetName,
  ObjectsChangeDetail,
  SheetTable,
  TableInfo,
  AddTableOptions,
  TableChanges,
  BeforeTableChangeDetail,
  TableStyle,
  TableStyleName,
  SheetPivot,
  SheetChart,
  ChartType,
  ChartAxis,
  ChartAnchor,
  ChartSeriesOptions,
  SheetSparkline,
  SheetScenario,
  ScenarioCell,
  SheetMerge,
  BeforeMergeChangeDetail,
  MergedRange,
  SheetValidation,
  SheetValidationOperator,
  SheetValidationType,
  BeforeCommentChangeDetail,
  BeforeValidationChangeDetail,
  SheetComment,
  SheetSlicer,
  AddChartOptions,
  ChartChanges,
  AddSparklinesOptions,
  BeforeChartChangeDetail,
  AddSlicerOptions,
  SlicerChanges,
  BeforeSlicerChangeDetail,
  BeforeScenarioChangeDetail,
  SharedObjectKind,
} from './types.js';
export { cellKey, parseKey, colToLetter, letterToCol, refToCoord, coordToRef, formatsEqual, formatNumber, formatGeneral, dateToSerial, dateSerialToDate } from './types.js';
export { MAX_FORMAT_CODE_LENGTH, formatCodeProblem, parseFormatCode } from './formats/code.js';
export type { FormatCodeProblem, FormatCodeReason, FormatSection, FormatToken, ParsedFormat, SectionKind } from './formats/code.js';
export { renderNumber, renderText } from './formats/render.js';
export type { RenderedFormat } from './formats/render.js';
export { formatCodeOf, numberFormatKind, optionsForCode } from './formats/options.js';
export type { NumberFormatKind } from './formats/options.js';
export { builtinFormatCode, builtinFormatId } from './formats/builtin.js';
export { canonicalizeFormatCode, localizeFormatCode } from './formats/localize.js';
export { BORDER_SIDES, BORDER_STYLES, borderPreset, edgeBetween, mergeBorders } from './formats/borders.js';
export type { BorderChange, BorderPreset } from './formats/borders.js';
export { mergeFormat } from './formats/merge.js';
export type { CellFormatChange, SelectionFormatChange } from './formats/merge.js';
export { parseDelimited, serializeDelimited, quoteDelimitedField } from './utils/delimited.js';
export {
  adjustFormulaForStructureChange,
  shiftFormulaReferences,
  mapFormulaReferences,
  formatReference,
  renameNameInFormula,
  renameSheetInFormula,
  shiftIndex,
} from './utils/references.js';
export type { StructureChange, ReferenceScope } from './utils/references.js';
export { listToFormula, arrayToFormula, listItemsOf, listToText, parseListText, looksLikeList } from './utils/list.js';
export type { ListItem } from './utils/list.js';
export { validateSheetName, sheetNameProblem, sheetNameMessage, nextSheetName, MAX_SHEET_NAME_LENGTH } from './utils/sheet-names.js';
export type { SheetNameProblem, SheetNameMessages } from './utils/sheet-names.js';
export { compareSortValues, sortValueOf, FOLDED_TEXT_ORDER } from './utils/sort.js';
export type { SortValue, TextOrder } from './utils/sort.js';
export { parseInput, parseLocalInput, canonicalLiteral } from './utils/input-parse.js';
export type { ParsedInput, LocalParsedInput } from './utils/input-parse.js';
export { resolveLocale, defineLocale, EN_US, TR_TR, CANONICAL_FORMULA_SYNTAX } from './locale/locale.js';
export type { LocaleDefinition, FormatCodeWords, FormulaSyntax, CurrencyPlacement } from './locale/locale.js';
export { localizeFormula, canonicalizeFormula } from './utils/formula-locale.js';
export type { FormulaTextProblem } from './utils/formula-locale.js';
export { seriesFor } from './utils/series.js';
export type { SeriesCell } from './utils/series.js';
export {
  ConditionalFormatEvaluator,
  normalizeConditionalRule,
  describeCondition,
  conditionalFormatPreset,
  adjustRulesForStructureChange,
  clearRulesInRange,
  rangeToA1,
  parseA1Range,
  ICON_SET_LABELS,
  ICON_SET_NAMES,
  HIGHLIGHT_STYLES,
} from './utils/conditional-format.js';
export type { ConditionalFormatSource } from './utils/conditional-format.js';
export {
  isSequenced,
  parseOperations,
  transformOperation,
  transformContext,
  invertOperation,
  OperationError,
  DEFAULT_OPERATION_LIMITS,
  OPERATIONS_VERSION,
} from './collab/operations.js';
export type {
  Operation,
  LwwOperation,
  SequencedOperation,
  CellWrite,
  SetCellsOperation,
  SetColumnWidthsOperation,
  SetRowHeightsOperation,
  SetHiddenOperation,
  SetDefaultSizesOperation,
  SetFrozenOperation,
  SetConditionalFormatsOperation,
  SetSheetMetaOperation,
  StructureOperation,
  SortOperation,
  AddSheetOperation,
  RemoveSheetOperation,
  RenameSheetOperation,
  MoveSheetOperation,
  SetNameOperation,
  RemoveNameOperation,
  RenameNameOperation,
  SetTableOperation,
  RemoveTableOperation,
  RenameTableOperation,
  RenameTableColumnOperation,
  SetObjectOperation,
  RemoveObjectOperation,
  RemovedTable,
  TableOperation,
  Transaction,
  TransactionSource,
  OperationLimits,
  TransformContext,
} from './collab/operations.js';
export { applyOperations } from './collab/apply.js';
export type { ApplyOptions } from './collab/apply.js';
export { CollabSession, operationFields } from './collab/session.js';
export type {
  CollabGrid,
  CollabSessionOptions,
  SequencedTransaction,
  SequencerMessage,
  SessionSnapshot,
  Submission,
} from './collab/session.js';
export { createMemorySequencer } from './collab/memory-sequencer.js';
export type {
  MemoryConnection,
  MemoryConnectOptions,
  MemorySequencer,
  MemorySequencerOptions,
} from './collab/memory-sequencer.js';
