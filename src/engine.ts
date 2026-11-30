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
export { FormulaEngine, RangeValue, RefValue, LambdaValue, isValidName, renameSheetInFormula } from './engine/formula-engine.js';
export type { FormulaEngineOptions, EngineSheetInput } from './engine/formula-engine.js';
export { HeadlessWorkbook, renderWorkbook } from './engine/headless.js';
export type { HeadlessLoadOptions, HeadlessFunction, RenderedCell, RenderedSheet, SheetCellsInput } from './engine/headless.js';
export { displayText, plainNumber } from './engine/display.js';
export type { DisplayOptions } from './engine/display.js';
export { parseWorkbook, migrateWorkbook, WorkbookError, WORKBOOK_VERSION, DEFAULT_WORKBOOK_LIMITS } from './engine/workbook.js';
export type {
  Workbook,
  WorkbookSheet,
  WorkbookCell,
  WorkbookName,
  WorkbookLimits,
  WorkbookProblem,
  SheetProtection,
} from './engine/workbook.js';
export { literalCell } from './utils/literal.js';
export type { LiteralCell, LiteralValue } from './utils/literal.js';
export { parseFormula, tokenizeFormula, sheetPrefix } from './engine/parser.js';
export { foldCase } from './engine/values.js';
export type { Node as FormulaNode, Token as FormulaToken, RefInfo, RefEnd } from './engine/parser.js';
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
  SheetInfo,
  WorkbookLoadDetail,
  SheetChangeDetail,
  SheetsChangeDetail,
  DefinedName,
  NamesChangeDetail,
  CellChangeDetail,
  SelectionChangeDetail,
  SelectionInfo,
  HistoryChangeDetail,
  DataChangeDetail,
  FormatChangeDetail,
  NumberFormatType,
  NumberFormatOptions,
  DataChangeOperation,
  CellEditStartDetail,
  ProposedChange,
  BeforeChangeDetail,
  CellValidator,
  ValidationErrorDetail,
  StructureChangeDetail,
  SortDirection,
  SortKey,
  SortOptions,
  SortDetail,
  ColumnResizeDetail,
  FreezeChangeDetail,
  FilterColumn,
  FilterInfo,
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
} from './types.js';
export { cellKey, parseKey, colToLetter, letterToCol, refToCoord, coordToRef, formatsEqual, formatNumber, dateToSerial, dateSerialToDate } from './types.js';
export { parseDelimited, serializeDelimited, quoteDelimitedField } from './utils/delimited.js';
export {
  adjustFormulaForStructureChange,
  shiftFormulaReferences,
  mapFormulaReferences,
  formatReference,
  renameNameInFormula,
} from './utils/references.js';
export type { StructureChange, ReferenceScope } from './utils/references.js';
export { listToFormula, arrayToFormula, listItemsOf, listToText, parseListText, looksLikeList } from './utils/list.js';
export type { ListItem } from './utils/list.js';
export { validateSheetName, nextSheetName, MAX_SHEET_NAME_LENGTH } from './utils/sheet-names.js';
export { compareSortValues, sortValueOf } from './utils/sort.js';
export type { SortValue } from './utils/sort.js';
export { parseInput } from './utils/input-parse.js';
export type { ParsedInput } from './utils/input-parse.js';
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
