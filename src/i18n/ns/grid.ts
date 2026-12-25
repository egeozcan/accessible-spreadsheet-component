import type { Message } from '../messages.js';

/**
 * Messages of the grid itself: announcements, status bar, find bar, menus,
 * Paste Special, editor messages. Announcements are read aloud by screen
 * readers, so each is a whole sentence; `{ref}`, `{range}` and `{col}` are
 * cell references and column letters, `{sheet}` and `{name}` names the user
 * chose. Key names in shortcuts (`Alt+Down`) are kept as on the keyboard.
 */
export interface GridStrings {
  /** The editor stays open: the formula has the locale's decimal separator where an argument separator belongs */
  strayDecimalSeparator: Message;

  // ─── The grid's own controls ───
  /** Accessible name of the grid when the host gives none (`grid-label`) */
  gridLabel: Message;
  /** Accessible name of the inline cell editor */
  cellEditor: Message;
  /** The corner header that selects the whole sheet */
  selectAll: Message;
  /** Accessible name of a column header: `{col}` is its letter */
  columnHeader: Message;
  /** Accessible name of a row header: `{row}` is its number */
  rowHeader: Message;
  /** Tooltip of a column header's resize handle */
  resizeTitle: Message;
  /** Tooltip of the button of a cell that holds several values */
  showValuesTitle: Message;
  /** Tooltip of a filter header's button */
  filterOptionsTitle: Message;
  /** Tooltip of a filter header's button when the column is filtered */
  filterOptionsFilteredTitle: Message;
  /** An OK button (filter menu, Paste Special) */
  ok: Message;
  /** A Cancel button (filter menu, Paste Special) */
  cancel: Message;
  /** A close button (values popup) */
  close: Message;

  // ─── What the active cell announces ───
  /** The active cell and what it shows */
  cellValue: Message;
  /** After a cell that holds several values: `{description}` is `arrayList`/`arrayTable`, `{keys}` the shortcut */
  arrayHint: Message;
  /** A cell filled by another cell's spilled result */
  spilledFrom: Message;
  /** A formula whose result spills: `{ref}` is the last cell it fills */
  spillsTo: Message;
  /** A #SPILL! result that would leave the sheet */
  spillNoFit: Message;
  /** A #SPILL! result blocked by values in the way */
  spillBlocked: Message;
  /** On a filter header cell */
  filterHeaderHint: Message;
  /** On a filter header cell of a filtered column */
  filterHeaderFilteredHint: Message;
  /** Whole columns selected: `{base}` is what the active cell announces */
  selectedColumn: Message;
  selectedColumns: Message;
  /** Whole rows selected: `{base}` is what the active cell announces */
  selectedRow: Message;
  selectedRows: Message;
  /** A block of cells: `{rows}` is `selectionRows`, `{cols}` is `selectionColumns` */
  selectedRange: Message;
  selectionRows: Message;
  selectionColumns: Message;
  /** A cell that holds a one-dimensional list of values */
  arrayList: Message;
  /** A cell that holds a two-dimensional array of values */
  arrayTable: Message;

  // ─── Values popup ───
  /** Accessible name of the popup: `{title}` is the cell and the path to a nested array */
  valuesIn: Message;
  /** A step into a nested array, in the popup's title */
  valuesItem: Message;
  /** The popup's heading: `{description}` is `arrayList`/`arrayTable` */
  valuesTitle: Message;
  /** Back out of a nested array */
  valuesBack: Message;
  /** An empty value */
  blankValue: Message;
  /** Values the popup leaves out */
  valuesMore: Message;

  // ─── General outcomes ───
  readOnly: Message;
  readOnlyNames: Message;
  /** A `before-…` listener cancelled the change */
  changeCancelled: Message;
  changeStale: Message;
  nothingChanged: Message;
  changeNotApplied: Message;

  // ─── Refusals: `{refusal}` is one of the `cannot…` messages ───
  refusedStructureProtected: Message;
  refusedSheetProtected: Message;
  cannotChangeNames: Message;
  cannotAddSheets: Message;
  cannotRenameSheets: Message;
  cannotDeleteSheets: Message;
  cannotMoveSheets: Message;
  cannotInsertRows: Message;
  cannotInsertColumns: Message;
  cannotDeleteRows: Message;
  cannotDeleteColumns: Message;
  cannotChangeConditionalFormats: Message;
  cannotFilter: Message;
  cannotUndo: Message;
  cannotRedo: Message;
  /** The user tried to change a locked cell of a protected sheet */
  cellLocked: Message;
  /** The user tried to change a read-only cell */
  cellReadOnly: Message;
  /** Cells left out of a paste, fill or clear */
  skippedLocked: Message;
  skippedReadOnly: Message;
  /** `{message}` comes from a validation rule or the host's `validateCell` */
  invalidValue: Message;
  invalidValueCancelled: Message;
  valuesRejected: Message;
  /** When `validateCell` throws */
  invalidValueFallback: Message;
  /** A single allowed value, chosen with the keyboard or the cell's dropdown. */
  validationChoices: Message;
  validationShortcut: Message;
  validationTitle: Message;
  /** Numeric limits as the reader writes them. */
  validationMinimum: Message;
  validationMaximum: Message;
  validationBetween: Message;
  /** `max`: a number as the reader writes it */
  textTooLong: Message;
  formulaTooLong: Message;
  /** A change that would rewrite a formula so that it is too long */
  formulaWouldBeTooLong: Message;
  /** Something of an object is not as a workbook can have it; a dialog says what where it can */
  notStorable: Message;
  /** At the field of a dialog */
  fieldTooLong: Message;

  // ─── Sheets ───
  sheetAdded: Message;
  tooManySheets: Message;
  noMoreRows: Message;
  noMoreColumns: Message;
  sheetRenamed: Message;
  sheetDeleted: Message;
  /** Another sheet is shown */
  /** `what`: a table, chart, ... by name */
  undone: Message;
  redone: Message;
  /** `what` of a paste or a fill, with whatever it brought along */
  aPaste: Message;
  aFill: Message;
  sheetShown: Message;
  sheetShownProtected: Message;
  /** Another sheet is shown while a formula is edited */
  sheetStillEditing: Message;
  /** `{ref}` is the edited cell with its sheet (`Sheet1!B2`) */
  sheetPickReference: Message;

  // ─── Names ───
  /** `{conflict}` is `conflictFormula`, `conflictName` or `conflictStored` */
  nameNotRenamed: Message;
  conflictFormula: Message;
  conflictName: Message;
  conflictStored: Message;
  nameAdded: Message;
  nameChanged: Message;
  /** Refusal of a change of tables, pivot tables and charts */
  cannotChangeObjects: Message;
  cannotChangeValidation: Message;
  cannotChangeComments: Message;
  /** A dialog takes a moment to load */
  dialogLoading: Message;
  /** A dialog could not be loaded */
  dialogFailed: Message;
  /** A dialog was loaded after the user had begun to type in a cell */
  dialogTooLate: Message;
  /** Another sheet was shown, or the workbook replaced, while it was loaded */
  dialogNotOpened: Message;
  /** Name of the menu of things to insert (Alt+Shift+N) */
  insertMenu: Message;
  /** Name of the menu of things to do with the data (Alt+Shift+D) */
  dataMenu: Message;
  nameIsTable: Message;
  nameTooLong: Message;
  nameDeleted: Message;
  nameNotCells: Message;
  /** A reference or name typed in the Name Box points outside the sheet */
  outsideSheet: Message;
  nameRefersTo: Message;
  notReferenceOrName: Message;
  /** The Name Box named the selection */
  namedSelection: Message;

  // ─── Formats ───
  noNumbers: Message;
  decimalPlaces: Message;
  /** Ctrl+Shift+1 */
  formatNumber: Message;
  /** Ctrl+Shift+3 */
  formatDate: Message;
  /** Ctrl+Shift+4 */
  formatCurrency: Message;
  /** Ctrl+Shift+5 */
  formatPercent: Message;
  /** Ctrl+Shift+` */
  formatGeneral: Message;

  // ─── Rows and columns ───
  cannotDeleteEveryRow: Message;
  cannotDeleteEveryColumn: Message;
  deleteRowsReadOnly: Message;
  deleteColumnsReadOnly: Message;
  deleteHiddenRows: Message;
  insertedRow: Message;
  insertedRows: Message;
  insertedColumn: Message;
  insertedColumns: Message;
  deletedRow: Message;
  deletedRows: Message;
  deletedColumn: Message;
  deletedColumns: Message;
  selectWholeRowsOrColumns: Message;

  // ─── Conditional formats ───
  /** `{rule}` is the rule's description */
  cfAdded: Message;
  cfCancelled: Message;
  cfTooMany: Message;
  cfNoneInSelection: Message;
  cfNothingCleared: Message;
  /** Whole sentence when nothing was cleared and `{kept}` (`cfKept`) explains why */
  cfNothingClearedWithKept: Message;
  /** Follows `cfNothingCleared` or `cfCleared` as a sentence of its own */
  cfKept: Message;
  /** `{parts}` is `cfRemoved`, `cfTrimmed`, or `cfClearedParts` */
  cfCleared: Message;
  /** Whole sentence when rules were cleared and `{kept}` (`cfKept`) were partially overlapping */
  cfClearedWithKept: Message;
  /** Combines `{removed}` (`cfRemoved`) and `{trimmed}` (`cfTrimmed`) */
  cfClearedParts: Message;
  cfRemoved: Message;
  cfTrimmed: Message;
  /** In the rule manager */
  cfRuleGone: Message;
  /** `{rule}` is the rule's description and range */
  cfRuleAdded: Message;
  cfRuleSaved: Message;
  cfRuleDeleted: Message;
  cfRuleMoved: Message;

  // ─── Sort ───
  nothingToSort: Message;
  alreadySorted: Message;
  sortLockedProtected: Message;
  sortReadOnly: Message;
  sortCancelled: Message;
  sortStale: Message;
  /** `{keys}` is `sortKeyAscending`/`sortKeyDescending`, joined with `sortKeysSeparator` */
  sorted: Message;
  /** Whole sentence when a header row was kept: `{header}` is `sortHeaderKept` */
  sortedWithHeader: Message;
  /** Whole sentence when hidden rows were skipped: `{hidden}` is `sortHiddenNotMoved` */
  sortedWithHidden: Message;
  /** Whole sentence when both a header row was kept and hidden rows were skipped */
  sortedWithHeaderAndHidden: Message;
  sortKeyAscending: Message;
  sortKeyDescending: Message;
  sortKeysSeparator: Message;
  /** Follows `sorted` as a sentence of its own */
  sortHeaderKept: Message;
  /** Follows `sorted` as a sentence of its own */
  sortHiddenNotMoved: Message;

  // ─── Filter ───
  filterRemoved: Message;
  /** A filter outcome followed by the calculation timeout warning. */
  filterWithCalculationStopped: Message;
  nothingToFilter: Message;
  /** A sheet with several filters, and the active cell is in none of them */
  whichFilter: Message;
  filterAdded: Message;
  filterCancelled: Message;
  filterUnchanged: Message;
  filterShowingAll: Message;
  filterShowing: Message;
  noFilterToReapply: Message;
  filterMenuClosed: Message;
  /** Accessible name of the filter menu: `{column}` is `filterColumn` or `filterColumnWithHeader` */
  filterMenuLabel: Message;
  filterColumn: Message;
  /** `{header}` is the header cell's text */
  filterColumnWithHeader: Message;
  sortAToZ: Message;
  sortZToA: Message;
  clearColumnFilter: Message;
  /** Accessible name of the filter menu's search box */
  searchValues: Message;
  /** Placeholder of the filter menu's search box */
  searchPlaceholder: Message;
  valuesToShow: Message;
  selectAllSearchResults: Message;
  selectAllValues: Message;
  /** The filter menu's entry for empty cells */
  blanks: Message;
  noMatchingValues: Message;
  valuesShownLimited: Message;
  valuesSelected: Message;

  // ─── Lists ───
  editingList: Message;
  /** The rule manager refused a rule; `{message}` is the reason (developer English from the rule check) */
  cfRuleRefused: Message;
  noTextToList: Message;
  noListsToText: Message;
  turnedIntoLists: Message;
  turnedIntoText: Message;

  // ─── Frozen panes ───
  nothingToFreeze: Message;
  panesUnfrozen: Message;
  freezeNoRoom: Message;
  /** `{what}` is `frozenRows` or `frozenColumns` */
  froze: Message;
  frozeBoth: Message;
  /** Rows from the first: `{count}` is the last row's number */
  frozenRows: Message;
  /** Columns from A: `{last}` is the last column's letter, `count` how many */
  frozenColumns: Message;

  // ─── Column widths ───
  resizeCancelled: Message;
  columnWidth: Message;
  columnsWidth: Message;
  columnFitted: Message;
  columnsFitted: Message;

  // ─── Editing ───
  editing: Message;
  /** Alt+Enter, after the line break */
  newLine: Message;
  editCommitted: Message;
  editCancelled: Message;
  /** Arrow keys started picking a reference into a formula */
  refMode: Message;
  selecting: Message;
  refModeEnded: Message;
  calculationStopped: Message;

  // ─── AutoSum ───
  noRoomBelow: Message;
  noRoomRight: Message;
  insertedSums: Message;

  // ─── Status bar and Alt+Shift+S ───
  summaryNeedsCells: Message;
  summary: Message;
  summaryCountOnly: Message;
  statusTitle: Message;
  statusAverage: Message;
  statusCount: Message;
  statusSum: Message;

  // ─── Presence (co-editors' cells and Alt+Shift+P) ───
  /** The name tag on a co-editor's cell: `{name}` is the first one there, `{count}` how many more */
  presenceTag: Message;
  /** After a cell's value, read on landing there: `{names}` is a list of co-editors' names ("Ana and Bo") */
  presenceHere: Message;
  /** The same, for co-editors editing that cell */
  presenceEditing: Message;
  /** After a cell's value when some co-editors are editing and others are viewing the same cell */
  presenceEditingAndHere: Message;
  /** Phrase used inside `presenceEditingAndHere` for the viewing co-editors */
  presenceHereClause: Message;
  /** Phrase used inside `presenceEditingAndHere` for the editing co-editors */
  presenceEditingClause: Message;
  /** Alt+Shift+P with nobody else in the workbook */
  presenceNobody: Message;
  /** Alt+Shift+P, one sentence per co-editor: `{sheet}` is a sheet name, `{ref}` a cell reference */
  presencePosition: Message;
  /** The same, for one who is editing */
  presencePositionEditing: Message;
  /** The same, for one on a sheet this grid does not have */
  presencePositionUnknown: Message;

  // ─── Clipboard ───
  cutStale: Message;
  cutBusy: Message;
  pasteStale: Message;
  /** `{keys}` is Ctrl+V or Cmd+V, which browsers let through */
  pasteUnreadable: Message;
  pasteBusy: Message;
  editWaitsForPaste: Message;
  noFormatsToPaste: Message;
  noValidationToPaste: Message;
  noCommentsToPaste: Message;
  pastedValidation: Message;
  pastedComments: Message;
  pastedValues: Message;
  pastedValuesTransposed: Message;
  pastedFormats: Message;
  pastedFormatsTransposed: Message;
  pastedCells: Message;
  pastedCellsTransposed: Message;
  pasteSpecialClosed: Message;
  pasteSpecialTitle: Message;
  /** The group of Paste Special's modes */
  pasteLegend: Message;
  pasteAll: Message;
  pasteValues: Message;
  pasteFormats: Message;
  pasteValidation: Message;
  pasteComments: Message;
  transpose: Message;

  // ─── Fill ───
  fillNeedsSeedsBelow: Message;
  fillNeedsSeedsRight: Message;
  noDataToFillAlong: Message;
  /** Ctrl+D / Ctrl+R and the fill handle */
  filled: Message;
  /** Double-click on the fill handle: down along the data next to it */
  filledAlong: Message;

  // ─── Find bar ───
  findLabel: Message;
  /** Accessible name and placeholder of the find box */
  find: Message;
  previousMatch: Message;
  previousMatchTitle: Message;
  nextMatch: Message;
  nextMatchTitle: Message;
  closeFind: Message;
  closeFindTitle: Message;
  noMatches: Message;
  matchPosition: Message;
}

export const gridEn: GridStrings = {
  strayDecimalSeparator: 'Separate arguments with {separator}',

  gridLabel: 'Spreadsheet',
  cellEditor: 'Cell editor',
  selectAll: 'Select all',
  columnHeader: 'Column {col}',
  rowHeader: 'Row {row}',
  resizeTitle: 'Drag to resize, double-click to fit (Alt+Shift+Left/Right, Alt+Shift+0)',
  showValuesTitle: 'Show values (Alt+Down)',
  filterOptionsTitle: 'Filter options (Alt+Down)',
  filterOptionsFilteredTitle: 'Filtered. Filter options (Alt+Down)',
  ok: 'OK',
  cancel: 'Cancel',
  close: 'Close',

  cellValue: '{ref}: {value}',
  arrayHint: '{description}. {keys} to show the values',
  spilledFrom: 'spilled from {ref}',
  spillsTo: 'spills to {ref}',
  spillNoFit: 'the result does not fit on the sheet',
  spillBlocked: 'the cells the result would fill are not empty',
  filterHeaderHint: 'Alt+Down for filter options',
  filterHeaderFilteredHint: 'filtered. Alt+Down for filter options',
  selectedColumn: '{base}, Column {first} selected',
  selectedColumns: '{base}, Columns {first} to {last} selected',
  selectedRow: '{base}, Row {first} selected',
  selectedRows: '{base}, Rows {first} to {last} selected',
  selectedRange: '{base}, {rows}, {cols} selected',
  selectionRows: { one: '{count} row', other: '{count} rows' },
  selectionColumns: { one: '{count} column', other: '{count} columns' },
  arrayList: { one: 'list of {count} item', other: 'list of {count} items' },
  arrayTable: 'array of {rows} rows and {cols} columns',

  valuesIn: 'Values in {title}',
  valuesItem: 'item {index}',
  valuesTitle: '{title}: {description}',
  valuesBack: 'Back',
  blankValue: '(blank)',
  valuesMore: 'and {count} more',

  readOnly: 'The spreadsheet is read-only',
  readOnlyNames: 'The spreadsheet is read-only: names cannot be changed',
  changeCancelled: 'Change cancelled',
  changeStale: 'Change not applied because the data changed',
  nothingChanged: 'Nothing changed',
  changeNotApplied: 'The change was not applied',

  refusedStructureProtected: '{refusal}: the workbook structure is protected',
  refusedSheetProtected: '{refusal}: {sheet} is protected',
  cannotChangeNames: 'Cannot change names',
  cannotAddSheets: 'Cannot add sheets',
  cannotRenameSheets: 'Cannot rename sheets',
  cannotDeleteSheets: 'Cannot delete sheets',
  cannotMoveSheets: 'Cannot move sheets',
  cannotInsertRows: 'Cannot insert rows',
  cannotInsertColumns: 'Cannot insert columns',
  cannotDeleteRows: 'Cannot delete rows',
  cannotDeleteColumns: 'Cannot delete columns',
  cannotChangeConditionalFormats: 'Cannot change conditional formats',
  cannotFilter: 'Cannot filter',
  cannotUndo: 'Cannot undo',
  cannotRedo: 'Cannot redo',
  cellLocked: '{ref} is locked: {sheet} is protected',
  cellReadOnly: '{ref} is read-only',
  skippedLocked: {
    one: '{count} locked cell was not changed: {sheet} is protected',
    other: '{count} locked cells were not changed: {sheet} is protected',
  },
  skippedReadOnly: { one: '{count} read-only cell was not changed', other: '{count} read-only cells were not changed' },
  invalidValue: 'Invalid value: {message}',
  invalidValueCancelled: 'Invalid value: {message}. Edit cancelled',
  valuesRejected: '{count} values were rejected: {message}',
  invalidValueFallback: 'Invalid value',
  validationChoices: 'Choose one of these values: {values}',
  validationShortcut: '{keys} to choose a value',
  validationTitle: 'Choose a value for {ref}',
  validationMinimum: 'Enter a number of at least {min}',
  validationMaximum: 'Enter a number of at most {max}',
  validationBetween: 'Enter a number from {min} to {max}',
  textTooLong: 'A cell holds at most {max} characters',
  formulaTooLong: 'A formula has at most {max} characters',
  formulaWouldBeTooLong: 'Nothing changed: a formula would get longer than {max} characters',
  notStorable: 'Nothing changed, as it couldn’t be saved with the workbook',
  fieldTooLong: 'This can have at most {max} characters; it has {count}',

  sheetAdded: 'Added {name}',
  tooManySheets: 'A workbook holds at most {max} sheets. Delete one to add another.',
  noMoreRows: 'The sheet can’t have more rows',
  noMoreColumns: 'The sheet can’t have more columns',
  sheetRenamed: 'Renamed {previous} to {name}',
  sheetDeleted: 'Deleted {name}',
  undone: 'Undone: {what}',
  redone: 'Redone: {what}',
  aPaste: 'paste',
  aFill: 'fill',
  sheetShown: '{name}, sheet {position} of {total}',
  sheetShownProtected: '{name}, sheet {position} of {total}, protected',
  sheetStillEditing: '{name}, still editing {ref}',
  sheetPickReference: '{name}. Pick a cell for the formula in {ref}; Enter finishes',

  nameNotRenamed: '{previous} was not renamed to {name}: {conflict} would no longer mean the same',
  conflictFormula: 'the formula in {ref}',
  conflictName: 'the name {name}',
  conflictStored: '{formula} (a conditional format, or a formula undo would bring back)',
  nameAdded: 'Name added: {name}',
  nameChanged: 'Name changed: {name}',
  cannotChangeObjects: 'Cannot change tables, pivot tables or charts',
  cannotChangeValidation: 'Cannot change data validation',
  cannotChangeComments: 'Cannot change comments',
  dialogLoading: 'Loading…',
  dialogFailed: 'This could not be loaded. Try again',
  dialogTooLate: 'The dialog was not opened, because you began to type',
  dialogNotOpened: 'The dialog was not opened, because what it was for is no longer shown',
  insertMenu: 'Insert',
  dataMenu: 'Data',
  nameIsTable: '{name} is the name of a table',
  nameTooLong: 'A name has at most {max} characters',
  nameDeleted: 'Name deleted: {name}',
  nameNotCells: '{name} does not refer to cells',
  outsideSheet: '{name} is outside the sheet',
  nameRefersTo: '{name} does not refer to cells: it is {refersTo}',
  notReferenceOrName: '{name} is not a cell reference or a valid name',
  namedSelection: 'Named {ref} {name}',

  noNumbers: 'No numbers in the selection',
  decimalPlaces: { one: '{count} decimal place', other: '{count} decimal places' },
  formatNumber: 'Number format',
  formatDate: 'Date format',
  formatCurrency: 'Currency format',
  formatPercent: 'Percent format',
  formatGeneral: 'General format',

  cannotDeleteEveryRow: 'Cannot delete every row',
  cannotDeleteEveryColumn: 'Cannot delete every column',
  deleteRowsReadOnly: 'Cannot delete: the rows contain read-only cells',
  deleteColumnsReadOnly: 'Cannot delete: the columns contain read-only cells',
  deleteHiddenRows: 'Cannot delete: some of the rows are hidden by the filter',
  insertedRow: 'Inserted row {first}',
  insertedRows: 'Inserted rows {first} to {last}',
  insertedColumn: 'Inserted column {first}',
  insertedColumns: 'Inserted columns {first} to {last}',
  deletedRow: 'Deleted row {first}',
  deletedRows: 'Deleted rows {first} to {last}',
  deletedColumn: 'Deleted column {first}',
  deletedColumns: 'Deleted columns {first} to {last}',
  selectWholeRowsOrColumns: 'Select entire rows with Shift+Space or columns with Ctrl+Space first',

  cfAdded: 'Conditional format added to {range}: {rule}',
  cfCancelled: 'Conditional format change cancelled',
  cfTooMany: 'The sheet can’t have more conditional formats',
  cfNoneInSelection: 'No conditional formats in the selection',
  cfNothingCleared: 'Nothing cleared',
  cfNothingClearedWithKept: 'Nothing cleared. {kept}',
  cfKept: {
    one: '{count} rule only partly in the selection was kept',
    other: '{count} rules only partly in the selection were kept',
  },
  cfCleared: 'Conditional formats cleared from the selection: {parts}',
  cfClearedWithKept: 'Conditional formats cleared from the selection: {parts}. {kept}',
  cfClearedParts: '{removed}, {trimmed}',
  cfRemoved: { one: '{count} rule removed', other: '{count} rules removed' },
  cfTrimmed: { one: '{count} rule trimmed', other: '{count} rules trimmed' },
  cfRuleGone: 'That rule no longer exists',
  cfRuleAdded: 'Rule added: {rule}',
  cfRuleSaved: 'Rule saved: {rule}',
  cfRuleDeleted: 'Rule deleted: {rule}',
  cfRuleMoved: 'Rule moved to position {position} of {total}',

  nothingToSort: 'Nothing to sort',
  alreadySorted: 'Already sorted',
  sortLockedProtected: 'Cannot sort: {sheet} is protected and the rows to move contain locked cells',
  sortReadOnly: 'Cannot sort: the rows to move contain read-only cells',
  sortCancelled: 'Sort cancelled',
  sortStale: 'Sort not applied because the data changed',
  sorted: 'Sorted {range} by {keys}',
  sortedWithHeader: 'Sorted {range} by {keys}. {header}',
  sortedWithHidden: 'Sorted {range} by {keys}. {hidden}',
  sortedWithHeaderAndHidden: 'Sorted {range} by {keys}. {header}. {hidden}',
  sortKeyAscending: 'column {col}, ascending',
  sortKeyDescending: 'column {col}, descending',
  sortKeysSeparator: ', then ',
  sortHeaderKept: 'Row {row} kept as the header',
  sortHiddenNotMoved: { one: '{count} hidden row was not moved', other: '{count} hidden rows were not moved' },

  filterRemoved: 'Filter removed',
  filterWithCalculationStopped: '{summary}. {stopped}',
  nothingToFilter: 'Nothing to filter: select a table whose first row has its headers',
  whichFilter: 'The sheet has several filters: go to a cell of the one you mean',
  filterAdded: 'Filter added to {range}. Press Alt+Down on a header cell for filter options',
  filterCancelled: 'Filter change cancelled',
  filterUnchanged: 'Filter unchanged',
  filterShowingAll: 'Showing all {total} rows',
  filterShowing: 'Showing {shown} of {total} rows',
  noFilterToReapply: 'There is no filter to reapply',
  filterMenuClosed: 'Filter menu closed',
  filterMenuLabel: 'Filter {column}',
  filterColumn: 'column {col}',
  filterColumnWithHeader: 'column {col}, {header}',
  sortAToZ: 'Sort A to Z',
  sortZToA: 'Sort Z to A',
  clearColumnFilter: 'Clear filter from column {col}',
  searchValues: 'Search values',
  searchPlaceholder: 'Search',
  valuesToShow: 'Values to show',
  selectAllSearchResults: '(Select all search results)',
  selectAllValues: '(Select all)',
  blanks: '(Blanks)',
  noMatchingValues: 'No matching values',
  valuesShownLimited: 'Showing {shown} of {total} values. Search to narrow the list.',
  valuesSelected: '{checked} of {total} values selected',

  editingList: 'Editing {ref} as a list. Separate the items with commas',
  cfRuleRefused: '{message}',
  noTextToList: 'No text to turn into lists',
  noListsToText: 'No lists to turn into text',
  turnedIntoLists: { one: 'Turned {count} cell into a list', other: 'Turned {count} cells into lists' },
  turnedIntoText: { one: 'Turned {count} list into text', other: 'Turned {count} lists into text' },

  nothingToFreeze: 'Nothing to freeze: move below or right of the rows and columns to keep in view',
  panesUnfrozen: 'Panes unfrozen',
  freezeNoRoom: 'Cannot freeze: the frozen area would not fit on screen',
  froze: 'Froze {what}',
  frozeBoth: 'Froze {rows} and {cols}',
  frozenRows: { one: 'row 1', other: 'rows 1 to {count}' },
  frozenColumns: { one: 'column A', other: 'columns A to {last}' },

  resizeCancelled: 'Resize cancelled',
  columnWidth: 'Column {col} width {width} pixels',
  columnsWidth: 'Columns {first} to {last} width {width} pixels',
  columnFitted: 'Column {col} resized to fit their content',
  columnsFitted: 'Columns {first} to {last} resized to fit their content',

  editing: 'Editing {ref}',
  newLine: 'New line',
  editCommitted: 'Edit committed',
  editCancelled: 'Edit cancelled',
  refMode: 'Reference selection mode. Selecting {ref}',
  selecting: 'Selecting {ref}',
  refModeEnded: 'Reference selection ended',
  calculationStopped: 'Calculation took too long and was stopped. Formulas it did not finish show #BUSY! and are calculated again after the next change',

  noRoomBelow: 'No room below the selection for the sums',
  noRoomRight: 'No room right of the selection for the sum',
  insertedSums: { one: 'Inserted a sum', other: 'Inserted {count} sums' },

  summaryNeedsCells: 'Select two or more filled cells for a sum, average and count',
  summary: 'Sum {sum}, Average {average}, Count {count}',
  summaryCountOnly: 'Count {count}, no numbers',
  statusTitle: 'Alt+Shift+S reads these out',
  statusAverage: 'Average: {value}',
  statusCount: 'Count: {value}',
  statusSum: 'Sum: {value}',
  presenceTag: { zero: '{name}', one: '{name} +{count}', other: '{name} +{count}' },
  presenceHere: { one: ', {names} is here', other: ', {names} are here' },
  presenceEditing: { one: ', {names} is editing', other: ', {names} are editing' },
  presenceEditingAndHere: ', {editing}, {here}',
  presenceHereClause: { one: '{names} is here', other: '{names} are here' },
  presenceEditingClause: { one: '{names} is editing', other: '{names} are editing' },
  presenceNobody: 'No one else is here',
  presencePosition: '{name}: {sheet} {ref}.',
  presencePositionEditing: '{name}: {sheet} {ref}, editing.',
  presencePositionUnknown: '{name}: on a sheet not shown here.',

  cutStale: 'Cut not applied because the data changed',
  cutBusy: 'Cut not applied because another change is in progress',
  pasteUnreadable: 'The browser doesn’t let this command read the clipboard. Press {keys} to paste',
  pasteStale: 'Paste not applied because rows, columns, the filter or data changed',
  pasteBusy: 'Paste not applied because another change is in progress',
  editWaitsForPaste: 'Still pasting. The edit stays open until the paste is done',
  noFormatsToPaste: 'The clipboard has no formats to paste',
  noValidationToPaste: 'The copied cells have no data validation to paste',
  noCommentsToPaste: 'The copied cells have no comments to paste',
  pastedValidation: 'Pasted data validation',
  pastedComments: 'Pasted comments',
  pastedValues: 'Pasted values',
  pastedValuesTransposed: 'Pasted values, transposed',
  pastedFormats: 'Pasted formats',
  pastedFormatsTransposed: 'Pasted formats, transposed',
  pastedCells: 'Pasted cells',
  pastedCellsTransposed: 'Pasted cells, transposed',
  pasteSpecialClosed: 'Paste Special closed',
  pasteSpecialTitle: 'Paste Special',
  pasteLegend: 'Paste',
  pasteAll: 'All',
  pasteValues: 'Values',
  pasteFormats: 'Formats',
  pasteValidation: 'Validation',
  pasteComments: 'Comments',
  transpose: 'Transpose',

  fillNeedsSeedsBelow: 'Select the cells to continue and the empty cells below them',
  fillNeedsSeedsRight: 'Select the cells to continue and the empty cells to the right of them',
  noDataToFillAlong: 'No data next to the selection to fill along',
  filled: { one: 'Filled {count} cell', other: 'Filled {count} cells' },
  filledAlong: 'Filled {count} cells',

  findLabel: 'Find in spreadsheet',
  find: 'Find',
  previousMatch: 'Previous match',
  previousMatchTitle: 'Previous match (Shift+Enter)',
  nextMatch: 'Next match',
  nextMatchTitle: 'Next match (Enter)',
  closeFind: 'Close find',
  closeFindTitle: 'Close (Escape)',
  noMatches: 'No matches',
  matchPosition: '{index} of {total}',
};

export const gridTr: GridStrings = {
  strayDecimalSeparator: 'Bağımsız değişkenleri {separator} ile ayırın',

  gridLabel: 'Elektronik tablo',
  cellEditor: 'Hücre düzenleyici',
  selectAll: 'Tümünü seç',
  columnHeader: 'Sütun {col}',
  rowHeader: 'Satır {row}',
  resizeTitle: 'Boyutlandırmak için sürükleyin, sığdırmak için çift tıklayın (Alt+Shift+Left/Right, Alt+Shift+0)',
  showValuesTitle: 'Değerleri göster (Alt+Down)',
  filterOptionsTitle: 'Filtre seçenekleri (Alt+Down)',
  filterOptionsFilteredTitle: 'Filtrelendi. Filtre seçenekleri (Alt+Down)',
  ok: 'Tamam',
  cancel: 'İptal',
  close: 'Kapat',

  cellValue: '{ref}: {value}',
  arrayHint: '{description}. Değerleri göstermek için {keys}',
  spilledFrom: '{ref} hücresinden taşan',
  spillsTo: '{ref} hücresine kadar taşar',
  spillNoFit: 'sonuç sayfaya sığmıyor',
  spillBlocked: 'sonucun dolduracağı hücreler boş değil',
  filterHeaderHint: 'filtre seçenekleri için Alt+Down',
  filterHeaderFilteredHint: 'filtrelendi. Filtre seçenekleri için Alt+Down',
  selectedColumn: '{base}, {first} sütunu seçili',
  selectedColumns: '{base}, {first} ile {last} arasındaki sütunlar seçili',
  selectedRow: '{base}, satır {first} seçili',
  selectedRows: '{base}, {first} ile {last} arasındaki satırlar seçili',
  selectedRange: '{base}, {rows}, {cols} seçili',
  selectionRows: '{count} satır',
  selectionColumns: '{count} sütun',
  arrayList: '{count} öğeli liste',
  arrayTable: '{rows} satır, {cols} sütunluk dizi',

  valuesIn: '{title} içindeki değerler',
  valuesItem: '{index}. öğe',
  valuesTitle: '{title}: {description}',
  valuesBack: 'Geri',
  blankValue: '(boş)',
  valuesMore: 've {count} tane daha',

  readOnly: 'Elektronik tablo salt okunur',
  readOnlyNames: 'Elektronik tablo salt okunur: adlar değiştirilemez',
  changeCancelled: 'Değişiklik iptal edildi',
  changeStale: 'Veriler değiştiği için değişiklik uygulanmadı',
  nothingChanged: 'Hiçbir şey değişmedi',
  changeNotApplied: 'Değişiklik uygulanmadı',

  refusedStructureProtected: '{refusal}: çalışma kitabının yapısı korumalı',
  refusedSheetProtected: '{refusal}: {sheet} korumalı',
  cannotChangeNames: 'Adlar değiştirilemez',
  cannotAddSheets: 'Sayfa eklenemez',
  cannotRenameSheets: 'Sayfalar yeniden adlandırılamaz',
  cannotDeleteSheets: 'Sayfalar silinemez',
  cannotMoveSheets: 'Sayfalar taşınamaz',
  cannotInsertRows: 'Satır eklenemez',
  cannotInsertColumns: 'Sütun eklenemez',
  cannotDeleteRows: 'Satırlar silinemez',
  cannotDeleteColumns: 'Sütunlar silinemez',
  cannotChangeConditionalFormats: 'Koşullu biçimler değiştirilemez',
  cannotFilter: 'Filtre uygulanamaz',
  cannotUndo: 'Geri alınamaz',
  cannotRedo: 'Yinelenemez',
  cellLocked: '{ref} kilitli: {sheet} korumalı',
  cellReadOnly: '{ref} salt okunur',
  skippedLocked: '{count} kilitli hücre değiştirilmedi: {sheet} korumalı',
  skippedReadOnly: '{count} salt okunur hücre değiştirilmedi',
  invalidValue: 'Geçersiz değer: {message}',
  invalidValueCancelled: 'Geçersiz değer: {message}. Düzenleme iptal edildi',
  valuesRejected: '{count} değer reddedildi: {message}',
  invalidValueFallback: 'Geçersiz değer',
  validationChoices: 'Şu değerlerden birini seçin: {values}',
  validationShortcut: 'Bir değer seçmek için {keys}',
  validationTitle: '{ref} için bir değer seçin',
  validationMinimum: '{min} veya daha büyük bir sayı girin',
  validationMaximum: '{max} veya daha küçük bir sayı girin',
  validationBetween: '{min} ile {max} arasında bir sayı girin',
  textTooLong: 'Bir hücrede en çok {max} karakter olabilir',
  formulaTooLong: 'Bir formülde en çok {max} karakter olabilir',
  formulaWouldBeTooLong: 'Hiçbir şey değişmedi: bir formül {max} karakterden uzun olurdu',
  notStorable: 'Hiçbir şey değişmedi, çünkü çalışma kitabıyla kaydedilemezdi',
  fieldTooLong: 'Burada en çok {max} karakter olabilir; şimdi {count} karakter var',

  sheetAdded: '{name} eklendi',
  tooManySheets: 'Bir çalışma kitabında en çok {max} sayfa olabilir. Yeni bir sayfa eklemek için birini silin.',
  noMoreRows: 'Sayfaya daha fazla satır eklenemez',
  noMoreColumns: 'Sayfaya daha fazla sütun eklenemez',
  sheetRenamed: '{previous} sayfasının adı {name} olarak değiştirildi',
  sheetDeleted: '{name} silindi',
  undone: 'Geri alındı: {what}',
  redone: 'Yinelendi: {what}',
  aPaste: 'yapıştırma',
  aFill: 'doldurma',
  sheetShown: '{name}, {total} sayfanın {position}. sayfası',
  sheetShownProtected: '{name}, {total} sayfanın {position}. sayfası, korumalı',
  sheetStillEditing: '{name}, {ref} hâlâ düzenleniyor',
  sheetPickReference: '{name}. {ref} hücresindeki formül için bir hücre seçin; Enter ile bitirin',

  nameNotRenamed: '{previous} adı {name} olarak değiştirilmedi: {conflict} artık aynı anlama gelmezdi',
  conflictFormula: '{ref} hücresindeki formül',
  conflictName: '{name} adı',
  conflictStored: '{formula} (bir koşullu biçim ya da geri almanın geri getireceği bir formül)',
  nameAdded: 'Ad eklendi: {name}',
  nameChanged: 'Ad değiştirildi: {name}',
  cannotChangeObjects: 'Tablolar, pivot tablolar ve grafikler değiştirilemez',
  cannotChangeValidation: 'Veri doğrulama değiştirilemez',
  cannotChangeComments: 'Yorumlar değiştirilemez',
  dialogLoading: 'Yükleniyor…',
  dialogFailed: 'Yüklenemedi. Yeniden deneyin',
  dialogTooLate: 'Yazmaya başladığınız için pencere açılmadı',
  dialogNotOpened: 'Pencerenin ilgili olduğu yer artık gösterilmediği için pencere açılmadı',
  insertMenu: 'Ekle',
  dataMenu: 'Veri',
  nameIsTable: '{name} bir tablonun adı',
  nameTooLong: 'Bir ad en çok {max} karakter olabilir',
  nameDeleted: 'Ad silindi: {name}',
  nameNotCells: '{name} hücrelere başvurmuyor',
  outsideSheet: '{name} sayfanın dışında',
  nameRefersTo: '{name} hücrelere başvurmuyor: değeri {refersTo}',
  notReferenceOrName: '{name} bir hücre başvurusu ya da geçerli bir ad değil',
  namedSelection: '{ref} aralığına {name} adı verildi',

  noNumbers: 'Seçimde sayı yok',
  decimalPlaces: '{count} ondalık basamak',
  formatNumber: 'Sayı biçimi',
  formatDate: 'Tarih biçimi',
  formatCurrency: 'Para birimi biçimi',
  formatPercent: 'Yüzde biçimi',
  formatGeneral: 'Genel biçim',

  cannotDeleteEveryRow: 'Tüm satırlar silinemez',
  cannotDeleteEveryColumn: 'Tüm sütunlar silinemez',
  deleteRowsReadOnly: 'Silinemez: satırlarda salt okunur hücreler var',
  deleteColumnsReadOnly: 'Silinemez: sütunlarda salt okunur hücreler var',
  deleteHiddenRows: 'Silinemez: satırların bazıları filtreyle gizlenmiş',
  insertedRow: 'Satır {first} eklendi',
  insertedRows: '{first} ile {last} arasındaki satırlar eklendi',
  insertedColumn: '{first} sütunu eklendi',
  insertedColumns: '{first} ile {last} arasındaki sütunlar eklendi',
  deletedRow: 'Satır {first} silindi',
  deletedRows: '{first} ile {last} arasındaki satırlar silindi',
  deletedColumn: '{first} sütunu silindi',
  deletedColumns: '{first} ile {last} arasındaki sütunlar silindi',
  selectWholeRowsOrColumns: 'Önce Shift+Space ile tüm satırları ya da Ctrl+Space ile tüm sütunları seçin',

  cfAdded: '{range} aralığına koşullu biçim eklendi: {rule}',
  cfCancelled: 'Koşullu biçim değişikliği iptal edildi',
  cfTooMany: 'Sayfaya daha fazla koşullu biçim eklenemez',
  cfNoneInSelection: 'Seçimde koşullu biçim yok',
  cfNothingCleared: 'Hiçbir şey temizlenmedi',
  cfNothingClearedWithKept: 'Hiçbir şey temizlenmedi. {kept}',
  cfKept: 'Seçimle yalnızca kısmen örtüşen {count} kural korundu',
  cfCleared: 'Seçimden koşullu biçimler temizlendi: {parts}',
  cfClearedWithKept: 'Seçimden koşullu biçimler temizlendi: {parts}. {kept}',
  cfClearedParts: '{removed}, {trimmed}',
  cfRemoved: '{count} kural kaldırıldı',
  cfTrimmed: '{count} kural daraltıldı',
  cfRuleGone: 'Bu kural artık yok',
  cfRuleAdded: 'Kural eklendi: {rule}',
  cfRuleSaved: 'Kural kaydedildi: {rule}',
  cfRuleDeleted: 'Kural silindi: {rule}',
  cfRuleMoved: 'Kural, {total} kural içinde {position}. sıraya taşındı',

  nothingToSort: 'Sıralanacak bir şey yok',
  alreadySorted: 'Zaten sıralı',
  sortLockedProtected: 'Sıralanamaz: {sheet} korumalı ve taşınacak satırlarda kilitli hücreler var',
  sortReadOnly: 'Sıralanamaz: taşınacak satırlarda salt okunur hücreler var',
  sortCancelled: 'Sıralama iptal edildi',
  sortStale: 'Veriler değiştiği için sıralama uygulanmadı',
  sorted: '{range} sıralandı: {keys}',
  sortedWithHeader: '{range} sıralandı: {keys}. {header}',
  sortedWithHidden: '{range} sıralandı: {keys}. {hidden}',
  sortedWithHeaderAndHidden: '{range} sıralandı: {keys}. {header}. {hidden}',
  sortKeyAscending: '{col} sütunu, artan',
  sortKeyDescending: '{col} sütunu, azalan',
  sortKeysSeparator: ', ardından ',
  sortHeaderKept: 'Satır {row} başlık olarak bırakıldı',
  sortHiddenNotMoved: '{count} gizli satır taşınmadı',

  filterRemoved: 'Filtre kaldırıldı',
  filterWithCalculationStopped: '{summary}. {stopped}',
  nothingToFilter: 'Filtrelenecek bir şey yok: ilk satırında başlıklar olan bir tablo seçin',
  whichFilter: 'Sayfada birden çok filtre var: istediğiniz filtrenin bir hücresine gidin',
  filterAdded: '{range} aralığına filtre eklendi. Filtre seçenekleri için bir başlık hücresinde Alt+Down tuşlarına basın',
  filterCancelled: 'Filtre değişikliği iptal edildi',
  filterUnchanged: 'Filtre değişmedi',
  filterShowingAll: '{total} satırın tümü gösteriliyor',
  filterShowing: '{total} satırdan {shown} tanesi gösteriliyor',
  noFilterToReapply: 'Yeniden uygulanacak filtre yok',
  filterMenuClosed: 'Filtre menüsü kapatıldı',
  filterMenuLabel: 'Filtre: {column}',
  filterColumn: '{col} sütunu',
  filterColumnWithHeader: '{col} sütunu, {header}',
  sortAToZ: "A'dan Z'ye Sırala",
  sortZToA: "Z'den A'ya Sırala",
  clearColumnFilter: '{col} sütunundan filtreyi temizle',
  searchValues: 'Değerlerde ara',
  searchPlaceholder: 'Ara',
  valuesToShow: 'Gösterilecek değerler',
  selectAllSearchResults: '(Tüm arama sonuçlarını seç)',
  selectAllValues: '(Tümünü Seç)',
  blanks: '(Boş)',
  noMatchingValues: 'Eşleşen değer yok',
  valuesShownLimited: '{total} değerden {shown} tanesi gösteriliyor. Listeyi daraltmak için arayın.',
  valuesSelected: '{total} değerden {checked} tanesi seçili',

  editingList: '{ref} liste olarak düzenleniyor. Öğeleri noktalı virgülle ayırın',
  cfRuleRefused: 'Kural kaydedilemedi: {message}',
  noTextToList: 'Listeye dönüştürülecek metin yok',
  noListsToText: 'Metne dönüştürülecek liste yok',
  turnedIntoLists: '{count} hücre listeye dönüştürüldü',
  turnedIntoText: '{count} liste metne dönüştürüldü',

  nothingToFreeze: 'Dondurulacak bir şey yok: görünür kalacak satır ve sütunların altına veya sağına geçin',
  panesUnfrozen: 'Bölmeler çözüldü',
  freezeNoRoom: 'Dondurulamaz: dondurulan alan ekrana sığmaz',
  froze: '{what} donduruldu',
  frozeBoth: '{rows} ve {cols} donduruldu',
  frozenRows: { one: 'satır 1', other: '1 ile {count} arasındaki satırlar' },
  frozenColumns: { one: 'A sütunu', other: 'A ile {last} arasındaki sütunlar' },

  resizeCancelled: 'Yeniden boyutlandırma iptal edildi',
  columnWidth: '{col} sütununun genişliği {width} piksel',
  columnsWidth: '{first} ile {last} arasındaki sütunların genişliği {width} piksel',
  columnFitted: '{col} sütunu içeriğine sığacak şekilde boyutlandırıldı',
  columnsFitted: '{first} ile {last} arasındaki sütunlar içeriklerine sığacak şekilde boyutlandırıldı',

  editing: '{ref} düzenleniyor',
  newLine: 'Yeni satır',
  editCommitted: 'Düzenleme kaydedildi',
  editCancelled: 'Düzenleme iptal edildi',
  refMode: 'Başvuru seçme modu. {ref} seçiliyor',
  selecting: '{ref} seçiliyor',
  refModeEnded: 'Başvuru seçme sona erdi',
  calculationStopped: 'Hesaplama çok uzun sürdüğü için durduruldu. Bitirilemeyen formüller #BUSY! gösteriyor ve bir sonraki değişiklikte yeniden hesaplanacak',

  noRoomBelow: 'Seçimin altında toplamlar için yer yok',
  noRoomRight: 'Seçimin sağında toplam için yer yok',
  insertedSums: { one: 'Toplam eklendi', other: '{count} toplam eklendi' },

  summaryNeedsCells: 'Toplam, ortalama ve sayı için iki veya daha fazla dolu hücre seçin',
  summary: 'Toplam {sum}, Ortalama {average}, Sayı {count}',
  summaryCountOnly: 'Sayı {count}, sayısal değer yok',
  statusTitle: 'Alt+Shift+S bunları sesli okur',
  statusAverage: 'Ortalama: {value}',
  statusCount: 'Sayı: {value}',
  statusSum: 'Toplam: {value}',
  presenceTag: { zero: '{name}', one: '{name} +{count}', other: '{name} +{count}' },
  presenceHere: { one: ', {names} burada', other: ', {names} buradalar' },
  presenceEditing: { one: ', {names} düzenliyor', other: ', {names} düzenliyorlar' },
  presenceEditingAndHere: ', {editing}, {here}',
  presenceHereClause: { one: '{names} burada', other: '{names} buradalar' },
  presenceEditingClause: { one: '{names} düzenliyor', other: '{names} düzenliyorlar' },
  presenceNobody: 'Burada başka kimse yok',
  presencePosition: '{name}: {sheet} {ref}.',
  presencePositionEditing: '{name}: {sheet} {ref}, düzenliyor.',
  presencePositionUnknown: '{name}: burada gösterilmeyen bir sayfada.',

  cutStale: 'Veriler değiştiği için kesme uygulanmadı',
  cutBusy: 'Başka bir değişiklik sürdüğü için kesme uygulanmadı',
  pasteUnreadable: 'Tarayıcı bu komutun panoyu okumasına izin vermiyor. Yapıştırmak için {keys} tuşlarına basın',
  pasteStale: 'Satırlar, sütunlar, filtre veya veriler değiştiği için yapıştırma uygulanmadı',
  pasteBusy: 'Başka bir değişiklik sürdüğü için yapıştırma uygulanmadı',
  editWaitsForPaste: 'Yapıştırma sürüyor. Düzenleme, yapıştırma bitene kadar açık kalıyor',
  noFormatsToPaste: 'Panoda yapıştırılacak biçim yok',
  noValidationToPaste: 'Kopyalanan hücrelerde yapıştırılacak veri doğrulama yok',
  noCommentsToPaste: 'Kopyalanan hücrelerde yapıştırılacak yorum yok',
  pastedValidation: 'Veri doğrulama yapıştırıldı',
  pastedComments: 'Yorumlar yapıştırıldı',
  pastedValues: 'Değerler yapıştırıldı',
  pastedValuesTransposed: 'Değerler satırlar ve sütunlar yer değiştirerek yapıştırıldı',
  pastedFormats: 'Biçimler yapıştırıldı',
  pastedFormatsTransposed: 'Biçimler satırlar ve sütunlar yer değiştirerek yapıştırıldı',
  pastedCells: 'Hücreler yapıştırıldı',
  pastedCellsTransposed: 'Hücreler satırlar ve sütunlar yer değiştirerek yapıştırıldı',
  pasteSpecialClosed: 'Özel Yapıştır kapatıldı',
  pasteSpecialTitle: 'Özel Yapıştır',
  pasteLegend: 'Yapıştır',
  pasteAll: 'Tümü',
  pasteValues: 'Değerler',
  pasteFormats: 'Biçimler',
  pasteValidation: 'Doğrulama',
  pasteComments: 'Yorumlar',
  transpose: 'İşlemi tersine çevir',

  fillNeedsSeedsBelow: 'Devam ettirilecek hücreleri ve altlarındaki boş hücreleri seçin',
  fillNeedsSeedsRight: 'Devam ettirilecek hücreleri ve sağlarındaki boş hücreleri seçin',
  noDataToFillAlong: 'Seçimin yanında, boyunca doldurulacak veri yok',
  filled: '{count} hücre dolduruldu',
  filledAlong: '{count} hücre dolduruldu',

  findLabel: 'Elektronik tabloda bul',
  find: 'Bul',
  previousMatch: 'Önceki eşleşme',
  previousMatchTitle: 'Önceki eşleşme (Shift+Enter)',
  nextMatch: 'Sonraki eşleşme',
  nextMatchTitle: 'Sonraki eşleşme (Enter)',
  closeFind: 'Bulmayı kapat',
  closeFindTitle: 'Kapat (Escape)',
  noMatches: 'Eşleşme yok',
  matchPosition: '{index} / {total}',
};
