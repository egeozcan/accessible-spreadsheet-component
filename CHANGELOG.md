# Changelog

All notable changes to this project will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [2.4.0] - 2026-12-25

### Added

- **Number format codes** (README: Cell formats): the number format type `custom` takes a code as Excel writes it (`{ type: 'custom', code: '#,##0.00;[Red](#,##0.00)' }`), with sections, conditions, colors, fractions, scaling, elapsed time and locale tags. `TEXT` understands the same codes. `formatCodeProblem()`, `parseFormatCode()`, `renderNumber()`, `renderText()`, `formatCodeOf()`, `optionsForCode()`, `numberFormatKind()`, `builtinFormatCode()`, `builtinFormatId()`, `localizeFormatCode()`, `canonicalizeFormatCode()`.
- **Borders, fonts and indents** (README: Cell formats): `borders`, `fontFamily` and `indent` in a cell format, `setSelectionBorders()`, `borderPreset()`, `mergeFormat()`, and the toolbar items `borders` and `fontFamily`.
- **The Format cells dialog** (README: Cell formats): Ctrl+1, `openFormatDialog()`, More formats… in the toolbar. A user's format changes fire the cancelable `before-format-change`, and `announceCellDescription()` (Alt+Shift+H twice) says how a cell is formatted; `describeCell()` returns that text.
- **Row heights** (README: Row heights): dragged, typed or fitted; `setRowHeight()`, `setRowHeights()`, `getRowHeight()`, `getRowHeights()`, `fitRowsToContent()`, `setDefaultSizes()`, `getDefaultSizes()`, `openSizeDialog()`, the events `before-row-resize` and `row-resize`. Rows grow with wrapped and large text (`autoFitRows`).
- **Hidden rows and columns** (README: Hidden rows and columns): Ctrl+9, Ctrl+Shift+9, the menu and the gap in the headers; `hideRows()`, `unhideRows()`, `hideColumns()`, `unhideColumns()`, `isRowHidden()`, `isColumnHidden()`, the events `before-visibility-change` and `visibility-change`.
- **A filter per table** (README: Filters), beside one on a plain range: `getFilters()`, and `{ table }` for the other filter methods.
- **Merged cells** (README: Merged cells), from the toolbar, the cell menu or code, one cell to the keyboard and to screen readers: `mergeCells()`, `unmergeCells()`, `getMergedRanges()`, `mergeAt()`, `mergeSelection()`, `unmergeSelection()`, the events `before-merge-change` and `merge-change`. Copies, pastes and fills carry them, tables in pasted HTML arrive with theirs, and a merged cell with values under it says so. `effectiveMerges()` for code that reads a workbook itself.
- **Slicers** (README: Slicers) for tables and pivot tables, on any sheet: `addSlicer()`, `getSlicers()`, `updateSlicer()`, `removeSlicer()`, `getSlicerSelection()`, `setSlicerSelection()`, `openSlicerDialog()`, `focusSlicer()`, the events `before-slicer-change` and `slicer-change`. Alt+Shift+J goes through charts and slicers.
- **Line breaks in cells** (README: Line breaks in cells): Alt+Enter in the inline editor and the formula bar. `<y11n-formula-bar>` has `maxFieldHeight`, `lineBreaks` and the event `formula-bar-line-break`.
- **Data validation stored in the workbook** (README: Data validation): lists, numbers, dates, times, text lengths and formulas, with input messages and three kinds of refusal; `addValidation()`, `updateValidation()`, `removeValidation()`, `clearValidation()`, `getValidations()`, `getInvalidCells()`, `goToInvalidCell()`, `openValidationDialog()`, the events `before-validation-change` and `validation-change`.
- **Comments** (README: Comments) in threads: `currentUser`, `commentsInReadOnly`, `addComment()`, `replyToComment()`, `updateComment()`, `removeComment()`, `resolveComment()`, `getComments()`, `openComments()` (Shift+F2), `openAllComments()`, the events `before-comment-change` and `comment-change`, and `allowComments` in a sheet's protection.
- **What-if analysis** (README: What-if analysis): goal seek (`goalSeek()`, `openGoalSeek()`), data tables (`=TABLE()`, `insertDataTable()`, `openDataTableDialog()`) and scenarios (`addScenario()`, `updateScenario()`, `removeScenario()`, `showScenario()`, `getScenarios()`, `openScenarioManager()`, the events `before-scenario-change` and `scenario-change`), in a Data menu (Alt+Shift+D, `openDataMenu()`).
- **Excel files** (README: Excel files): the entry `y11n-spreadsheet/xlsx` with `readXlsx()` and `writeXlsx()`, which report what is not carried over. `keepDetails` stores what Excel has no place for in the file as well; read there what that means for files you pass on. `limits.memory` and `limits.work` bound what a file, or a workbook to write, may cost, the same on every machine, and `limits.time` (60 seconds) how long it may take.
- **A menu of commands on every cell** (README: Cell menu): right click, Shift+F10 or the Menu key.
- Paste Special pastes validation rules or comments only. The validation rules, comments and merges that come along with pasted cells fire their own `before-…-change` with `action: 'paste'`, and canceling it leaves only that part out. HTML copied to and pasted from other programs has borders, fonts, indents and Excel's number formats.
- `HeadlessWorkbook`: `evaluateWith()`, `goalSeek()`, `validate()`, `hiddenRows()`, `numberFormat()`, `functionNames()`; rendered sheets have their row heights, column widths, hidden lines and merged ranges, rendered cells their borders and spans.
- `HeadlessWorkbook.load()` and `FormulaEngine` take `maxBytes` and `maxSteps`: what formulas may take and do in all, estimated alike on every machine, where `deadline` depends on its speed. `deadline` can be a function now, and ends functions that calculate for long, too. Past them evaluation ends with `EvalLimitError`, an `EvalTimeoutError`.
- Operations `setRowHeights`, `setHidden` and `setDefaultSizes`, `borders` in the writes of `setCells`, and the new objects in `setObject` and `removeObject`.
- Toolbar items `validation`, `whatIf`, `comments`, `merge` and `slicer`, and the actions `formatCells`, `validation`, `whatIf`, `comments`, `mergeCenter`, `mergeCells`, `mergeAcross`, `unmerge` and `slicer`. `column-resize` has `defaultWidth`.
- `disabledShortcuts` leaves Ctrl+1, Ctrl+9, Ctrl+Shift+9, Shift+F2 or Alt+Shift+D to the page, and turns off Alt+Enter while editing. `gridLabel` names the grid.
- `CollabSession`: `error` and the option `onError` for a transaction or snapshot that this version can't read. `flush()` finishes a large paste at once, and `loadWorkbook()` takes `preserveEdit`.
- The message namespaces `format`, `menu`, `sizes`, `merges`, `slicers`, `validation`, `comments` and `whatif`, in English and Turkish.

### Changed

What users of a grid from 2.3 see without a change to the page, and how to keep it as it was:

- A right click, Shift+F10 or the Menu key opens the grid's menu on every cell, not only in tables and pivot tables. `cell-menu="objects"` keeps the browser's menu elsewhere; Shift with a right click always opens it.
- A number that doesn't fit its column is rounded, shown in scientific notation or replaced by `####`, where it was cut off. `overflow-numbers="clip"` cuts it off again.
- Rows are as tall as their wrapped or large text needs. Wrapped text used to be cut off at the height of the row. `auto-fit-rows="false"` keeps every row at its height.
- Ctrl+1, Ctrl+9, Ctrl+Shift+9, Shift+F2 and Alt+Shift+D (the Data menu) are the grid's while it has the focus, and Alt+Enter while a cell is edited. In some browsers Ctrl+1 and Ctrl+9 switch tabs. List those you want back in `disabledShortcuts`.
- A cell that wraps its text shows the line breaks in it, which used to be spaces, and Alt+Enter while editing starts a new line, where it used to commit. `disabled-shortcuts="lineBreak"` makes it commit again.
- Tables pasted from other programs keep their merged cells.
- Numbers are rounded as Excel rounds them, from their 15 decimal digits, with a 5 away from zero: 1.005 with two decimals is `1.01`, where it was `1.00`, and 1.45 with one is `1.5`, where it was `1.4`. This is for every number format, in the grid, in `HeadlessWorkbook` and in the text of `TEXT`; the values stay as they are.
- A toolbar without `items` shows the new controls, and its number format list ends with More formats….

What your code may notice:

- The workbook format has a version 3, written only for a workbook that uses something new (README: Saving and loading workbooks); others are stored as before. **2.3 and older refuse a version 3 workbook and the new operations** (`OPERATIONS_VERSION` is 3). When co-editing, upgrade the server first, then the clients.
- A sheet can have several filters, so `setFilter()` on a table's range no longer replaces the filter elsewhere, `getFilter()` is `null` when the active cell is in none of several, and `setColumnFilter()` then throws a `RangeError` unless it is told which. `filter-change` has `table` for a table's filter.
- `SUBTOTAL` with the codes 101 to 111, and the options of `AGGREGATE` that say so, leave out rows hidden by hand.
- `TEXT` gives what Excel gives in more cases, in every workbook, so formulas that worked around it or compare its text can have other results: percent (`TEXT(0.5,"0%")` is `50%`, not `0.5`), date and time codes (`TEXT(46000,"d mmm yy")` is `9 Dec 25`, not `46000`), leading zeros (`TEXT(5,"000")` is `005`, not `5`), scaling, fractions, scientific and currency codes and sections. `TEXT(1.005,"0.00")` is `1.01`, not `1.00`; `TEXT(TRUE,"0")` is `TRUE`, not `1`; `TEXT(-0.1,"0")` is `-0`, not `0`.
- In a workbook whose `calcLocale` is Turkish, `TEXT` reads date codes in Turkish (`gg.aa.yyyy`), as a Turkish Excel does. English ones (`dd.mm.yyyy`), which it used to read, are not date codes there any more: change them in stored formulas. Workbooks without a `calcLocale` are not affected.
- The inline editor (`#editor`, `part="editor"`) and the field of the formula bar (`.formula-input`) are `<textarea>` elements, where they were `<input>`. Selectors such as `input.formula-input` in your tests or scripts no longer match.
- `VSTACK`, `HSTACK`, `CHOOSEROWS`, `CHOOSECOLS`, `TOROW` and `TOCOL` give `#NUM!` for more than 10 million values, as other functions do, where they could end the program.
- A time is rounded to the second in every format, as `HOUR` and `MINUTE` round it: `TEXT(0.7083333, "h:mm")` is `17:00`, where it was `16:59`.
- `sort()` returns `false` and moves nothing over cells that aren't merged alike in every row, and a formula shows `#SPILL!` when its results would cover merged cells.
- `filter-change` has `sheet` when a slicer filtered a table on another sheet than the one shown.
- `format-change` can have `borders` and `unlocked`, and its `cellIds` then include the cells beside the selection.
- What a workbook can't store is refused where it is set, and not only when the workbook is loaded (README: Saving and loading workbooks). 2.3 took these silently: `setCellFormat()` and `setRangeFormat()` with an `indent`, `fontSize` or `decimals` out of range, a color such as `var(--x)` or a cell outside the sheet; `setData()` and its siblings with texts over 32,767 or formulas over 32,768 characters, `fromCSV()` and `defineName()` with formulas over 8,192; `addSheet()`, `setSheetMeta()`, `setNames()`, `setFilter()`, `setColumnWidths()` and conditional formats outside the limits. They throw a `RangeError` now; the `data` property logs an error and keeps the previous cells. Users are told when a text is too long.
- Renaming a sheet, a name, a table or a column is refused when it would make a formula longer than 8,192 characters, the most that can be entered. Formulas that inserted rows and columns or a sort make longer are kept: `parseWorkbook()` and `parseOperations()` accept up to 32,768 characters now (`formulaLength` of `DEFAULT_WORKBOOK_LIMITS`; it was 8,192).
- An unreadable or longer format code, a border or a font family that isn't one is refused by `parseWorkbook()`.
- The bundle is larger, gzipped: `index.js` with everything it loads at once 442 kB (287 kB in 2.3), `y11n-spreadsheet/engine` 169 kB (142 kB) and `standalone.js` 490 kB (315 kB); `y11n-spreadsheet/chart` is smaller, 39 kB (50 kB). The dialogs, the drawing of charts and the converter are separate files that load when first used, except in `standalone.js`, which has all but the converter.

### Fixed

- Ctrl+V pastes what is on the clipboard also where the browser doesn't let the page read it: what was copied elsewhere since, not an older copy of the grid.
- Pasted HTML whose style sheet has rules nested thousands deep no longer crashes the tab in Chromium.
- Formulas with thousands of brackets that aren't closed no longer block a grid with a locale.
- A grid larger than about 590 px high or 1,450 px wide, or made larger later, drew nothing below row 20 or right of column N until it was scrolled or something else changed.
- The keyboard focus was lost when a co-editor deleted the row, column or sheet of the cell being edited. It goes to the active cell.
- When code showed another sheet, loaded a workbook or set `readOnly` while a popup or dialog was open, or the focus was on a button for sheets, the focus could be lost. It goes to the active cell or what opened the popup, or stays in the dialog, and is not taken from a control outside.
- A grid in a hidden tab panel, or out of the document for a while, lost its scroll position or was blank when it was shown again after code had loaded a workbook, changed the sheet or gone to a cell.
- A chart moved with the keyboard, and a chart jumped to from far away, could end up outside the window or the visible part of the grid.
- The find bar ran out of a window 320 px wide, and dialogs could draw their buttons over their fields in small ones.
- `registerFunction()` left conditional formats as they were until something else was drawn.
- `CUMIPMT` and `CUMPRINC` over a million periods took as many steps; they are calculated at once now. Differences are in the last digits.
- `=SUM(A$1:A2)` or `=COUNTIF(A$1:A2, A2)` filled down thousands of rows recalculates many times faster.
- `MATCH`, `XMATCH`, `VLOOKUP`, `HLOOKUP`, `XLOOKUP` and `LOOKUP`, repeated over the same long range, look values up in an index instead of going through the range for each: 50,000 lookups in 50,000 texts take about a second.
- A function in an array inside a cell (`=MAP({1},LAMBDA(a,HSTACK(SUM,2)))`) ended the recalculation with an exception. It is shown as an error.
- Undoing deleted rows or columns, or a sort, left `#REF!` in a formula that the change broke when an equal formula had taken its place.
- Inserting a column into a table showed an empty header until the workbook was loaded again.
- A header typed into an unlocked cell of a protected sheet could not be undone, nor anything done before it.

In co-editing (the first five left grids with different content and no error):

- An edit open while an own row, column or sort change was confirmed was committed half typed, and sent for the cell it had been in before. It goes on now, and follows its cell.
- A paste or fill of more than 500 cells went to the wrong rows for others when a co-editor's change arrived while it was applied.
- Rows or columns inserted or deleted by code while a change was in flight, after a `resync`, moved that change here but not on the server.
- A change refused after a `resync` put back the value from before the reload, over a co-editor's.
- A session that couldn't read a transaction went on without it. It stops and says so (`error`, `onError`). **2.3 clients and servers do not**: update all of them together (README: Collaboration).
- What a listener changed in answer to a change was sent before that change.
- Any change by others between Ctrl+X and Ctrl+V made the paste a copy, whose formulas are adjusted. Only a write into the cut cells does now.
- A large paste or fill that ended took the selection and the focus back from what the user had gone on to do.
- `setCellFormat()` from code committed an open edit, and formats given by code while a large paste was applied were lost.
- `confirmTransaction()` threw for a sheet whose name was taken by code while it was proposed.
- In collaborative mode, a second Ctrl+Z was applied at once while the undo of a row, column or sort change waited for the server, to cells that then moved: values came back in other cells, or the grids ended up different. Ctrl+Z right after an insertion that still waited undid the change before it. Steps are now taken in order.
- The undo of deleted rows or columns was computed again when the server confirmed it. A formula changed meanwhile left the grid with other content than everyone else. What was sent is what is applied.
- Messages that arrived while a session waited for a snapshot were dropped, and with them changes that the snapshot didn't have.
- What was typed on in the formula bar after a co-editor deleted its row, column or sheet replaced the value of another cell. It goes nowhere until the user does something else, and lost text is said to be lost.
- Dialogs, the filter menu and other popups kept to the coordinates they were opened for: after a co-editor inserted or deleted rows or columns, a chart got its old source back, a conditional format, a name or a table was saved for the wrong cells. They follow now, or close and say why.
- A dialog that took a while to load opened over what the user had begun to type in a cell, and committed it half typed. With `collaborative`, so did a table or pivot table when the server confirmed it.
- A snapshot handed to `CollabSession.resync()` after a newer one put the grid back to the older.
- The keyboard focus was lost when the data of the chart it was in went, for example with its rows. It goes to the chart's first button.
- A sheet name being typed was replaced when a co-editor renamed that sheet, and text in the formula bar was dropped when an own large paste over its cell ended.
- A formula typed only half way, with a quote or bracket still open, did not follow the rows, columns and sheets it refers to, and was stored with the wrong references.
- What stays open over a co-editor's change (the choice picker, a list of rules or comments, a card of values) keeps the focus, the caret and what was picked in it.
- After a sort, a deletion or a filter by others the active cell could be on a hidden row: the focus was lost, and Tab didn't reach the cells any more. The active cell is always one that is shown.
- The focus was lost when a co-editor deleted the sheet whose tab had it. A name being typed for that sheet is said to be lost.
- Why the keys do nothing after a co-editor's change ended an edit is shown over the grid too (`part="lost-edit-note"`), not only announced.
- `loadWorkbook()` took the focus out of the formula bar, and the next keys with it, when nothing had been typed there.
- A dialog still loading when the user changed sheets opened on the other sheet. It is dropped, and the user hears so.
- An edit made while an own row or column change or a sort waited for the server was undone after it, though it was made later. An edit undone meanwhile can be redone (README: Collaboration has the limits). Undoing everything gives the workbook as it was at the start.
- `goTo()`, `goToCollaborator()` and `goToInvalidCell()` from a button of the page didn't scroll to a cell far away, and `undo()` and `redo()` from there not at all.
- `canRedo` was `false` for an edit undone while the redo of a row or column change or a sort waited.
- With `collaborative`, a row, column, sort, sheet or name change asked for while another one waited for the server acted on the cells as they were before that one: deleting two rows one after the other deleted a wrong one, a sort after an inserted column left a column behind, and text typed meanwhile in an empty column was not sorted along. It comes out as with a server that answers at once now, or is not done and says why (README: Collaboration).
- Who went to another sheet while their row, column or sort waited was taken back to the one it was on when the server confirmed it, and what they typed next went there. They stay where they are.
- Two rows added to a table one right after the other, with one free row below it, took what was under that row into the table. The second is not added, and that is said.
- When others deleted the last row or column of what was selected, the selection took in the next one. It gets smaller now.
- Undo waited without a word, and for good, behind a change that nobody answered. It says that it waits; turning `collaborative` off makes what waits, and a session that stopped refuses it.

## [2.3.0] - 2026-12-23

### Added

- **Tables** (README: Tables). A range with a name whose first row holds the column names: `addTable()`, `getTables()`, `updateTable()`, `removeTable()`, `addTableRow()`, `openTableDialog()`, the events `before-table-change` and `table-change`, and `autoExpandTables`.
  - Structured references in every formula: `Sales[Amount]`, `[@Price]`, `Sales[[#Headers],[Region]:[Amount]]`, `#All`, `#Data`, `#Headers`, `#Totals`, `#This Row`. They follow renamed tables and columns.
  - Tables grow when the user types or pastes below or beside them, fill a formula down an empty column, have a totals row, and are changed in a dialog or from a menu (Shift+F10, Menu key, right click).
- **Pivot tables** (README: Pivot tables): a dialog that writes and reads back a `GROUPBY` or `PIVOTBY` formula, `insertPivotTable()`, `getPivotTables()`, `getPivotTable()`, `updatePivotTable()`, `openPivotDialog()`, `showPivotDetails()`, the events `before-pivot-change` and `pivot-change`.
  - The functions `GROUPBY`, `PIVOTBY`, `PERCENTOF` and `GETPIVOTDATA`, and function names where a `LAMBDA` is expected (`=BYROW(A1:C3, SUM)`).
- **Charts and sparklines** (README: Charts): column, bar, line, area, pie, doughnut, scatter and combo charts, with a description in words, a table of their values, and points the keyboard moves through. `addChart()`, `getCharts()`, `updateChart()`, `removeChart()`, `openChartDialog()`, `focusChart()`, `addSparklines()`, `getSparklines()`, `removeSparklines()`, `openSparklineDialog()`, the events `before-chart-change` and `chart-change`.
  - `y11n-spreadsheet/chart`: `<y11n-chart>` alone, for a page without a grid.
- The Insert menu (Alt+Shift+N, `openInsertMenu()`), Alt+Shift+J to go to the next chart, and the toolbar group `objects` (`table`, `pivotTable`, `chart`, `sparklines`), which a toolbar without `items` shows too.
- `HeadlessWorkbook.tables()` and `.charts()` (the values and a description of each chart).
- Operations for all of these: `setTable`, `removeTable`, `renameTable`, `renameTableColumn`, `setObject`, `removeObject`, and `OPERATIONS_VERSION` (2).

### Changed

- The workbook format has a version 2, written only for a workbook with tables, pivot tables, charts or sparklines; others are stored as before. **2.2 and older refuse a version 2 workbook and the new operations** (they do not drop anything silently): when co-editing, upgrade the server first, then the clients.
- Names of tables and defined names share one namespace.
- The bundle is larger: `index.js` 146 kB (109 kB in 2.2) and `standalone.js` 317 kB (213 kB), gzipped. The dialogs and the drawing of charts are separate files that load when first used, except in `standalone.js`.
- `ERROR.TYPE` of an array gives the number for each of its values.
- A right click, Shift+F10 or the Menu key on a cell of a table or pivot table opens their menu instead of the browser's (Shift with a right click still opens the browser's).

### Fixed

- Undoing the deletion of rows or columns gives back a deleted cell also when the cell that moved into its place had the same value. It was lost.

## [2.2.0] - 2026-12-04

### Added

- For hosts that save as the user works (README: Saving as the user works):
  - `busy` and `settle()`: whether, and when no longer, a clipboard read or write or a paste, fill or clear applied over several frames is pending.
  - `commitEdit()`: ends an open edit as a blur would, also while a reference is being picked with the pointer or on another sheet, where a blur keeps the edit open. During a paste applied over several frames it leaves the edit open (a write would be refused), and so does a blur, which used to close the editor and lose the edit (`editWaitsForPaste`).
  - `cancelGestures()`: ends a column resize, fill, selection, reference pick or sheet tab drag in progress as Escape would. `Y11nSheetTabs.cancelDrag()` backs it.
- `calcBudget` (`calc-budget`): a time limit for each recalculation, a load included, and for conditional-format formulas in each render. Formulas not finished show `#BUSY!` (now a recognised error value: formulas reading one see an error until the next change recomputes everything; a filter loaded with the workbook keeps the rows it hid by those values until reapplied), the next recalculation is a full one so spills keep their order, and the stop is announced (`calculationStopped`). A rule whose formula ran out of time is evaluated again in the next render. With a budget, a written formula is computed only by the budgeted recalculation, not also when it is written. `FormulaEngine.setDeadline(deadline, 'busy')` and `FormulaEngine.timedOut` are the engine side.
- `y11n-spreadsheet/standalone`: everything in one file with Lit bundled, importing nothing, for lazy loading from a bundle with its own Lit.

### Changed

- A workbook holds at most 64 sheets in the grid too: `addSheet()` throws a `RangeError` past it, and the user's Add Sheet is refused with an announcement (`tooManySheets`), also when a `before-sheets-change` listener added one. A co-editor's `addSheet` is applied as it comes. `loadWorkbook()` already refused a 65th.
- A range read, or the result of arithmetic on arrays, larger than 10 million cells is `#NUM!`, instead of allocating it (`COUNTBLANK` included); element-wise operators check the calculation deadline; a formula whose whole-column input would be read that large counts as growing without end (`#SPILL!`).
- An array that would spill over more than 250,000 cells (a sheet's stored-cell limit) is `#SPILL!`.
- An Enter or Tab that would commit an edit during a paste applied over several frames keeps the editor open; a formula bar commit made then is applied when the paste is done.
- Frozen rows and columns past the viewport are no longer rendered.
- Filters are evaluated in time bounded by the rows plus the stored cells, not rows times filtered columns (a whole-sheet filter on an empty sheet took minutes to load).
- The filter menu, the values popup and Paste Special fit a grid smaller than they are and scroll their content.
- README keyboard table: Tab and Shift+Tab move between cells only while editing.

### Fixed

- `loadWorkbook()` read `sheetCells` through the prototype, so a sheet with the id `constructor` or `__proto__` lost its cells.

## [2.1.0] - 2026-12-01

### Added

- Host embedding APIs on `<y11n-spreadsheet>`:
  - `getCellValue(sheet, key)` reads a cell's full-precision committed `CellValue` on any sheet (by stable id or sheet name, and `"row:col"` key or A1 reference).
  - `resolveName(name)` resolves a defined name or cell reference to `{ sheetId, sheet, start, end }` (`ResolvedName`), or `null` for non-range names.
  - `recalculate` event (`RecalculateDetail`: `{ changes: Record<sheetId, string[]> }`) fired after formula recalculations so hosts can re-read formula-driven filter cells.
  - `getViewport()` returns the unbuffered visible cell range (`ViewportRange`: `{ sheetId, sheet, startRow, endRow, startCol, endCol }`), accounting for scroll, custom column widths and filtered rows.
  - `setSheetLocal(sheet, local)` toggles whether a sheet is local (by stable id or name), without emitting operations.
- Engine compute deadline: `FormulaEngineOptions.deadline`, `FormulaEngine.setDeadline()`, `HeadlessLoadOptions.deadline`, and `EvalTimeoutError` (never caught by `IFERROR`/`IFNA`).
- `FormulaEngine.replaceSheet()` for incremental single-sheet refreshes without resetting unrelated sheets' dependency graphs or cached results, used by `HeadlessWorkbook.setSheetCells()`.
- Engine performance optimizations: incremental used-range tracking in `updateData()`/`recalculateAffected()`, targeted spill range-cache invalidation, spatial range-node indexing (`RangeNodeIndex`), a Vitest benchmark (`src/engine/__tests__/engine.bench.ts`) and a gating 10k→20k linear scaling test.
- Whole-sentence i18n message keys in `GridStrings` (`cfNothingClearedWithKept`, `cfClearedWithKept`, `cfClearedParts`, `sortedWithHeader`, `sortedWithHidden`, `sortedWithHeaderAndHidden`, `presenceEditingAndHere`, `presenceHereClause`, `presenceEditingClause`) in English and Turkish.

### Fixed

- `defineLocale()` now also rejects locales whose decimal separator matches `arrayRow` (previously only `argSep` and `arrayCol` were rejected).

## [2.0.0] - 2026-11-30

### Added

- Co-editing in the grid. Every change to the stored workbook fires an `operation` event, `{ transaction, inverse? }` (`OperationDetail`), whatever made it (user, undo, redo, code); `clientId` is the grid's part of `transaction.id`. Sorts go out as the permutation they made, reset widths as `null`, and row/column changes and sorts (and their undo and redo) with whatever replaying them would not restore, so every replica ends up equal. Nothing is emitted for loads, protection, filters, local sheets' content or remote changes.
  - `applyRemote(transaction, { author?, onSkip? })` applies another grid's transaction as `applyOperations()` does, on any sheet, shown or not: no undo history, no focus change, no read-only, protection or validation checks. The selection, an open edit and the scroll position follow their cells through remote row and column changes; an edit whose cell is deleted is cancelled and that is announced. What concerns the user is announced in a new polite live region, coalesced to once a second. Transactions arriving during a progressive paste wait for it.
  - `replaceSheetData(sheetId, data)` fills a local sheet incrementally, by id, emitting nothing and keeping the other sheets' undo history and the selection; replacing one sheet's data no longer stops a paste on another. It throws a `TypeError` for a shared (not local) sheet.
  - `replaceSheetData(sheetId, data, { rows?, cols? })` and `HeadlessWorkbook.setSheetCells(sheetId, cells, { rows?, cols? })` size the sheet as well, shown or not (`SheetSizeOptions`); without a size it grows to hold the cells and never shrinks. Before, a hidden local sheet kept its stored size, so whole-column references on other sheets (`=SUM(Data!B:B)`) stopped at it until the sheet was shown. Cells given as `sheetCells` to `loadWorkbook()` and `HeadlessWorkbook.load()` grow their sheets too.
  - `setSheetMeta(sheet, meta)` changes a sheet's host data and sends it to co-editors.
  - `'remote'` is a new `source` in the event details.
  - Undo while others edit: undo and redo write each field (a cell's value, its format, a width, the rules) only where it still holds what the change left there, so a co-editor's later write is never overwritten, and redo holds only what was undone; "Nothing undone: Ana changed those cells since" when nothing was. A co-editor's row/column change or sort moves the history of that sheet with the cells, down to the user's own newest row/column change or sort there (that one and older steps on the sheet are dropped, with the sheet's redo steps). Undo of a row/column change or sort is applied to the cells as they are now and sent as the inverse operation plus the stale-checked writes that bring back what it destroyed.
  - `collaborative` (property and attribute): the user's sequenced actions (rows, columns, sorts, their undo and redo, sheets, names) are proposals emitted with `applied: false`, made on `confirmTransaction(id)`, proposed again (moved over co-editors' changes) or dropped with an announcement on `rejectTransaction(id, { reason })`; one waits at a time. `rejectTransaction()` also rolls back refused cell changes (`restore`, by default their `inverse`) and takes them out of the undo history. `onOperation(listener)`, `pendingProposal`, `announceCollaboration()`.
  - `CollabSession` (both entries, DOM-free): wires a grid to a server that orders transactions (one in flight, cell changes sent together meanwhile, co-editors' writes to fields still waiting held back, waiting changes moved over structural ones, stale refusals resent up to `maxRetries`, rollback of refused ones, resync from a snapshot), and `createMemorySequencer()`, that server in memory with held delivery and forced refusals for tests and single-page hosts.
  - The announcements of co-editors' changes are in a new `collab` message namespace (`CollabStrings`), in English and Turkish.
  - Presence: `collaborators` (`Collaborator[]`) draws co-editors on the sheet shown as an outline in their colour plus a name tag ("Ana", "Ana +1") inside their active cell, so it stays visible in frozen panes, with a dashed outline in forced-colours mode; screen readers hear ", Ana is here" / ", Ana is editing" on landing there, and joins and leaves are silent. Alt+Shift+P announces everyone's position. `goToCollaborator(id)` goes to a co-editor's sheet and cell. The grid's own place fires `presence-change` (`PresenceChangeDetail`: sheet id, active cell, range, editing), only when it changed.
- Localisation. `locale` (attribute `locale`, BCP-47; `en-US` and `tr-TR` built in) shows and reads numbers, percentages, currency, dates, lists and formulas the reader's way (`1.234,56`, `%15`, `₺1.200`, `30.11.2026`, `=SUM(A1;1,5)`), in cells, the formula bar, the status bar, announcements, the filter menu, Find, the clipboard, the name manager and the conditional-format dialog, while everything stored and every event stays canonical. Unset, the grid behaves exactly as before.
  - The grid's text, its parts and the toolbar are in English or Turkish (`enStrings`, `trStrings`, typed `SpreadsheetStrings`); `strings` overrides messages by part; plural messages use `Intl.PluralRules`. `lang` is set on the grid and its dialogs. `<y11n-toolbar>` has its own `locale` and `strings`, follows its target's otherwise, and re-reads them on the new `locale-change` event; its currency and date presets take the locale's.
  - An unchanged edit keeps the stored text; a `,` where a Turkish formula needs `;` keeps the editor open with a message; reference picking follows the locale's separators; typed `1.5` in tr is text. `raw-input` still reads formulas and plain numbers in the locale.
  - `getShownText(cellId)`, `toLocalFormula()`, `toCanonicalFormula()`; `displayText(…, { locale })` gives localised text from the single display path (`displayValue` stays canonical).
  - User sorts and the filter menu order text with the reader's collator.
- `calcLocale` (attribute `calc-locale`, default `en-US`): the workbook's calculation locale, stored in `Workbook.calcLocale` and honoured by `HeadlessWorkbook` and `new FormulaEngine({ calcLocale })`, so every reader and the server compute alike. With `tr-TR`: Turkish casing in UPPER/LOWER/PROPER; number↔text coercion, criteria (`">1,5"`), VALUE, `&`, TEXT with Turkish format codes, FIXED, DOLLAR and DATEVALUE (Turkish month names) the Turkish way; Turkish case folding in comparisons, lookups and criteria; `; ` between values in ARRAYTOTEXT; SORT with a Turkish collator. TEXT's date and percent codes stay English for now.

- Operations for co-editing, in both entries and without a browser: `Operation` (last-writer-wins `setCells`, `setColumnWidths`, `setFrozen`, `setConditionalFormats`, `setSheetMeta`; sequenced `structure`, `sort`, `addSheet`, `removeSheet`, `renameSheet`, `moveSheet`, `setName`, `removeName`, `renameName`) and `Transaction`, with sheets by stable id and cells by `"row:col"`.
  - `parseOperations(json, limits?)` checks a transaction from outside like `parseWorkbook()` checks a workbook, and throws an `OperationError` with every problem and its path. `DEFAULT_OPERATION_LIMITS`: 10,000 operations and 50,000 cell entries per transaction, plus the workbook limits.
  - `applyOperations(workbook, transactions, options?)` replays transactions on a workbook's JSON exactly as the grid makes the same changes (tested against the grid), copy-on-write: 500 operations on 200,000 cells take well under 250 ms (`npm run bench`).
  - `transformOperation(op, over, context)` moves a last-writer-wins operation over an accepted structural one; `transformContext(workbook)` builds its context. `invertOperation(op, before)` gives the operation that undoes one. `isSequenced(op)`.
  - `renameSheetInFormula` now lives with the other reference rewriters (`utils/references.ts`, same export), and `shiftIndex` (where a row or column goes when rows or columns are inserted or deleted) is exported.
- Saving and loading whole workbooks: `getWorkbook()` gives every sheet (stored cells, size, frozen panes, column widths, filter, conditional formats), the defined names and host `meta` as plain JSON-ready data (`Workbook`), and `loadWorkbook(workbook, { sheetCells, preserveView, preserveHistory, limits })` puts it back with one recalculation, re-filtering and a `workbook-load` event. Computed values, the selection and the sheet shown are not stored; names refer to sheets by id.
  - `parseWorkbook(json, limits?)` checks a workbook from outside and returns a clean copy, or throws a `WorkbookError` listing every problem with its path. Bounded sizes, counts and lengths (`DEFAULT_WORKBOOK_LIMITS`), CSS colour values only, keys checked as own properties. `migrateWorkbook()` is the version chain; a newer version is refused.
  - Local sheets: `addSheet(name, { local: true })` for data the host fills per viewer. `getWorkbook()` never stores their cells; `loadWorkbook(wb, { sheetCells })` takes them. `addSheet(name, { meta })` keeps host data with a sheet, and `getSheetInfo()` marks local sheets.
  - `setSheetsData({ name: data, ... })` replaces several sheets with one recalculation.
- `y11n-spreadsheet/engine`: a second entry with everything that works without a browser (the formula engine, the workbook format, the types and helpers), with no custom elements, Lit or DOM, for Node, workers and servers. The main entry still exports everything.
  - `HeadlessWorkbook.load(workbook, { functions, now, sheetCells, limits })` and `renderWorkbook()` compute a workbook and give each cell as the grid shows it (`RenderedCell`: `key`, `ref`, `raw`, typed `value`, `type`, `display`, `error`, spill fields), by cell, by range (`cells(sheetId, 'A1:F50')`) or all at once. `setSheetCells()` replaces a sheet's cells.
  - `new FormulaEngine({ now })` sets the clock NOW() and TODAY() read, so a server can compute in the users' timezone. `engine.cellValue(key, sheet)` gives a cell's value with full precision (`CellValue`); `engine.replaceSheets(sheets, names)` replaces every sheet and name, keeping custom functions.
  - `literalCell(value, format?)` writes host data so it reads back exactly: `00123`, `TRUE` and `=A1` stay text, numbers keep every digit, dates become a serial with a date format.
  - `displayText()` and `plainNumber()`: the display rules the grid uses.

- The toolbar, now `<y11n-toolbar>`, covers what the grid can do, wires itself to a grid, and shows only the controls you choose.
  - `target` (or the `for` attribute with the grid's id) connects it: the controls show the state of the selection, follow undo, the filter, frozen panes and read-only mode, and act on the selection. Without a target it works as before: it shows its properties and fires events.
  - New controls: undo and redo; cut, copy, paste and Paste Special; vertical alignment and wrap; a Number format select with decrease / increase decimals; Insert and Delete menus for rows and columns; fit column width; sort ascending / descending; filter and reapply filter; list in cell; AutoSum; a Freeze panes menu; find; the name manager.
  - `items` chooses the controls and their order, as text or an array: names of items, names of groups (`history`, `clipboard`, `font`, `alignment`, `number`, `styles`, `cells`, `data`, `view`) and `|` for a separator. `TOOLBAR_GROUPS` and `TOOLBAR_ITEMS` are exported.
  - Events: a new `toolbar-action` for the controls that are not formats, and `format-action` now also carries `verticalAlign`, `wrap` and `numberFormat`. With a target, all three events are fired before the toolbar acts, and `preventDefault()` stops it.
  - New properties `verticalAlign`, `wrap`, `numberFormat`, `canUndo`, `canRedo`, `filtered`, `frozen` and `label` (its accessible name); new CSS custom property `--ls-toolbar-input-bg`.
  - The toolbar is one Tab stop that remembers the control it was left on, color inputs and selects included.
  - A mouse click on a toolbar button leaves the keyboard focus in the grid, so typing goes on there; keyboard and screen reader use keeps the focus on the control.
- Methods that do to the selection what a user does, to back your own buttons: `getSelection()`, `getSelectionFormat()`, `formatSelection()`, `clearSelectionFormat()`, `changeDecimals()`, `insertRowsAtSelection()`, `insertColumnsAtSelection()`, `deleteSelectedRows()`, `deleteSelectedColumns()`, `autoFitSelectedColumns()`, `autoSum()`, `toggleLists()`, `copy()` and `cut()`.
- `freezePanesAsUser()` and `reapplyFilterAsUser()`: what Alt+Shift+F and Ctrl+Alt+L do, with their checks, events and announcements, to back buttons.
- Sheet protection. `setSheetProtection(name, { allowFilter? } | null)` protects a sheet: every cell is locked except those marked `CellData.unlocked` (`setCellsUnlocked(range, unlocked, sheet?)`), and users cannot insert or delete rows or columns, change conditional formats, sort locked cells, or undo a change to a cell that has since been locked. Filtering stays allowed unless `allowFilter: false`. `structureProtected` (attribute `structure-protected`) keeps users from adding, deleting, renaming or moving sheets and from changing names. Messages say the sheet is protected, a protected sheet's tab shows a lock and ", protected", and `--ls-unlocked-cell-bg` tints the cells that can be changed. Not undoable; fires `protection-change`; programmatic calls are not restricted. `getSheetProtection()` reads it; exported types `SheetProtection` and `ProtectionChangeDetail`.
- `isCommandAllowed(command)`: whether a toolbar item or action would be allowed now. `<y11n-toolbar>` disables what it refuses, so on a protected sheet Insert, Delete and Conditional formatting are disabled, and the controls that change cells are while the selection has no unlocked cell.
- Stable sheet ids: every sheet has an id that survives renames and moves, a random UUID unless `addSheet(name, { id })` gives one. `getSheetId(name)` and `getSheetInfo()` (`[{ id, name }]`, exported type `SheetInfo`) read them.
- `undo()`, `redo()`, `canUndo`, `canRedo` and the `history-change` event (also fired when `setData()` starts a fresh history).
- `announce(message)`: a message for screen readers through the grid's live region.
- `focus()` on the grid moves the keyboard focus to the active cell.
- Storybook: a Toolbar example group and reference page, and a toolbar with the fitting controls in most other examples.
- A new formula engine: formulas are parsed once into an AST and then evaluated, instead of being evaluated while they are parsed. Everything below builds on it; existing formulas keep their results.
  - Grammar: `^` (left-associative, and `-2^2` is 4 as in Excel), postfix `%`, scientific literals (`1e3`), array literals (`{1,2;3,4}`, elements can be expressions), `@` and the spill operator `A1#`.
  - `LET` and `LAMBDA` (`=LAMBDA(x, x*2)(4)`, lambdas bound by `LET`, by a defined name, or passed to `MAP`, `REDUCE`, `BYROW`, `BYCOL`), `ROW()` / `COLUMN()` of the formula's own cell, `IFNA`, `NA`, `TRUE` / `FALSE`.
  - A name that is not defined is `#NAME?` (it used to be `#ERROR!`). A blank cell is `""` to `&` and equal to both `0` and `""`.
- Array values and dynamic arrays. Operators and single-value functions work element by element on ranges and arrays (`=A1:A3*2`, `=UPPER(A1:A3)`, `=IF(A1:A3>1, "yes", "no")`), and a formula whose result is an array spills into the cells below and to the right of it.
  - `#SPILL!` when a value is in the way or the result would leave the grid; clearing the obstruction lets it through. `=C1#` refers to everything `C1` spills, `@` picks the value on the formula's own row or column.
  - Functions: `FILTER`, `SORT`, `SORTBY`, `UNIQUE`, `SEQUENCE`, `TRANSPOSE`, `XMATCH`, `VSTACK`, `HSTACK`, `TAKE`, `DROP`, `CHOOSECOLS`, `CHOOSEROWS`, `TOCOL`, `TOROW`, `TEXTSPLIT`, `MAP`, `REDUCE`, `BYROW`, `BYCOL`. `XLOOKUP` returns the whole row (or column) when the return range has several. `SUMPRODUCT((A1:A3>1)*A1:A3)` works.
  - Copy, paste values and fill keep what cells computed: a spilled value on its own is written as a value, a spill range copied with its formula as the formula (also into another spreadsheet, through the HTML clipboard), text that reads like a number (`00456`) stays text (`="00456"`), and a cell that holds several values is written as an array constant (`arrayToFormula()`).
  - Spilled values are computed, not stored: the cells that show them have an empty `rawValue` and `CellData.spilledFrom` (the formula cell's key), and the formula cell has `CellData.spill` (the range's size). Typing into one blocks the spill; sorting, inserting rows and `setData()` leave them to their formula; copy, CSV export, filters, the status bar and number formats use their values.
  - Accessibility: the active cell announces "spilled from C1" / "spills to C3" and why a formula is `#SPILL!`; the spill range is outlined while the active cell is in it (`--ls-spill-border`); the formula bar shows the formula behind a spilled value greyed out.
- Several values in one cell: lists and arrays in cells, as in [Excel](https://techcommunity.microsoft.com/blog/excelblog/excel-now-supports-multiple-values-in-a-single-cell/4549756).
  - Lists: Ctrl+J turns the selected cells' comma-separated text into lists (`Ann, Bob` becomes two values) and lists back into text; in the editor it commits what was typed as a list, and on an empty cell it starts one. A list is edited as its items (`Ann, Bob, "Smith, J"`); comma-separated text typed right below a list becomes a list too. API: `convertToList()`, `convertListToText()`, `getCellValues()`; fires `list-change`. A list is stored as the formula `={{"Ann";"Bob"}}`, so undo, copy and export need nothing new.
  - Arrays in cells: wrapping a formula in braces keeps a result that would spill in one cell (`={FILTER(A2:A9, B2:B9="x")}`), and arrays nest (`={{1,2,3};{4,5,6}}` spills one array per row; `=TEXTSPLIT(A1:A3, ",")` gives one array per text).
  - A reference to such a cell gives all its values: `=B2` spills them, `=SUM(B2)`, `=COUNTA(B2)` and `=B2*2` work on the items. New functions `HAS`, `HASANY` and `HASALL` test for items, and `FLATTEN(array, [pad_value], [levels])` lays nested arrays out as a table.
  - Filters list and match the individual items of lists instead of the whole text.
  - The cell shows the values as text with an icon; `CellData.array` has them as data. Alt+Down (or the icon) opens a popup with the values, where nested arrays can be opened (Alt+Shift+V does the same, also on a filter header cell, where Alt+Down opens the filter menu); `showCellValues()` / `closeCellValues()`. The cell's accessible name and the announcement say "list of 3 items" or "array of 2 rows and 3 columns".
- References as values: whole columns and rows (`A:A`, `$A:$C`, `1:1`), `OFFSET`, `INDIRECT`, `INDEX` that returns a reference (`=SUM(A1:INDEX(A1:A9, 3))`, and whole rows or columns with a `0` index), `ROWS`, `COLUMNS`, `ROW` / `COLUMN` of a range, `ADDRESS`.
  - Dependencies on larger ranges are tracked as one range node instead of one edge per cell, and the values of a range are read once per recalculation, so lookups over big tables recalculate much faster (3,000 `VLOOKUP`s over 3,000 rows: from about 8 s to 0.1 s).
  - Whole-column references are as tall as the grid (`=ROWS(A:A)`), and are read up to the last row that holds anything on any sheet (values and spilled results), so `A:A` and `Other!A:A` pair up in `SUMIFS`. A formula's own spill doesn't count for what it reads: `=A:A*2` gives one result per row of data and gets shorter again when data is deleted. Formulas that read whole columns are recomputed when that last row moves.
- Multiple sheets and sheet-qualified references (`=Sheet2!A1`, `='My sheet'!A1:B2`, `=SUM(Data!A:A)`).
  - API: `sheets`, `activeSheet`, `addSheet()`, `removeSheet()`, `renameSheet()`, `moveSheet()`, `activateSheet()`, `getSheetData()`, `setSheetData()`. `data`, `rows`, `cols`, the selection and every method that takes cell keys work on the sheet being shown; each sheet keeps its own size, selection, scroll position, column widths, frozen panes, filter and conditional formats.
  - Sheet tabs (`<y11n-sheet-tabs>`) appear under the grid when there is more than one sheet, or always with the `sheet-tabs` attribute: a tab list with arrow-key navigation, rename in place (F2 or double-click), delete with confirmation, reorder (Ctrl+Shift+Left/Right, or by dragging a tab) and a menu with the same actions. Ctrl+PageDown / Ctrl+PageUp (or Alt+PageDown / Alt+PageUp) switch sheets from the grid.
  - Undo and redo cover all sheets and show the sheet they change. Inserting or deleting rows and columns rewrites the references to that sheet on every sheet; renaming a sheet rewrites formulas, defined names, conditional formats and the undo history. Deleting a sheet keeps the text of formulas that refer to it and shows `#REF!`.
  - Events: `sheet-change`, `sheets-change`, and the cancelable `before-sheets-change` for user changes.
- Defined names: `defineName()`, `removeName()`, `getNames()`, `setNames()` for ranges (`=SUM(sales)`), constants and LAMBDAs (`=double(4)`). Names are workbook-wide, move with inserted and deleted rows and columns, and fire `names-change`.
  - Name Box: the cell reference in the formula bar is now an input. Type a cell, a range, a sheet-qualified reference or a name and press Enter to go there (`goTo()` does the same); type a new name to name the selection. It shows the name when the selection is a named range, and suggests the defined names. Ctrl+G moves to it.
  - Name manager (Ctrl+F3, `openNameManager()` / `closeNameManager()`, `<y11n-name-manager>`): a dialog that lists the names and adds, edits, deletes and goes to them. Renaming a name rewrites the formulas that use it, on every sheet; a rename that would change what a formula means (the formula has a variable of that name, or calls the name and the new name is a function) is refused.
  - A name whose sheet is removed keeps working as a constant or with sheet-qualified references (`getNames()` reports `sheet: ''`), and `setNames(getNames())` restores it unchanged. `names-change` also fires when a sheet rename or removal changes the names.
  - Changes users make to names fire the cancelable `before-names-change` and are refused in read-only mode.
- Picking references while typing a formula: where a reference fits (after `=`, an operator, `(` or `,`), a click on a cell puts its reference into the formula and a drag puts a range. With a formula open, clicking another sheet's tab (or Ctrl+PageDown / PageUp, Alt+PageDown / PageUp in the editor) shows that sheet without ending the edit, and cells picked there with the mouse or the arrow keys are written with the sheet's name (`=A1+Orders!B3`). Enter and Escape return to the edited cell's sheet.
- `registerFunction(name, fn, options)`: `options.args` says how each argument is passed (`'number'`, `'text'` or `'value'` arguments make the function work element by element on arrays, `'reference'` passes a `RefValue`), `options.volatile` recalculates the function on every change. Functions receive `ctx.cell` and `ctx.sheet`. A function can return an array (a JS array of rows, or a flat array for a column), which spills.
- `FormulaEngine`: `evaluateValue()` (the value instead of its text, a `RangeValue` for arrays), `evaluateCommitted()` (evaluates against the results of the last recalculation instead of computing precedents again; conditional-format formulas use it, so they test what the grid shows and `ROW()` / `COLUMN()` in them are the tested cell's), `referenceOf()` (the cells a reference or name stands for), sheets (`addSheet()`, `setActiveSheet()`, a `sheet` argument on the data and recalculation methods, `changes` by sheet), names, `spillRange()`, `setSheetSize()`. New exports: `RefValue`, `LambdaValue`, `parseFormula()`, `tokenizeFormula()`, `mapFormulaReferences()`, `formatReference()`, `isValidName()`, `renameSheetInFormula()`, `renameNameInFormula()`, the list helpers (`listToFormula()`, `listItemsOf()`, `listToText()`, `parseListText()`), `validateSheetName()`, `Y11nSheetTabs`, `Y11nNameManager`.

- Conditional formatting. A rule is a range, a condition and a format; rules live beside the data, are evaluated after recalculation and are merged over the cells' own formats when they are drawn, so `getData()`, copy, sort and CSV export still see the real formats.
  - Highlight rules: cell value (greater, less, between, equal, with numbers, text or `=formula` operands), text contains / begins / ends, dates (today, last 7 days, this week, next month, ...), blanks, errors, duplicates and unique values, top or bottom N (or percent), above or below average, and formula rules written for the top-left cell and shifted like a filled formula.
  - In-cell graphics: 2- and 3-color scales, data bars (negative bars grow left from a zero axis) and five icon sets (`arrows3`, `arrows5`, `shapes3`, `symbols3`, `bars5`).
  - Excel's precedence: rules are kept in priority order, formats merge with the earlier rule winning, and `stopIfTrue` ends the evaluation for a cell.
  - Accessibility: every rule has a short label (generated, or set with `label`) that is part of each matching cell's accessible name and of the active-cell announcement ("B6: 150, above average"). Color scales and data bars announce the cell's position, icons have text alternatives and differ in shape, color scales pick a contrasting text color, and forced-colors mode shows an edge marker for highlights, a meter line for scales and bars, and system-colored icons.
  - API: `addConditionalFormat()`, `updateConditionalFormat()`, `removeConditionalFormat()`, `moveConditionalFormat()`, `getConditionalFormats()`, `setConditionalFormats()`, `clearConditionalFormats()`, `getConditionalFormatResult()`, and for user actions `applyConditionalFormatPreset()`, `clearSelectionConditionalFormats()` and `openConditionalFormatManager()` / `closeConditionalFormatManager()`.
  - A rule manager dialog (Alt+Shift+C) to add, edit, reorder and delete rules and set stop-if-true, and a Conditional formatting menu on the toolbar with one-step presets (fires `conditional-format-action`).
  - Undoable; fires `conditional-format-change` and, for user changes, the cancelable `before-conditional-format-change`. Rules move with inserted and deleted rows/columns (ranges and rule formulas are rewritten), survive `setData()`, and are refused for users in read-only mode.
  - Range statistics (averages, top/bottom cut-offs, duplicate counts, scale bounds) are cached per rule and recomputed only when a cell inside the rule's range changes.
  - New CSS custom properties `--ls-data-bar-color` and `--ls-data-bar-negative-color`. New exports: `ConditionalFormatEvaluator`, `normalizeConditionalRule()`, `describeCondition()`, `conditionalFormatPreset()`, `adjustRulesForStructureChange()`, `clearRulesInRange()`, `rangeToA1()`, `parseA1Range()`, `Y11nConditionalFormatDialog` and the `ConditionalFormat*` types.

- Defined names can use letters of any script (`KDV_Oranı`, `İndirim`, `Ürün.Fiyatı`), and sheet names made of such letters need no quotes in formulas (`=Satış!A1`). `isValidName()`, the name manager and the Name Box accept them.
- `foldCase(text)`: the locale-independent case fold the engine compares text with.
- Localisation primitives, for showing and reading numbers, dates and formulas the way a reader writes them while everything stored stays canonical (the grid does not use them yet):
  - Locales: built-in `en-US` and `tr-TR` (`EN_US`, `TR_TR`), `resolveLocale(tag)` (falls back to the language, then en-US), `defineLocale(tag, definition)` and the `LocaleDefinition` type.
  - `formatNumber(value, opts, locale?)`: an optional locale maps the separators, puts the percent sign first where the locale does (`%15`) and places currency symbols by kind (`₺1.234,50`, `1.234,50 TL`). `formatGeneral(n, locale)` writes a number without a format.
  - `parseLocalInput(text, locale)` reads typed tr input (`1.234,56`, `%15`, `1.200 TL`, `30.11.2026`, `30.11.26 14:30`) as `parseInput` reads en-US input, and `canonicalLiteral(text, locale)` converts values pasted from outside.
  - `localizeFormula(formula, locale)` and `canonicalizeFormula(text, locale)` (`=SUM(A1;1,5)` ↔ `=SUM(A1,1.5)`, `{1\2;3\4}` ↔ `{1,2;3,4}`).
  - `seriesFor(cells, locale?)` continues the locale's day and month names; `compareSortValues(a, b, direction, textOrder?)` takes a collator; `FOLDED_TEXT_ORDER`.

### Changed

- `<y11n-format-toolbar>` is now `<y11n-toolbar>` and its class `Y11nToolbar` (was `Y11nFormatToolbar`), since it is no longer only about formats. Rename the element in your markup and the import, if you use the class.
- `<y11n-toolbar>` shows all its controls by default, the new ones included. A toolbar that is wired by hand needs `items="font textAlign styles"` (the earlier set) or handlers for `toolbar-action`; or give it a `target` and drop the handlers.
- In read-only mode the toolbar keeps the controls that a read-only grid still supports (copy, fit column width, filter, freeze panes, find, name manager) instead of disabling everything.
- The toolbar's accessible name is "Spreadsheet toolbar" (was "Cell formatting"); set `label` to change it. Its Clear formatting button has an icon instead of ✘.
- The toolbar's color controls fire `format-action` when a color is chosen (`change`), not on every step of a drag in the color picker, so a color is one undo step.
- Conditional-format value rules (greater than, between, ...) compare text in a fixed order, `foldCase` then code units, instead of the browser language's collation, so every co-editor sees the same highlights. Accented letters now sort after `z` in these rules (`Çorum` is greater than `M`).
- The grid no longer takes the keyboard focus from a control outside it: a change made while the focus is elsewhere (a toolbar button used from the keyboard, a button of the page that calls `undo()` or `goTo()`) leaves it there, an edit that ends because the user went to another control leaves it on that control, and the rule manager, name manager and Paste Special return it to the outside control that opened them.
- `toggleFormat()`, `sortSelection()`, `toggleFilter()`, `paste()`, `openPasteSpecial()`, `applyConditionalFormatPreset()` and `clearSelectionConditionalFormats()` commit an edit in progress before they act, and only end the edit when it is a formula kept open on another sheet.
- Conditional-format rules added without an id get one with a random part (`cf-1-3f9a0c2e`, was `cf-1`), so rules made in different sessions or by different co-editors don't collide.
- `computeSelectionFormat()` also reports `verticalAlign`, `wrap` and `numberFormat`.
- The formula bar's cell reference is an `<input>` (the Name Box) instead of an `<output>`, and the formula input has the class `formula-input`: code that reached into the formula bar with `querySelector('input')` now finds the Name Box first.
- A click on a cell while a formula is being typed, with the caret where a reference fits, picks that cell instead of committing the edit.
- `adjustFormulaForStructureChange()` and `shiftFormulaReferences()` use the formula tokenizer instead of a regular expression, so they handle whole-column, whole-row and sheet-qualified references. `adjustFormulaForStructureChange()` takes a third argument naming the formula's sheet and the sheet that changed.
- Formulas that used to fail now work, which can change what a sheet shows: `=A1:A3` and other array results spill instead of showing `#VALUE!`, and `=IF(A1:A3>1, 1, 0)` returns an array instead of testing only the range's first cell.
- Errors propagate in more places, as in Excel: `AND` / `OR` over a range that contains an error give that error, and error text typed into a cell (`#N/A`) is an error to the formulas that read it. Text always compares as less than `TRUE` / `FALSE`. `=2^1024` is `#NUM!`.
- Aggregates skip a blank cell given as a single reference, as they do in ranges: `=COUNT(A1)` and `=COUNTA(A1)` are 0 for an empty `A1`, and `=AVERAGE(A1, B1)` ignores an empty cell.

### Fixed

- `setData()` on an empty grid (and the first `data` assignment) kept the `displayValue` and `type` the caller's copy carried for literal cells, so `'95'` given as `type: 'text'` stayed text and its number format never applied; they are now derived from `rawValue`, as `setSheetData()` and later `setData()` calls already did.

- The grid, toolbar, sheet tabs and rule manager work under a strict Content-Security-Policy (`style-src 'self'` without `'unsafe-inline'`). Their inline styles (column widths, frozen panes, virtual-scroll spacers, cell formats, conditional-format bars, meters and icons, color indicators, the tab drop indicator) were set as `style` attributes, which such a policy refuses, so the grid collapsed into one column. They are now set through the CSSOM.
- Aggregates count only numbers from a reference, a range or an array, as Excel does in every locale: number text (`1.5`, or `1,5` in a `calcLocale: 'tr-TR'` workbook) and `TRUE`/`FALSE` in `A1:A3` or `A1` no longer count in `SUM`, `AVERAGE`, `MIN`, `MAX`, `COUNT`, `PRODUCT`, `MEDIAN`, `SUMSQ`, `VAR`/`STDEV` and the other statistical aggregates. Direct arguments are still coerced (`=SUM("1,5")` is 1.5 in tr), and the A-variants (`AVERAGEA`, `MAXA`, `MINA`, `VARA`, …), `COUNTA` and `CONCAT` still see text and booleans in ranges.
- Saved data can no longer crash the grid: a number format with `decimals` outside 0..20 is clamped instead of throwing during recalculation, and a formula with a very long operator chain (`=1+1+1+…`, tens of thousands deep) or over 8192 characters is `#ERROR!` instead of overflowing the stack.
- Text comparisons that ignore case treat Turkish `İ` as `i` in every locale: `MATCH("istanbul", {"İSTANBUL"}, 0)`, `VLOOKUP`, `XMATCH`, `COUNTIF` / `SUMIF` and the other criteria functions, `=` and `<>`, `SEARCH`, `UNIQUE`, `SORT`, `SWITCH`, `TEXTSPLIT` / `TEXTBEFORE` / `TEXTAFTER`, conditional-format text and duplicate rules, and sheet and name lookups used to miss it, because `"İ".toLowerCase()` is two characters (`i` and a combining dot); wildcards such as `"İst*"` matched nothing. The dotless `ı` stays a letter of its own.
- A sheet named `İstanbul` is found by `'istanbul'!A1` and counts as taken for `istanbul`; renaming `İl` to `il` in the name manager changes its spelling instead of renaming it.
- `TEXT(x, "#,##0.00")` no longer uses the browser's number formatting, so it gives the same text everywhere (unchanged in browsers that formatted en-US as expected).
- Selected cells with a background color of their own (from a format, and now from a conditional format) show the selection tint over the fill. The inline background used to hide it, leaving only the active cell's outline.

## [1.4.0] - 2026-11-10

### Added

- Typed input is recognised as in Excel: `15%`, `$1,200` (also `€`, `£`, `¥`), `1,234.5`, `2026-01-05`, `14:30` and `2026-01-05 14:30` are stored as numbers and the cell gets the matching number format (unless it already has one of that type). A plain number typed into a percent cell is a percentage (`13` → 13%, like Excel's automatic percent entry). Percent and date cells are edited as displayed. The `raw-input` attribute turns this off; `parseInput()` is exported.
- Status bar under the grid with the Average, Count and Sum of the selection (skipping filtered rows), and Alt+Shift+S to announce them. `hide-status-bar` attribute, `status-bar` CSS part, `--ls-status-bg` / `--ls-status-color`.
- Paste values (Ctrl+Shift+V) and a Paste Special dialog (Ctrl+Alt+V) with All / Values / Formats and Transpose. API: `paste({ mode, transpose })`, `openPasteSpecial()`. `ClipboardManager.paste()` takes `{ values, transpose }` options, and `copy()` / `cut()` an optional function giving formula cells' computed values.
- Shortcuts: Alt+= (AutoSum), Ctrl+; / Ctrl+Shift+; (today's date / the current time), Ctrl+' / Ctrl+Shift+' (formula / value from the cell above), Ctrl+Shift+1 / 3 / 4 / 5 / ` (number, date, currency, percent, general format).
- The fill handle continues single dates, day and month names, and text ending in a number (`Item 1` → `Item 2`). Double-clicking it fills down as far as the adjacent column has data; Ctrl+Alt+D does the same when the selection has no empty cells. `seriesFor()` is exported.
- Formula functions: `ISBLANK`, `ISNUMBER`, `ISTEXT`, `ISLOGICAL`, `ISERROR`, `ISERR`, `ISNA`, `STDEV`, `STDEV.S`, `STDEV.P`, `VAR`, `VAR.S`, `VAR.P`, `SUMPRODUCT`, `EDATE`, `EOMONTH`, `PMT`, `FV`, `PV`, `NPV`. Function names may contain dots.

## [1.3.0] - 2026-11-08

### Added

- Filters: Ctrl+Shift+L adds a filter to a table (its first row is the header row) and Alt+Down on a header cell, or its button, opens an accessible filter menu: a dialog with sort, clear, a search box and a value checklist. API: `setFilter()`, `setColumnFilter()`, `reapplyFilter()` (also Ctrl+Alt+L), `removeFilter()`, `getFilter()`, `isRowHidden()`, `toggleFilter()`, `openFilterMenu()`. Values are compared as displayed. Rows re-filter only when the filter changes or is reapplied, not on every edit. Hidden rows take no space and keep their `aria-rowindex`. Navigation, copy, cut, paste, clear, fill, Ctrl+Enter, formatting shortcuts and sorting skip them, and deleting rows that include hidden ones is refused. Works in read-only mode and survives `setData()`. Undoable; fires `filter-change` and, for user changes, the cancelable `before-filter`. The filter moves with inserted and deleted rows/columns. New CSS custom properties `--ls-filter-button-color`, `--ls-filter-button-bg`, `--ls-filter-active-color`, `--ls-filtered-row-header-color` and `--ls-filter-menu-bg`.
- `ClipboardManager.copy()` / `cut()` take an optional list of rows to copy, and `paste()` / `parseTSV()` an optional row mapper, so copies and pastes can skip rows
- Sorting: `sort(range, keys, { hasHeader })` sorts the rows of a range by one or more columns, and `sortSelection(direction)` / Alt+Shift+Up / Alt+Shift+Down sort the selection or the table around the active cell by its column, keeping a detected header row in place. Numbers, text, `FALSE`, `TRUE`, errors, then blanks (always last); stable. Formulas in moved rows keep pointing at their own row. Undoable; fires `data-change` (`operation: 'sort'`), `sort-change` and, for user sorts, the cancelable `before-sort`. User sorts refuse to move read-only cells.
- `compareSortValues()` and `sortValueOf()` utility exports
- Frozen panes: `frozen-rows` / `frozen-cols` attributes, `freezePanes()` / `unfreezePanes()`, and Alt+Shift+F to freeze above and left of the active cell (or unfreeze), announced. Frozen cells are sticky within the grid, so ARIA row/column indexes are unchanged. The frozen area follows inserted and deleted rows/columns like Excel; not undoable (a view setting); fires `freeze-change`. Ctrl+Home goes to the first unfrozen cell. New CSS custom properties `--ls-cell-bg` and `--ls-frozen-line-color`.
- Resizable columns: drag a column header's right border (Escape cancels), double-click it to fit the content, or press Alt+Shift+Left / Right (8px steps, announced) and Alt+Shift+0 (fit). Selected whole columns resize together. Works in read-only mode. API: `getColumnWidth()`, `getColumnWidths()`, `setColumnWidth()`, `setColumnWidths()`, `autoFitColumns()`. Undoable; fires `column-resize` and, for user resizes, the cancelable `before-column-resize`. Widths move with their columns on insert/delete.

### Fixed

- The grid sets `scroll-padding` for its sticky header row and row header (and frozen panes), so the browser's own focus scrolling and scroll snapping no longer leave cells under the headers.
- Number formatting no longer re-evaluates formulas from scratch after a recalculation; it reuses the engine's cached results (new `FormulaEngine.resultFor()`). Formatting long formula chains was quadratic: sorting or undoing 2,000 rows of chained currency formulas took about 4 s and now takes about 20 ms.
- Recalculating after very large changes (hundreds of thousands of cells) no longer slows down quadratically.
- Undo no longer reverts changes in the wrong order, scrambling data, when an event listener makes a change while another is applied (for example re-sorting on every `data-change`). Each change is now recorded for undo before its events fire; a change made during undo clears the redo stack.
- Pasting an HTML table with merged cells (`colspan`/`rowspan`), as Excel and Google Sheets put on the clipboard, no longer shifts the following values into the wrong columns. The value lands in the merge's top-left cell and the cells it covered are pasted as empty.
- `--ls-cell-width` and `--ls-cell-height` now accept any CSS length (`7rem`, `2em`, `calc(...)`). Non-px values were read as px (`7rem` as 7px), which broke scrolling, virtual rendering and editor placement. Changing either variable at runtime now re-renders the grid.
- The grid now sets `aria-multiselectable="true"`, since a rectangular selection selects many cells at once

## [1.2.0] - 2026-11-07

### Added

- Insert and delete rows/columns: `insertRows()`, `deleteRows()`, `insertColumns()`, `deleteColumns()` and Ctrl+Shift+= / Ctrl+- on whole-row/column selections. Formula references are rewritten to follow their cells; references to deleted cells become `#REF!`. Undoable; fires `structure-change` and the cancelable `before-structure-change`.
- Find bar (Ctrl/Cmd+F) with match count and next/previous navigation, plus `findCells()`, `openFind()` and `closeFind()`
- Fill handle: drag the selection's corner to fill; numeric runs continue their linear trend. Keyboard equivalent: Ctrl+Alt+D / Ctrl+Alt+R
- Per-cell `readOnly` flag on `CellData`
- `validateCell` property and `validation-error` event
- Cancelable `cell-edit-start` and `before-change` events
- `#REF!` and other error codes can be written as literals in formulas
- `adjustFormulaForStructureChange()` and `shiftFormulaReferences()` utility exports

### Fixed

- `IFERROR` no longer evaluates its fallback when the value is not an error, so an error in an unused fallback can't replace a valid result
- Copying, pasting or filling a range formula so that one end moves off the grid now yields a parseable `#REF!` instead of `#ERROR!`
- The formula bar no longer keeps a rejected draft, which could be committed into the next cell

## [1.0.0] - 2026-02-26

### Added

- Accessible spreadsheet grid implementing the WAI-ARIA grid pattern
- Virtual rendering for large datasets (only visible cells + buffer are rendered)
- Formula engine with recursive descent parser supporting 30+ functions
  - Arithmetic: SUM, AVERAGE, MIN, MAX, COUNT, ABS, ROUND, MOD, POWER, CEILING, FLOOR
  - String: UPPER, LOWER, LEN, TRIM, CONCAT, LEFT, RIGHT, MID, SUBSTITUTE, FIND, TEXT, VALUE
  - Logical: IF, AND, OR, NOT, IFERROR
  - Lookup: VLOOKUP, INDEX, MATCH, SUMIF, COUNTIF
- Cell references (relative, absolute, mixed) with F4 cycling
- Range references (e.g. A1:B10) in formulas
- Dependency tracking with BFS-based targeted recalculation
- Custom function registration via `registerFunction()` API
- Keyboard navigation (arrow keys, Tab, Shift+Tab, Ctrl+A, Escape)
- Arrow-key reference insertion while editing formulas
- Cell editing via Enter, double-click, or direct character input
- Formula bar component (`<y11n-formula-bar>`) with raw/formatted mode toggle
- Format toolbar component (`<y11n-format-toolbar>`) for cell styling
- Cell-level formatting: bold, italic, underline, strikethrough, text color, background color, font size, text alignment
- Undo/redo with up to 100 history entries
- Clipboard support (copy, cut, paste) with TSV and HTML formats
- Format-aware clipboard (preserves cell formatting on copy/paste)
- Range selection via Shift+Click, Shift+Arrow, mouse drag, Ctrl+A
- Read-only mode
- Custom events: `cell-change`, `selection-change`, `data-change`, `format-change`
- Public API: `getData()`, `setData()`, `setCellFormat()`, `getCellFormat()`, `setRangeFormat()`, `clearCellFormat()`
- Configurable rows and columns via properties
- CSS custom properties for theming (prefixed with `--ls-`)
- Shadow DOM encapsulation with `part="editor"` for external styling

[1.0.0]: https://github.com/egeozcan/accessible-spreadsheet-component/releases/tag/v1.0.0
