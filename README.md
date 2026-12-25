# y11n-spreadsheet

An accessible spreadsheet web component built with [Lit 3.0](https://lit.dev). Implements the [WAI-ARIA grid pattern](https://www.w3.org/WAI/ARIA/apg/patterns/grid/) with virtual rendering, a formula engine, undo/redo, and clipboard support.

## Features

- Full keyboard navigation (arrows, Ctrl+Arrow data-edge jumps, Tab, Enter, Escape, Ctrl+A)
- Row/column selection via headers (click, Shift+click, drag) or Ctrl+Space / Shift+Space
- Fill down/right (Ctrl+D / Ctrl+R), a draggable fill handle that continues numbers, dates, day and month names and numbered text (double-click it to fill down the table), and multi-cell entry (Ctrl+Enter)
- Typed input like `15%`, `$1,200`, `1,234.5`, `2026-01-05` or `14:30` is stored as a number with the matching format
- Status bar with the Sum, Average and Count of the selection (Alt+Shift+S reads them out)
- AutoSum (Alt+=), today's date / the time (Ctrl+; / Ctrl+Shift+;), quick number formats (Ctrl+Shift+1 / 3 / 4 / 5 / `)
- Paste values (Ctrl+Shift+V) and an accessible Paste Special dialog (Ctrl+Alt+V) with Values, Formats, Validation, Comments and Transpose
- A menu of commands on every cell (right click, Shift+F10 or the Menu key)
- Insert and delete rows/columns, with formula references rewritten to follow their cells
- Frozen panes: keep header rows and columns in view while scrolling (`frozen-rows` / `frozen-cols`, Alt+Shift+F)
- Resizable columns: drag a header border, double-click it to fit the content, or use Alt+Shift+Left / Right and Alt+Shift+0
- Rows that are as tall as their wrapped or large text, or as tall as you make them; rows and columns that can be hidden
- Merged cells that stay usable with the keyboard and a screen reader: one cell to arrow keys, selection and announcements
- Slicers: lists of values on the sheet that filter a table or a pivot table with a click or the keyboard
- Several lines in a cell (Alt+Enter), in the inline editor and the formula bar
- Sort a range or the table around the active cell (Alt+Shift+Up / Down), by one or more columns, with header detection
- Filter a table by the values in its columns, from an accessible header menu (Alt+Down) or the API; edits, fills and pastes skip the hidden rows. Every table on a sheet can have its own filter
- Excel's number format codes (`#,##0.00;[Red](#,##0.00)`, `[h]:mm`, `# ?/?`), borders, fonts and indents, with a Format cells dialog (Ctrl+1). A number that doesn't fit its column is rounded or shown as `####`, never cut off
- Tables as in Excel: they have a name, grow while you type below them, fill a column's formula down, and have a totals row. Formulas use them by name (`=SUM(Sales[Amount])`, `=[@Units]*[@Price]`)
- Pivot tables that are always up to date: a dialog with labelled fields (nothing to drag) writes a `GROUPBY` or `PIVOTBY` formula. Subtotals, grouping of dates and numbers, filters, shares, and the rows behind a number on a new sheet
- Charts (column, bar, line, area, pie, doughnut, scatter, combo) and sparklines. Every chart has a description in words, a table of its values and points the keyboard moves through; series differ by pattern, dash and marker, not only by color
- Conditional formatting: highlight rules (values, text, dates, duplicates, top/bottom, averages, formulas), color scales, data bars and icon sets, with a rule manager dialog (Alt+Shift+C). Every rule has a label that is announced with its cells, so color never carries the meaning alone
- Find (Ctrl+F) with match count and next/previous navigation
- An optional toolbar element with buttons for all of the above, which wires itself to a grid and shows only the controls you choose
- Data validation as in Excel, stored in the workbook: lists, numbers, dates, text lengths and formulas, with input messages and three kinds of alert
- Comments on cells, with replies and threads that can be resolved
- What-if analysis: goal seek, data tables (`=TABLE()`) and scenarios
- Per-cell read-only flag, validation by your own code, and cancelable `cell-edit-start` / `before-change` events
- Sheet protection as in Excel (locked cells except those marked unlocked, optional filtering) and workbook structure protection
- Reading and writing Excel files (`y11n-spreadsheet/xlsx`), with a report of what a file or a workbook has that the other can't hold
- CSV/TSV import and export
- Copy/cut/paste with HTML and TSV clipboard formats
- Undo/redo with Ctrl+Z / Ctrl+Shift+Z (or Ctrl+Y)
- Formula engine with more than 350 built-in functions and custom function support
- Dynamic arrays: a formula whose result is an array spills into the cells below and to the right of it (`=A1:A3*2`, `FILTER`, `SORT`, `UNIQUE`, `SEQUENCE`), with `#SPILL!`, `A1#` and `@`
- Lists and arrays in cells: several values in one cell (Ctrl+J), a popup that shows them (Alt+Down), filtering by item, and `HAS` / `HASANY` / `HASALL` / `FLATTEN`
- Multiple sheets with accessible sheet tabs and cross-sheet references (`=Sheet2!A1`, `=SUM(Data!A:A)`)
- Defined names for ranges, constants and functions (`=SUM(sales)`, `=double(4)`), with a Name Box to go to a cell, range or name and to name the selection (Ctrl+G), and a name manager dialog (Ctrl+F3)
- `LET` and `LAMBDA`, with `MAP`, `REDUCE`, `BYROW` and `BYCOL`
- References picked with the arrow keys or the mouse while typing a formula, on other sheets too
- Virtual rendering for large datasets (1000+ rows)
- Dual-mode formula bar (raw / formatted) with a Name Box
- Read-only mode
- CSS custom properties for theming
- Shadow DOM encapsulation
- Screen reader support with ARIA live regions

## Install

```bash
npm install y11n-spreadsheet
```

Lit is a peer dependency:

```bash
npm install lit
```

The components work under a strict Content-Security-Policy (`style-src 'self'` without `'unsafe-inline'`): they set inline styles only through the CSSOM, never as `style` attributes.

## Quick start

```html
<script type="module">
  import 'y11n-spreadsheet';
</script>

<y11n-spreadsheet rows="50" cols="10"></y11n-spreadsheet>
```

## Usage

### Basic grid with data

```js
import 'y11n-spreadsheet';
import { cellKey } from 'y11n-spreadsheet';

const sheet = document.querySelector('y11n-spreadsheet');

const data = new Map();
data.set(cellKey(0, 0), { rawValue: 'Name',  displayValue: 'Name',  type: 'text' });
data.set(cellKey(0, 1), { rawValue: 'Score', displayValue: 'Score', type: 'text' });
data.set(cellKey(1, 0), { rawValue: 'Alice', displayValue: 'Alice', type: 'text' });
data.set(cellKey(1, 1), { rawValue: '95',    displayValue: '95',    type: 'number' });
data.set(cellKey(2, 1), { rawValue: '=SUM(B1:B2)', displayValue: '95', type: 'number' });

sheet.setData(data);
```

### Properties

| Property | Attribute | Type | Default | Description |
|----------|-----------|------|---------|-------------|
| `rows` | `rows` | `number` | `100` | Number of rows |
| `cols` | `cols` | `number` | `26` | Number of columns |
| `data` | - | `GridData` | `new Map()` | Sparse cell data (`Map<string, CellData>`) |
| `readOnly` | `read-only` | `boolean` | `false` | Disables editing |
| `calcBudget` | `calc-budget` | `number` | unset | Milliseconds a recalculation (a load included) may take, and conditional-format formulas in one render. Out of time, the formulas not finished show `#BUSY!` and are tried again with the next change (see [Saving as the user works](#saving-as-the-user-works)). Unset: no limit |
| `structureProtected` | `structure-protected` | `boolean` | `false` | Users cannot add, delete, rename or move sheets, or change defined names (see [Sheet protection](#sheet-protection)) |
| `functions` | - | `Record<string, FormulaFunction>` | `{}` | Custom formula functions |
| `frozenRows` | `frozen-rows` | `number` | `0` | Rows at the top that stay in view while scrolling (see [Frozen panes](#frozen-panes)) |
| `frozenCols` | `frozen-cols` | `number` | `0` | Columns at the left that stay in view while scrolling |
| `autoExpandTables` | - | `boolean` | `true` | A [table](#tables) grows when the user types or pastes right below or beside it, and a formula entered in an empty column of a table fills the column |
| `validateCell` | - | `(cellId, value) => string \| null \| undefined` | - | Validates user-entered values; return a message to reject one (see [Validation and edit control](#validation-and-edit-control)) |
| `validationRules` | - | `readonly ValidationRule[]` | `[]` | [Single-choice dropdowns and numeric limits](#validation-and-edit-control) set by your code, not stored in the workbook. For rules that users can change and that are saved, see [Data validation](#data-validation) |
| `rawInput` | `raw-input` | `boolean` | `false` | Store typed values exactly as entered, without recognising percentages, currency, dates and times (see [Typed input](#typed-input)) |
| `overflowNumbers` | `overflow-numbers` | `'fit' \| 'clip'` | `'fit'` | A number too wide for its column is rounded, or shown as `####` when it has a number format (see [Numbers that don't fit](#cell-formats)). `clip` cuts its text off, as before 2.4 |
| `autoFitRows` | `auto-fit-rows` | `boolean` | `true` | Rows are as tall as their wrapped text and large fonts need (see [Row heights](#row-heights)). `auto-fit-rows="false"` keeps them at the default height, as before 2.4 |
| `cellMenu` | `cell-menu` | `'all' \| 'objects'` | `'all'` | Which cells open the [menu of commands](#cell-menu) on a right click, Shift+F10 or the Menu key: every cell, or, as before 2.4, those of tables and pivot tables |
| `disabledShortcuts` | `disabled-shortcuts` | `string[]` | `[]` | [Shortcuts](#keyboard-shortcuts) to leave to the page or the browser: `formatCells` (Ctrl+1), `hideRows` (Ctrl+9), `unhideRows` (Ctrl+Shift+9), `comments` (Shift+F2), `dataMenu` (Alt+Shift+D), `lineBreak` (Alt+Enter while editing). In the attribute, separate them with spaces or commas |
| `currentUser` | - | `{ id?, name } \| null` | `null` | Who writes the [comments](#comments) made here. Without it the author is "Author" |
| `commentsInReadOnly` | `comments-in-read-only` | `boolean` | `false` | Lets the user comment in a read-only grid |
| `gridLabel` | `grid-label` | `string` | `'Spreadsheet'` | The grid's accessible name. Give each grid its own when a page has several |
| `hideStatusBar` | `hide-status-bar` | `boolean` | `false` | Hide the status bar under the grid |
| `locale` | `locale` | `string` | unset | The reader's locale (BCP-47; built in: `en-US`, `tr-TR`): how numbers, dates and formulas are shown and typed, and the language of the grid's text. Unset: exactly as without localisation (see [Localisation](#localisation)) |
| `strings` | - | `SpreadsheetStringsOverride` | - | Messages to replace, by part, over the locale's own |
| `collaborative` | `collaborative` | `boolean` | `false` | The user's sequenced actions (rows, columns, sorts, their undo, sheets, names) are proposals the server confirms (see [Collaboration](#collaboration-operations)) |
| `calcLocale` | `calc-locale` | `string` | `'en-US'` | The workbook's calculation locale: how formulas turn text into numbers and numbers into text. Stored in the workbook, the same for every reader |
| `headerRow` | `header-row` | `number` | unset | Zero-based row containing column headings for Alt+Shift+H |
| `labelColumn` | `label-column` | `number` | unset | Zero-based column containing row labels for Alt+Shift+H |
| `sheetTabs` | `sheet-tabs` | `boolean` | `false` | Show the sheet tabs even with a single sheet, so users can add sheets. With more than one sheet the tabs always show (see [Multiple sheets](#multiple-sheets)) |
| `sheets` | - | `string[]` (read-only) | `['Sheet1']` | Names of the sheets, in tab order |
| `activeSheet` | - | `string` | `'Sheet1'` | Name of the sheet being shown. Assign a sheet's name to show it |
| `collaborators` | - | `Collaborator[]` | `[]` | Where co-editors are: an outline and a name tag on their cells, read to screen readers (see [Presence](#presence)) |

With several sheets, `rows`, `cols`, `data`, `frozenRows` and `frozenCols` are those of the sheet being shown.

### Methods

```js
sheet.getData()          // Returns a copy of the grid data (of the sheet being shown)
sheet.setData(data)      // Replaces grid data (clears undo/redo)
sheet.getWorkbook()      // the whole workbook as plain data to save (see Saving and loading workbooks)
sheet.loadWorkbook(json) // checks it and replaces the whole workbook; fires workbook-load
sheet.busy               // true while a clipboard operation or a large paste is still to finish
await sheet.settle()     // resolves once nothing is (see Saving as the user works)
sheet.flush()            // finishes a large paste, fill or clear now, not over several frames
sheet.commitEdit()       // ends an open edit as a blur would, also while a reference is being picked
sheet.cancelGestures()   // ends a pointer drag in progress (resize, fill, selection, tab move) as Escape would
sheet.registerFunction('DOUBLE', (ctx, val) => Number(val) * 2)
sheet.registerFunction('NET', (ctx, gross) => gross / 1.19, { args: ['number'] }) // called once per element of a range

// Localisation (see Localisation)
sheet.getShownText('0:0')                // what the cell shows the reader: '1.234,5' in tr-TR
sheet.toLocalFormula('=SUM(A1,1.5)')     // '=SUM(A1;1,5)' in tr-TR
sheet.toCanonicalFormula('=SUM(A1;1,5)') // '=SUM(A1,1.5)'

// Formatting
sheet.setCellFormat('0:0', { bold: true, verticalAlign: 'top', wrap: true })
sheet.setRangeFormat({ start: { row: 1, col: 1 }, end: { row: 9, col: 1 } },
  { numberFormat: { type: 'date', datePattern: 'DD/MM/YYYY' } })
sheet.setCellFormat('0:1', { borders: { bottom: { style: 'double' }, top: null } }) // side by side: null removes one, the others stay

// The selection, and what a user does to it. These back your own buttons (the toolbar uses them).
// Each does what its keyboard shortcut does: those that change cells are refused in read-only mode,
// leave read-only cells and rows hidden by the filter alone, go through the cancelable before-…
// events, are one undo step and are announced. An edit in progress is committed first
sheet.getSelection()                  // { range: { start, end }, activeCell: { row, col } }
sheet.getSelectionFormat()            // the format all selected cells share, e.g. { bold: true }
sheet.formatSelection({ textAlign: 'center' })
sheet.toggleFormat('bold')            // what Ctrl+B does; also 'italic', 'underline', 'strikethrough'
sheet.clearSelectionFormat()
sheet.setSelectionBorders('outline', { style: 'medium' }) // 'all', 'inside', 'bottom', ..., 'none'; no line given: thin
sheet.openFormatDialog('border')      // the Format cells dialog (Ctrl+1), on a tab
sheet.changeDecimals(1)               // one more decimal place in each number's own format; -1 for one fewer
sheet.insertRowsAtSelection('above')  // as many rows as the selection spans; or 'below'
sheet.insertColumnsAtSelection('left') // or 'right'
sheet.deleteSelectedRows()
sheet.deleteSelectedColumns()
sheet.autoSum()                       // what Alt+= does
sheet.toggleLists()                   // what Ctrl+J does
sheet.cut()                           // what Ctrl+X does
sheet.copy()                          // what Ctrl+C does (also in read-only mode, like the three below)
sheet.autoFitSelectedColumns()        // what Alt+Shift+0 does
sheet.freezePanesAsUser()             // what Alt+Shift+F freezes: up to the active cell. (1, 0): the first row; (0, 0): unfreeze.
                                      // Unlike freezePanes() it refuses what would not leave room to scroll, and announces
sheet.reapplyFilterAsUser()           // what Ctrl+Alt+L does: unlike reapplyFilter() it takes in rows added under the table,
                                      // fires before-filter and announces the rows shown

// Undo and redo
sheet.undo()                          // true if a change was undone
sheet.redo()
sheet.canUndo                         // history-change fires when canUndo or canRedo change, and when setData() starts a fresh history
sheet.canRedo

// A message for screen readers, through the grid's live region
sheet.announce('Saved')

// Read the active cell with table labels, even if the labels have scrolled out of view
sheet.headerRow = 0     // column headings in the first row
sheet.labelColumn = 0   // row labels in column A
sheet.announceCellContext() // e.g. "D42, Total, Widget A: $59.90"
sheet.announceCellDescription() // the same with the cell's format in words, its input rule and whether it is locked
sheet.describeCell({ row: 1, col: 0 }) // that text, without saying it; the active cell without an argument

// Move the keyboard focus to the active cell (or to the editor while a cell is being edited)
sheet.focus()

// CSV / TSV
sheet.toCSV()                                   // display values, A1 → last used cell
sheet.toCSV({ values: 'raw', delimiter: '\t' }) // formulas, as TSV
sheet.toCSV({ range: { start: { row: 0, col: 0 }, end: { row: 9, col: 3 } } })
sheet.fromCSV(text)                             // write at A1 (undoable)
sheet.fromCSV(text, { strict: true, literal: true }) // refuse overflow and preserve text
sheet.fromCSV(text, { start: { row: 5, col: 0 }, delimiter: ';' })

// Rows and columns (undoable; the grid grows/shrinks)
sheet.insertRows(2)        // insert one row before row 3
sheet.insertRows(0, 5)     // insert five rows at the top
sheet.deleteRows(4, 2)     // delete rows 5–6
sheet.insertColumns(1)     // insert a column before B
sheet.deleteColumns(3)     // delete column D

// Sorting (undoable)
const table = { start: { row: 0, col: 0 }, end: { row: 9, col: 3 } };
sheet.sort(table, { col: 1 }, { hasHeader: true })              // by column B, A to Z
sheet.sort(table, [{ col: 2, direction: 'descending' }, { col: 0 }]) // C high to low, then A
sheet.sortSelection('descending')  // what Alt+Shift+Down does: the selection, or the table around the active cell

// Column widths (undoable; px, clamped to 20–2000)
sheet.setColumnWidth(0, 180)          // column A
sheet.setColumnWidths({ 1: 60, 2: null }) // B to 60px, C back to the default (--ls-cell-width)
sheet.getColumnWidth(1)               // 60
sheet.getColumnWidths()               // { 0: 180, 1: 60 }: custom widths only, to save and restore
sheet.autoFitColumns([0, 1])          // fit to the widest value, as a border double-click does

// Row heights (undoable; px, clamped to 12–2000), see Row heights
sheet.setRowHeight(0, 40)             // row 1; null: as tall as its content needs again
sheet.setRowHeights({ 1: 60, 2: null })
sheet.getRowHeight(1)                 // 60; 0 for a hidden row
sheet.getRowHeights()                 // { 0: 40, 1: 60 }: those set by hand, to save and restore
sheet.fitRowsToContent(1, 3)          // rows 2–4 as tall as their content again; no argument: every row
sheet.setDefaultSizes({ rowHeight: 32, colWidth: 120 }) // of rows and columns without their own size; null: as styled
sheet.getDefaultSizes()               // { rowHeight: 32, colWidth: 120 }
sheet.openSizeDialog('row')           // the dialog for the selected rows' height; 'col': the columns' width

// Hidden rows and columns (undoable), see Hidden rows and columns
sheet.hideRows(4, 2)                  // hide rows 5–6; false when no row would be left to see
sheet.unhideRows(4, 2)                // no argument: all of them
sheet.hideColumns(3)
sheet.unhideColumns()
sheet.isRowHidden(4)                  // by hand or by a filter
sheet.isColumnHidden(3)
sheet.hideSelectedRows()              // as the user: also hideSelectedColumns(), unhideSelectedRows(), unhideSelectedColumns()

// Frozen panes (a view setting: not undoable)
sheet.freezePanes(1, 1)   // freeze row 1 and column A
sheet.freezePanes(1)      // freeze row 1 only
sheet.freezePanes()       // freeze the rows above and columns left of the active cell (at A1: unfreeze)
sheet.unfreezePanes()

// Filters (undoable; work in read-only mode)
const people = { start: { row: 0, col: 0 }, end: { row: 60, col: 3 } }; // row 1 holds the headers
sheet.setFilter(people)                                     // filter buttons, nothing hidden yet
sheet.setFilter(people, [{ col: 1, values: ['Sales', 'Support'] }]) // keep rows whose B shows Sales or Support
sheet.setColumnFilter(2, ['Oslo', ''])                      // and whose C is Oslo or blank
sheet.setColumnFilter(2, null)                              // clear column C's criteria
sheet.reapplyFilter()                                       // re-filter after edits
sheet.getFilter()        // { range, columns: [{ col, values }], hiddenRows: [...], table? } or null
sheet.getFilters()       // all of them: the one on a plain range, then those of tables
sheet.setColumnFilter(2, ['Oslo'], { table: 'Sales' }) // which one, when there are several; { table: null } is the one on a plain range
sheet.removeFilter()
sheet.toggleFilter()     // what Ctrl+Shift+L does: remove the filter, or add one to the table around the active cell
sheet.openFilterMenu(1)  // open column B's filter menu (Alt+Down on its header)

// Conditional formatting (undoable; rules are kept in priority order, first wins)
const scores = { start: { row: 1, col: 3 }, end: { row: 60, col: 3 } };
const id = sheet.addConditionalFormat({                    // returns the rule's id
  range: scores,
  condition: { type: 'aboveAverage' },
  format: { backgroundColor: '#c6efce', textColor: '#006100' },
})
sheet.addConditionalFormat({ range: scores, condition: { type: 'dataBar' } })
sheet.updateConditionalFormat(id, { stopIfTrue: true, label: 'strong' })
sheet.moveConditionalFormat(id, 0)                         // to the top priority
sheet.removeConditionalFormat(id)
sheet.getConditionalFormats()                              // all rules, to save
sheet.setConditionalFormats(savedRules)                    // replace all rules
sheet.clearConditionalFormats(scores)                      // clear a range; no argument clears everything
sheet.getConditionalFormatResult('4:3')  // { format, labels: ['above average'], ruleIds, dataBar?, icon?, scale? } or null
sheet.applyConditionalFormatPreset('top10')                // a one-step rule on the selection, as the user
sheet.clearSelectionConditionalFormats()                   // clear the selection's rules, as the user
sheet.openConditionalFormatManager()                       // the rule manager dialog (Alt+Shift+C)

// Sheets (not undoable)
sheet.sheets                                  // ['Sheet1']
sheet.addSheet()                              // 'Sheet2': the next free name is the default
sheet.addSheet('Orders', { data: orders, rows: 200, cols: 8, index: 0, activate: true }) // every option is optional
sheet.addSheet('Costs', { id: savedId })      // keep the id a saved workbook gave the sheet
sheet.getSheetId('Orders')                    // its id: a random UUID unless given; kept through renames and moves
sheet.getSheetInfo()                          // [{ id, name }] for every sheet, in tab order
sheet.activeSheet                             // 'Orders'
sheet.activateSheet('Sheet1')                 // or: sheet.activeSheet = 'Sheet1'
sheet.renameSheet('Sheet1', 'Summary')        // formulas that refer to it are rewritten
sheet.moveSheet('Summary', 0)                 // make it the first tab
sheet.getSheetData('Orders')                  // like getData(), for any sheet
sheet.setSheetData('Orders', data)            // like setData(), for any sheet
sheet.replaceSheetData(sheetId, data, size?)  // by id: a local sheet's rows (see Collaboration); size { rows?, cols? }; emits nothing; TypeError for a shared sheet
sheet.setSheetMeta('Orders', { query: 'open' }) // a sheet's host data, by name or id (null removes it)
sheet.setSheetLocal('Orders', true)           // mark a sheet local (or shared again) by name or id; not undoable
sheet.getCellValue(sheetId, '0:0')            // full-precision committed CellValue on any sheet (by id or name, key or A1 ref)
sheet.resolveName('FilterDate')               // { sheetId, sheet, start, end } | null for a defined name or cell reference
sheet.getViewport()                           // { sheetId, sheet, startRow, endRow, startCol, endCol } visible range
sheet.removeSheet('Sheet2')

// Co-editing (see Collaboration (operations))
sheet.clientId                                // this grid's id in the transactions it emits
sheet.applyRemote(transaction, { author: 'Ana' }) // apply another grid's `operation`: no undo, no focus change
sheet.onOperation((detail) => send(detail.transaction)) // listen to `operation`; returns the unsubscribe
sheet.confirmTransaction(id)                  // the server took it: a proposal (collaborative mode) is made now
sheet.rejectTransaction(id, { reason: 'stale' }) // 'stale' proposes again; 'denied' / 'gave-up' drop it or roll back
sheet.pendingProposal                         // the id of the proposal waiting, or null
sheet.announceCollaboration('dropped', 3)     // say that 3 cell changes were dropped on a reload (CollabSession does)
sheet.collaborators = [{ id: 'u1', name: 'Ana', sheet: sheetId, activeCell: '2:1' }] // see Presence
sheet.goToCollaborator('u1')                  // show Ana's sheet and make her cell the active one

// Sheet protection (not undoable; programmatic calls are not restricted)
sheet.setCellsUnlocked({ start: { row: 1, col: 2 }, end: { row: 9, col: 2 } }, true) // C2:C10 stay editable
sheet.setSheetProtection('Sheet1', {})                // every other cell is locked
sheet.setSheetProtection('Rates', { allowFilter: false }) // no filtering either
sheet.setSheetProtection('Review', { allowComments: true }) // users can comment
sheet.getSheetProtection('Sheet1')                    // {} (null when not protected)
sheet.setSheetProtection('Sheet1', null)              // unprotect
sheet.structureProtected = true                       // no adding, renaming, moving or deleting sheets, no name changes
sheet.isCommandAllowed('insertRowAbove')              // false on a protected sheet: what a toolbar would disable

// Defined names (workbook-wide; not undoable)
sheet.defineName('tax', '=0.19')                                  // a constant: =B2*(1+tax)
sheet.defineName('sales', '=Orders!C2:C60')                       // a range: =SUM(sales)
sheet.defineName('withTax', '=LAMBDA(amount, amount * (1 + tax))') // a function: =withTax(B5)
sheet.defineName('prices', '=B2:B60', 'Orders')                   // third argument: the sheet B2:B60 is on
sheet.getNames()                              // [{ name, refersTo, sheet }], to save
sheet.setNames(savedNames)                    // replace all names
sheet.removeName('tax')                       // true if it existed; formulas that use it show #NAME?
sheet.goTo('sales')                           // select the cells of a name or reference, on their sheet: 'B5', 'A1:C3', 'Orders!A2'
sheet.focusNameBox()                          // move the focus to the Name Box (Ctrl+G)
sheet.openNameManager()                       // the name manager dialog (Ctrl+F3)
sheet.closeNameManager()

// Tables (see Tables; each call is one undo step)
const id = sheet.addTable({ start: { row: 0, col: 0 }, end: { row: 9, col: 3 } }, { name: 'Sales' }) // no range: the selection
sheet.getTables()                             // [{ id, name, range, totalsRow, style, columns }]; getTables('Orders') for another sheet
sheet.updateTable(id, { totalsRow: true, totals: { Amount: 'sum' }, style: { name: 'green', bandedRows: false } })
sheet.updateTable(id, { name: 'Orders' })     // formulas that use it are rewritten
sheet.removeTable(id)                         // back to plain cells ("Convert to range"); formulas get plain references
sheet.addTableRow()                           // as the user: a row at the end of the table the active cell is in
sheet.openTableDialog()                       // create a table from the selection, or change the one the active cell is in

// Pivot tables (see Pivot tables)
const model = { source: 'Sales', rows: [{ field: 'Region' }], values: [{ field: 'Amount', summary: 'sum' }] }
sheet.insertPivotTable(model)                 // on a new sheet; returns { sheet, cell }
sheet.insertPivotTable(model, { cell: { row: 0, col: 5 }, name: 'ByRegion' })
sheet.getPivotTables()                        // [{ sheet, cell, formula, model, options }]
sheet.getPivotTable({ row: 2, col: 5 })       // the one around a cell, also when its formula was typed; or null
sheet.updatePivotTable({ row: 0, col: 5 }, { ...model, columns: [{ field: 'Quarter' }] })
sheet.openPivotDialog()
sheet.showPivotDetails()                      // as the user: the rows behind the active cell's number, on a new sheet

// Charts and sparklines (see Charts)
const chart = sheet.addChart({ type: 'line', source: 'Sales', title: 'Sales' }) // no options: columns of the data around the active cell
sheet.getCharts()                             // [{ id, type, source, title, anchor, … }]
sheet.updateChart(chart, { type: 'bar', stacking: 'stacked', cell: { row: 2, col: 6 }, width: 480 })
sheet.removeChart(chart)
sheet.openChartDialog(chart)                  // no id: a new chart
sheet.focusChart(chart)                       // the keyboard focus to a chart (Alt+Shift+J goes to the next one)
const trend = { start: { row: 1, col: 7 }, end: { row: 9, col: 7 } }
sheet.addSparklines({ range: trend, source: 'B2:G2', type: 'line' }) // one per cell; the source moves along as in a filled formula
sheet.getSparklines()
sheet.removeSparklines(trend)                 // no argument: the selection
sheet.openSparklineDialog()
sheet.openInsertMenu()                        // the menu of all that can be inserted (Alt+Shift+N)

// Merged cells (see Merged cells; undoable)
sheet.mergeCells({ start: { row: 0, col: 0 }, end: { row: 0, col: 3 } }, 'center') // keeps the first value, clears the others
sheet.mergeCells(range, 'across')             // the cells of each row; mergeCells(range, 'cells', 'Orders') on another sheet
sheet.unmergeCells(range)                     // true when something was merged there
sheet.getMergedRanges()                       // their ranges, row by row; getMergedRanges('Orders') for another sheet
sheet.mergeAt({ row: 0, col: 2 })             // { range, anchor, display, rows, cols }, or null for a cell that isn't merged
await sheet.mergeSelection('center')          // as the user, asking before values are cleared; also 'cells' (default), 'across'
sheet.unmergeSelection()

// Slicers (see Slicers)
const slicer = sheet.addSlicer({ table: 'Sales', field: 'Region' }) // or pivot: 'ByRegion'; returns its id
sheet.getSlicers()
sheet.updateSlicer(slicer, { title: 'Where', columns: 2, sort: 'descending', cell: { row: 1, col: 6 } })
sheet.setSlicerSelection(slicer, ['North', 'South']) // the values to keep, as shown ('' for blanks); null for all
sheet.getSlicerSelection(slicer)              // the same, or null when all are kept
sheet.removeSlicer(slicer)                    // what it filters stays filtered
sheet.openSlicerDialog()                      // new slicers; with an id: the settings of one
sheet.focusSlicer(slicer)

// Data validation (see Data validation; undoable)
const rule = sheet.addValidation({ ranges: [{ start: { row: 1, col: 2 }, end: { row: 60, col: 2 } }], type: 'list', values: ['Open', 'Done'] })
sheet.updateValidation(rule, { values: ['Open', 'Waiting', 'Done'] })
sheet.removeValidation(rule)
sheet.clearValidation(range)                  // take rules away from cells
sheet.getValidations()                        // the rules of a sheet
sheet.getInvalidCells()                       // [{ cell, rule, message }], rule: its id
sheet.goToInvalidCell()                       // as the user: select the next one
sheet.openValidationDialog()

// Comments (see Comments; undoable)
const comment = sheet.addComment({ row: 3, col: 1 }, 'Is this net or gross?') // on a cell with a thread: a reply
sheet.replyToComment(comment, 'Net.', { author: { id: 'u2', name: 'Bo' } })
sheet.updateComment(comment, 'Net or gross?')
sheet.resolveComment(comment)                 // resolveComment(id, false) opens it again
sheet.removeComment(comment)                  // the first of a thread takes its replies along
sheet.getComments()                           // SheetComment[]; commentThreads(list) puts them into threads
sheet.openComments()                          // the card of the active cell (Shift+F2)
sheet.openAllComments()                       // the list of all comments

// What-if analysis (see What-if analysis)
await sheet.goalSeek({ cell: { row: 3, col: 1 }, value: 1500, changing: { row: 2, col: 1 }, apply: true })
sheet.insertDataTable(range, { row: { row: 0, col: 1 }, col: { row: 1, col: 1 } })
sheet.addScenario({ name: 'Best case', cells: [{ cell: { row: 0, col: 1 }, value: '0.03' }] }) // returns its id
sheet.showScenario(id)                        // write its values into the cells
sheet.updateScenario(id, { comment: 'If rates fall' })
sheet.removeScenario(id)
sheet.getScenarios()
sheet.openGoalSeek()                          // also openDataTableDialog(), openScenarioManager()
sheet.openDataMenu()                          // the menu of all this and of validation (Alt+Shift+D)

// Lists and arrays in cells
const owners = { start: { row: 1, col: 1 }, end: { row: 9, col: 1 } };
sheet.convertToList(owners)                   // "Ann, Bob" becomes a list of two values; returns the number of cells converted (undoable)
sheet.convertListToText(owners)               // and back
sheet.convertToList()                         // no argument: the selection
sheet.getCellValues('1:1')                    // { rows: 2, cols: 1, values: ['Ann', 'Bob'] }, or null for a cell with a single value
sheet.showCellValues('1:1')                   // open the popup with the cell's values (Alt+Down or Alt+Shift+V); no argument: the active cell
sheet.closeCellValues()

// Find
sheet.findCells('total')                      // ['5:0', ...] in reading order
sheet.findCells('SUM', { formulas: true, matchCase: true })
sheet.openFind()                              // open the find bar (Ctrl/Cmd+F)
sheet.closeFind()

// Paste (reads the system clipboard; undoable)
sheet.paste()                                 // what Ctrl+V does
sheet.paste({ mode: 'values' })               // values only, no formulas or formats (Ctrl+Shift+V)
sheet.paste({ mode: 'formats' })              // formats only; also 'validation' and 'comments'
sheet.paste({ transpose: true })              // rows become columns
sheet.openPasteSpecial()                      // the Paste Special dialog (Ctrl+Alt+V)
```

`fromCSV` drops fields outside `rows` × `cols` by default. With `{ strict: true }`, it checks every row before writing and throws `CSVOverflowError` (a `RangeError` exported by the package) on overflow. `requiredRows` and `requiredCols` include the starting offset. `droppedFields` counts actual fields outside the grid, including empty fields. A negative or non-integer start always throws `RangeError`.

Use `{ literal: true }` independently to preserve text such as `00123`, `TRUE` and `=2+2`. As with `literalCell`, ambiguous text is stored as a quoted text formula and error codes such as `#N/A` still read as errors. Empty fields clear cells. Literal imports throw `RangeError` before writing if a stored field would exceed the default workbook limits (8,192 characters for an encoded formula or 32,767 for plain text). Both options also work with TSV.

Inserting or deleting rows/columns moves cells with their formats and read-only flags, and rewrites formula references the way Excel does: references after the change move, ranges that span an insertion grow, ranges that lose rows/columns shrink, and references to deleted cells become `#REF!`. Absolute (`$A$1`) references move too. Out-of-range arguments throw a `RangeError`, and at least one row and column must remain.

Sorting reorders the rows of a range; cells outside it don't move. Ascending order is numbers (smallest first), text (A to Z, ignoring case), `FALSE`, `TRUE`, then errors; descending reverses that, and blank cells go last either way. The sort is stable, and later keys break ties. Cells move with their formats and read-only flags. Formulas in moved cells shift their relative references by the rows they moved, as if copied (`=B2*C2` moved to row 5 becomes `=B5*C5`); references from outside the range, such as `=SUM(A2:A10)`, are left alone, as in Excel. `sort()` throws a `RangeError` for a range outside the grid or a key column outside the range, and returns whether anything moved. It moves nothing and returns `false` over [merged cells](#merged-cells) that aren't the same in every row.

`sortSelection()` sorts the selection, trimmed to its last filled row and column, by the active cell's column. When a single cell is selected, or a single column of a wider table (which would split its records apart), it sorts the block of data around the active cell instead, like Excel's current region. It keeps the first row in place when it looks like a header: all text, above columns with numbers or other non-text values, or bold above a row that isn't. It refuses to move read-only cells, fires `before-sort`, and announces the result.

Column widths are presentation, not data: they can be changed in read-only mode, `setData()` keeps them, and they aren't part of `getData()` (they are part of `getWorkbook()`). Save them with `getColumnWidths()` (for example on `column-resize`) and restore them with `setColumnWidths()`. Widths move with their columns when columns are inserted or deleted, and `column-resize` reports the columns whose width changed, so saving on `column-resize` keeps the layout in step. Auto-fit measures the displayed values of every row, including rows that aren't rendered; an empty column goes back to the default width.

### Typed input

As in Excel, what the user types (in a cell, the formula bar or with Ctrl+Enter) is stored as a number when it is clearly one with a format:

| Typed | Stored | Format |
|-------|--------|--------|
| `15%`, `-2.5%` | `0.15`, `-0.025` | percent, with the decimals typed |
| `$1,200`, `-€3.50`, `£-3` (also `¥`) | `1200`, `-3.5`, `-3` | currency with that symbol, 0 or 2 decimals |
| `1,234,567.8` | `1234567.8` | number with thousands separators |
| `2026-01-05`, `2026/1/5` | the date serial | date, `YYYY-MM-DD` |
| `14:30`, `9:05:30` | the fraction of a day | date, `HH:mm` / `HH:mm:ss` |
| `2026-01-05 14:30` | serial plus time | date, `YYYY-MM-DD HH:mm` |

Text with a [line break](#line-breaks-in-cells) in it is never read as a number or a date.

Only year-first dates are recognised, since `1/5/2026` could be January or May. A plain number typed into a percent cell is a percentage, as with Excel's automatic percent entry: `13` and `0.13` both give 13% (numbers of 1 or more are divided by 100). A cell that already has a number format of the same type keeps it, so a custom `DD/MM/YYYY` pattern survives typing a new date. Percent and date cells are edited as they are displayed (`15%`, `2026-01-05`), and the formula bar shows them that way too. `validateCell`, `before-change` and `cell-change` see the stored number. Pastes, fills and API calls are not converted. Set `raw-input` to store everything as typed; `parseInput(text)` is exported if you want the same rules elsewhere.

### Localisation

```html
<y11n-spreadsheet locale="tr-TR" calc-locale="tr-TR"></y11n-spreadsheet>
```

`locale` is the reader's: with `tr-TR` cells show `1.234,56`, `%15`, `30.11.2026` and `₺1.200`; typing reads them the same way (see the table below); formulas are written `=SUM(A1;B1*1,5)` and `{1\2;3\4}`, with function names, `TRUE`/`FALSE` and error codes in English; lists are separated by `; `; Ctrl+; inserts `30.11.2026`, and Ctrl+Shift+3 / Ctrl+Shift+4 give the locale's date pattern and currency. The grid's own text, its announcements, the dialogs and the toolbar are in Turkish, and `lang` is set so screen readers pronounce it.

**What is stored never changes with the reader.** `rawValue`, `displayValue`, `getData()`, `getWorkbook()`, CSV, filter criteria, conditional-format rules, defined names and every event detail stay canonical (en-US: `1234.5`, `=SUM(A1,1.5)`), so readers in different locales and a server share one workbook. Localised text exists only at the edges:

- Shown: cells, the formula bar, the status bar, announcements, the filter menu's labels, the values popup, Find, column auto-fit, and `getShownText(cellId)`.
- Typed: the inline editor, the formula bar, the name manager's *Refers to*, the conditional-format dialog. Committing the text an edit started from, unchanged, keeps the stored value as it was. A `,` where Turkish formulas need `;` (`=IF(A1>0,1,2)`, pasted from an English source) keeps the editor open with "Bağımsız değişkenleri ; ile ayırın" instead of being stored as something else. Typed `1.5` is text in tr (stored `="1.5"`). With `raw-input`, formulas and plain numbers are still read in the locale; only percentages, currency and dates are not recognised.
- Clipboard: copies carry the shown text (so Turkish Excel reads the numbers) with the canonical value in `data-raw` where they differ; text pasted from outside is read in the locale (Excel's `x:num` is used when present).
- User sorts and the filter menu order text with the reader's collator; conditional formats compare text the same way for everyone.

`calcLocale` is different: it is the **workbook's** calculation locale, stored in `getWorkbook()` (`calcLocale`, omitted for `en-US`) and honoured by `HeadlessWorkbook`, never taken from the reader. Text inside formulas is data and is not translated at the edit boundary, yet it holds numbers and dates; with `calcLocale: 'tr-TR'` the engine reads and writes them the Turkish way, as Turkish Excel does, identically for every reader and the server: `VALUE("1,5")` and `COUNTIF(A:A;">1,5")` see 1.5, `="Toplam: "&1,5` is `Toplam: 1,5`, `TEXT(A1;"#.##0,00")` and `TEXT(A1;"gg.aa.yyyy")` use Turkish format codes, `DATEVALUE("30 Kasım 2026")` works, `UPPER("istanbul")` is `İSTANBUL`, `"IŞIK"="ışık"`, and SORT orders text with a Turkish collator (details under [Localisation primitives](#localisation-primitives)). With the default `en-US` nothing changes.

`strings` replaces messages over the locale's table, by part: `sheet.strings = { grid: { … }, toolbar: { … } }`. `enStrings` and `trStrings` are exported (both typed `SpreadsheetStrings`) to start from. A message is text with `{name}` placeholders, or plural forms `{ one, other }` chosen with `Intl.PluralRules`. `<y11n-toolbar>` follows its target grid's `locale` and `strings` (re-read on the grid's `locale-change` event) unless it has its own. A locale added with `defineLocale()` gets English messages unless `strings` gives others.

### Localisation primitives

The grid stores and computes everything in one canonical form (en-US: `1234.5`, `=SUM(A1,1.5)`, `{1,2;3,4}`), whoever types it. These functions convert at the edges, for readers who write numbers, dates and formulas another way; the grid uses them for its `locale`.

```ts
import { resolveLocale, formatNumber, formatGeneral, parseLocalInput, canonicalLiteral, localizeFormula, canonicalizeFormula } from 'y11n-spreadsheet';

const tr = resolveLocale('tr-TR');   // also 'tr'; an unknown tag gives en-US
formatNumber(1234.5, { type: 'currency', currencySymbol: '₺' }, tr)   // '₺1.234,50'
formatNumber(1234.5, { type: 'currency', currencySymbol: 'TL' }, tr)  // '1.234,50 TL' (no-break space)
formatNumber(0.15, { type: 'percent', decimals: 0 }, tr)              // '%15'
formatGeneral(1234.5, tr)                                             // '1234,5'

parseLocalInput('1.234,56', tr)   // { value: '1234.56', numberFormat: { type: 'number', decimals: 2, thousandsSep: true } }
parseLocalInput('30.11.2026', tr) // the date serial, with datePattern 'DD.MM.YYYY'
parseLocalInput('1.5', tr)        // { value: '="1.5"' }: text in tr, so it is stored as text
canonicalLiteral('1.234,5', tr)   // '1234.5', for values pasted from outside

localizeFormula('=SUM(A1,1.5)', tr)        // '=SUM(A1;1,5)'
localizeFormula('={1,2;3,4}', tr)          // '={1\2;3\4}'
canonicalizeFormula('=IF(A1>0,1,2)', tr)   // problems: a comma that cannot be a decimal separator
```

| | en-US | tr-TR |
|---|---|---|
| Numbers | `1,234.5` | `1.234,5` |
| Percent | `15%` | `%15` (typed `15%` and `% 15` too) |
| Currency | `$1,200` | `₺1.200`, `1.200 TL` |
| Typed dates | `2026-11-30` | `30.11.2026`, `30/11/26`, and year-first |
| Formulas | `=SUM(A1,1.5)`, `{1,2;3,4}` | `=SUM(A1;1,5)`, `{1\2;3\4}` |

- `parseLocalInput(text, locale)` returns the canonical raw value and the number format the text implies, or null when the text can be stored as typed; for en-US it returns exactly what `parseInput` does. Formulas are left to `canonicalizeFormula`, which never throws and reports what it could not convert in `problems`. Function names, `TRUE`/`FALSE` and error codes stay English.
- `seriesFor(cells, locale)` continues the locale's day and month names too (`Pazartesi` → `Salı`, `SALI` matches), before the English ones.
- `compareSortValues(a, b, direction, textOrder)` takes an `Intl.Collator` (or any `{ compare }`). Conditional formats compare text with `FOLDED_TEXT_ORDER`, the same in every browser, so co-editors see the same highlights.
- `defineLocale(tag, definition)` adds a locale (`LocaleDefinition`: separators, percent and currency placement, date order and names, formula syntax, list separator). It refuses a formula syntax that could not be read back, such as a decimal separator that is also the argument separator. The tr array separators (`\` between columns, `;` between rows) are still to be confirmed on Turkish Excel.

**Calculation locale.** Text inside formulas is data, so it cannot be converted at the edges: `VALUE("1,5")`, `="Toplam: "&A1` and `COUNTIF(A:A, ">1,5")` mean what the workbook's calculation locale says. It is workbook data (`calcLocale` in the workbook JSON, left out for en-US), the same for every viewer and the server, never the viewer's locale: `new FormulaEngine({ calcLocale: 'tr-TR' })`, `engine.setCalcLocale(tag)` (then `recalculate()`), `engine.calcLocale`. In tr-TR:

- text reads as Turkish numbers in arithmetic, functions and criteria (`"1,5"*2` is 3, `"1.234,5"` is 1234.5; `"1.5"` is text, as when typed); as in Excel in every locale, aggregates read only arguments given directly that way (`SUM("1,5")` is 1.5), never text in a range or reference (`SUM(A1:A3)` skips a cell holding the text `1,5`), and VALUE also takes `%15`, `₺1.200` and `1.200 TL`; NUMBERVALUE keeps its explicit separators
- numbers become Turkish text in `&` and text functions (`"Toplam: "&1.5` is `Toplam: 1,5`); TEXT takes Turkish format codes, for numbers (`TEXT(1234.5, "#.##0,00")` is `1.234,50`) and for dates and times (`gg.aa.yyyy`, `ss:dd`; see below); FIXED and DOLLAR write `1.234,50` and `₺1.234,50`
- DATEVALUE and date text read `30.11.2026`, `30/11/26` and `30 Kasım 2026` instead of US dates
- UPPER, LOWER and PROPER use Turkish casing (`UPPER("istanbul")` is `İSTANBUL`), and SORT and SORTBY the Turkish alphabet (`ç` after `c`, `ı` before `i`)
- text compares with Turkish case folding in `=`, lookups, criteria and wildcards (`"IŞIK"="ışık"` is TRUE; `I` is the capital of `ı`, `İ` of `i`); sheet and defined names fold the same in every workbook
- ARRAYTOTEXT and arrays joined with `&` separate values with `; `, and ARRAYTOTEXT's strict form uses `{1\2;3\4}`

**Number format codes** are stored in their en-US form and shown and typed as the reader's Excel writes them: `dd.mm.yyyy hh:mm;[Red]#,##0.00` is `gg.aa.yyyy ss:dd;[Kırmızı]#.##0,00` in tr-TR, where `g`, `a`, `y` are day, month and year, `s`, `d`, `n` hour, minute and second, and `Genel` is `General`. The Format cells dialog does this for its reader, and TEXT for a workbook whose `calcLocale` is tr-TR: there `TEXT(A1;"dd.mm.yyyy")` no longer means a date, as in Turkish Excel. `localizeFormatCode(code, locale)` and `canonicalizeFormatCode(text, locale)` convert codes, `LocaleDefinition.formatCode` holds the letters and words of a locale, and `date.dayPeriods` what `AM/PM` shows (`ÖÖ` / `ÖS`; asked from `Intl` when a locale leaves it out).

Stored values, display values and the formulas themselves stay canonical; only text that formulas build or read changes.

### Status bar

The bar under the grid shows the Average, Count and Sum of the selection when two or more of its cells are filled. Count counts non-empty cells; Sum and Average cover the number cells, formula results included, and use the number format of the first one. Rows hidden by a filter are left out. The bar isn't a live region, so it doesn't interrupt screen reader users as the selection moves: Alt+Shift+S announces the same figures. Hide it with `hide-status-bar`, or style it with `::part(status-bar)`, `--ls-status-bg` and `--ls-status-color`.

### Paste Special

Cut a formula and paste it once on the same sheet with Ctrl+V or `paste()` to keep its references. Moving `=A1` from B1 to B2 leaves it as `=A1`. Copying it instead gives `=A2`. Formulas elsewhere that refer to B1 still refer to B1. Undo once to remove the paste and again to restore the cut cells.

Only formulas that Cut cleared count as moved. Locked cells and cells the host kept through `before-change` paste as copies. A successful paste (including Paste Special), Escape, a data edit or switching sheets ends the move. Later pastes shift references as copies do. The grid discards its saved formulas when it detects a clipboard replacement. With text-only clipboard access, identical text is indistinguishable.

Comments and [merged cells](#merged-cells) move with a cut under the same conditions, also to another sheet; otherwise the paste is a copy and they stay where they were as well. A locked cell keeps its comments and [validation rule](#data-validation) when cells are pasted over it.

**What the page can keep out of a paste.** What comes along with the cells has its own cancelable event, fired once for the whole paste before anything is written: `before-validation-change`, `before-comment-change` and `before-merge-change`, each with `action: 'paste'` and only when something of the kind would change. Canceling one leaves that part out, which is announced, and the rest is pasted. `before-change` follows with the values; canceling it cancels all of the paste.

Ctrl+Shift+V pastes values: formulas copied in this grid paste as the values they had when copied, and the target cells keep their formats. Ctrl+Alt+V opens the Paste Special dialog, a modal dialog with All / Values / Formats / Validation / Comments radio buttons and a Transpose checkbox (arrow keys pick the mode, Space toggles Transpose, Enter pastes, Escape closes). Formats pastes only the copied cells' formats; the targets keep their values. Validation pastes only their [rules](#data-validation), and Comments copies of their [comments](#comments); both need cells copied in this grid. Transpose turns copied rows into columns; formulas shift their relative references by how far each cell moved. All of this is also available through `paste(options)`.

Formats travel as HTML too. A copy carries fonts, colors, alignment, indents, borders, [merged cells](#merged-cells) and the number format code (`mso-number-format`), and a paste from Excel or Google Sheets reads the same from their HTML, class rules of Excel's style sheet included. Colors a page gives as `oklch()`, `oklab()`, `lch()`, `lab()` or `color(srgb …)` become the nearest `#rrggbb`; others that a cell can't store, such as `var()` or `color-mix()`, are left out. What a page's HTML can't say (validation, comments, tables) is only pasted within this component.

### Cell menu

A right click on a cell, Shift+F10 or the Menu key opens a menu of what can be done with it: Cut, Copy, Paste and Paste special; the commands of the table, pivot table or data table it is in; inserting and deleting rows and columns; merging and unmerging cells; its comment; Data validation and, when the sheet has some, Next invalid cell; Format cells; and Describe cell, which reads the cell with its headings, its format in words, its input rule and whether it is locked (Alt+Shift+H pressed twice does the same). With whole rows or columns selected it starts with their height or width, Fit to content, Hide and Unhide.

Entries that can't be used now stay in the menu, disabled, with the reason under them, and the arrow keys reach them. A right click outside the selection moves it to that cell first. Shift with a right click opens the browser's own menu, and so does the grid when a listener of the `contextmenu` event called `preventDefault()` before it. `cell-menu="objects"` opens the menu only on cells of tables, pivot tables and data tables, as releases before 2.4 did.

### Frozen panes

`<y11n-spreadsheet frozen-rows="1" frozen-cols="1">` keeps the first row and column in view while the rest scrolls. Frozen cells stay in the grid in their usual order, so screen readers report the same row and column numbers as without freezing. At least one row and one column always scroll. Freezing is a view setting: it isn't undoable and survives `setData()`. It follows the content like Excel: inserting rows or columns inside the frozen area grows it, and deleting frozen rows or columns shrinks it (and undo restores it).

`freeze-change` (`{ rows, cols, source }`) fires when the frozen area changes through `freezePanes()`, `unfreezePanes()`, Alt+Shift+F or an insert/delete, not when you set the properties yourself. Frozen cells need an opaque background: set `--ls-cell-bg` to your grid's background color if it isn't white. Keep the frozen area smaller than the visible grid: cells below or right of a frozen area that fills the view can't be scrolled into sight (Alt+Shift+F refuses to freeze that much; the API and attributes don't check).

### Row heights

A row is as tall as its cells need: text that wraps (`format.wrap`), with the [line breaks](#line-breaks-in-cells) in it, and large fonts make it taller than the default. Of [merged cells](#merged-cells) only those within one row count. This fitting is measured in each reader's browser, with their fonts and text spacing, and is never stored or sent to co-editors, so two readers can see a row at slightly different heights. Rows are measured when they are first drawn and count as the default until then, which can move the scroll bar a little in a long sheet of wrapped text. `auto-fit-rows="false"` turns it off.

A height can also be set by hand, and then holds whatever the row contains. Users drag the lower border of a row header (Escape cancels), or select whole rows and choose Row height… in the [cell menu](#cell-menu), which takes a number of pixels; a double-click on the border or Fit to content goes back to fitting. From code: `setRowHeight()`, `setRowHeights()` and `fitRowsToContent()`. Heights are stored in the workbook, sent to co-editors and undoable. A user sets at most 10,000 rows in one step, except for the whole sheet at once.

`setDefaultSizes({ rowHeight, colWidth })` gives the rows and columns of a sheet without a size of their own another default than `--ls-cell-height` and `--ls-cell-width`; with all cells selected, the size dialogs do the same.

`row-resize` (`{ rows: [{ row, height }], defaultHeight?, source }`, a height of `null` for a row that fits its content again) fires after every change, `column-resize` with `defaultWidth` for a default column width. A user's change fires the cancelable `before-row-resize` first. In a read-only grid and on a protected sheet users can't change heights.

### Hidden rows and columns

Rows and columns can be hidden by hand, beside those a [filter](#filters) hides. Users select whole ones and choose Hide in the cell menu, or press Ctrl+9 for the rows of the selection; Ctrl+Shift+9 or Unhide shows those within or next to the selection. No key hides columns, since Ctrl+0 resets the zoom of the browser. A double line in the headers marks a gap; it is a button that shows what is hidden there. One row and one column always stay visible.

They differ from rows a filter hides in what happens to them. The keyboard steps over both, but copying, filling, clearing and formatting a range include its cells that were hidden by hand, as in Excel, and the announcement says how many ("Cleared 12 cells, 4 of them hidden"). `SUBTOTAL` with the codes 101 to 111 leaves them out, and with 1 to 11 counts them.

**Accessibility.** Headers beside a gap say so ("rows 5 to 8 hidden above"), and moving across one announces it. `aria-rowindex` and `aria-colindex` keep the real numbers.

Hiding is stored in the workbook, shared with co-editors and undoable. `visibility-change` (`{ axis, hidden, source }`, with `hidden` all ranges of that axis as `[from, to]` pairs) fires after every change, and the cancelable `before-visibility-change` before a user's.

### Merged cells

Merged cells are shown as one cell, which has the value, the format, the comment, the validation rule and the lock of the top left one. Users merge the selection from the toolbar's Merge cells menu or the cell menu: Merge & center, Merge cells, or Merge across for the cells of each row. The first value (row by row) is kept; when that clears others, a dialog says how many and asks. `mergeCells()` from code does the same without asking. A merge takes the place of those it touches, and is one undo step.

To the keyboard and the pointer a merged cell is one cell. Leaving it with an arrow key goes on in the row or column it was entered from. A selection grows until it cuts no merged cell; whole rows and columns are the exception, as in Excel, so a merged title doesn't tie its columns together. Picking one while typing a formula gives the reference of its top left cell.

- **Paste and fill.** Copied cells bring their merges, which take the place of those in the target; cut moves them, and a fill repeats them. A paste that would write into a part of a merged cell is refused with a message. A table pasted from a page, Excel or Google Sheets arrives with its merged cells (`rowspan`, `colspan`). Where a locked cell would end up under them, or a protected sheet is pasted into, the values are pasted without the merge, and the announcement says so.
- **Sorting.** Merges stay where they are, so a range is sorted only when the cells of all its rows are merged alike. Otherwise the user is told which cells are in the way, and `sort()` returns `false`.
- **Tables** can't have merged cells, and merged cells can't become a table: `mergeCells()` and `addTable()` throw a `RangeError`. A formula whose results would spill over merged cells shows `#SPILL!`.
- **Sizes.** Merged cells don't count when a column is fitted to its content, and count for the height of a row only when they lie within it.

**Hidden values.** A cell under a merge can still get a value from code, a co-editor or a loaded workbook. It is kept and formulas read it, but nobody sees it, so the merged cell has a mark in its lower left corner (`--ls-hidden-values-mark`) and its announcement says "hides 1 value". The cell menu then offers Unmerge to show. Deleting the content of a merged cell clears its own value, not those under it.

**Two people at once.** When co-editors merge cells that overlap, both merges are stored and one of them is in effect, the same one for everybody. The other counts again when that one is unmerged. `getMergedRanges()` has those in effect; `effectiveMerges()` is the function that decides, for code that reads a workbook's `merges` itself.

**Accessibility.** The cell has `aria-colspan` and `aria-rowspan`, and its announcement ends with the range: "Q1 results, merged B2 to D2". A merged heading in `headerRow` is read for every column it covers (Alt+Shift+H).

`merge-change` (`{ list: 'merges', sheet, source }`) fires after every change, and the cancelable `before-merge-change` (`{ action: 'merge' | 'unmerge' | 'paste', sheet, range, merges?, cleared }`, with how many values go) before a user's. A paste or fill that changes merges fires it once for the cells it writes, with `merges` the ranges that will be merged ([What the page can keep out of a paste](#paste-special)). In a read-only grid and on a protected sheet users can't merge or unmerge. A sheet has at most 10,000 merged cells.

### Line breaks in cells

Alt+Enter while editing starts a new line, in the cell and in the formula bar. The first one also turns on Wrap text for the cell, in the same undo step, so the row grows with it ([Row heights](#row-heights)). Up and Down then go between the lines of the text before they leave the editor. The inline editor grows with the text to at most half the height of the grid; the formula bar has one line and opens over the grid while it is edited.

In `rawValue` a line break is `\n`. Without `wrap` the cell shows it as a space. A formula can be written on several lines too, and is kept as it was typed, without turning on `wrap`. Text on several lines stays text: it isn't read as a number, a date or a list. It is quoted in CSV and TSV, travels as `<br>` in copied HTML, and is found with a space in place of the line break.

**Accessibility.** The new line is announced. A cell's lines are read with a pause between them, and Describe cell says how many there are.

Touch keyboards have no key for it: their Enter commits the edit, and a text with line breaks can only be pasted there. `disabled-shortcuts="lineBreak"` turns Alt+Enter off, which then commits like Enter. Both fields are `<textarea>` elements.

### Filters

A filter hides the rows of a table whose cells don't match. The table's first row is its header row: it is never hidden, and each of its cells gets a filter button. For each filtered column, a row stays visible only if the column displays one of the column's values, compared as shown on screen (number formats included; `''` matches blank cells). A cell that holds [several values](#lists-and-arrays-in-cells) matches when one of its items is among them. Filtered columns show a funnel icon and the table's row numbers turn blue.

On a header cell, Alt+Down (or a click on its button) opens the filter menu, a dialog with Sort A to Z / Z to A, Clear filter, a search box and a checklist of the column's values. The list holds the values of the rows that pass the other columns' filters, sorted like `sort()` with (Blanks) last. Arrow keys move through it, Space checks a value, and Enter applies (OK). Searching checks every match, and OK then keeps only the checked matches, as in Excel. Escape or a click outside closes the menu without changes. Ctrl+Shift+L adds a filter to the selection, or to the table around the active cell (removing it if there is one), and Ctrl+Alt+L reapplies it.

**Several filters.** Every [table](#tables) of a sheet can have its own filter, beside one on a plain range. `setFilter()` on exactly the header and data of a table sets that table's; on any other range it replaces the one on a plain range. A row is hidden when any filter hides it. `getFilters()` returns all of them. `getFilter()`, `setColumnFilter()`, `removeFilter()`, `reapplyFilter()`, `toggleFilter()` and `openFilterMenu()` mean the filter the active cell is in, or else the only one; with several and neither, `getFilter()` returns `null`, the methods that change a filter throw a `RangeError`, and what a user does is refused with an announcement. A last argument `{ table: 'Sales' }` (a name or an id, `null` for the one on a plain range) says which one. Ctrl+Alt+L reapplies all of them.

Filters are a view, like column widths: they work in read-only mode, survive `setData()`, and aren't part of `getData()`. They are part of `getWorkbook()`. Every change is undoable. Rows don't hide or reappear as cells are edited (that would move rows out from under the cursor): the filter is evaluated when it is set, changed or reapplied. When the user changes or reapplies a filter, it first grows over rows of data added right below the table. The filter moves with inserted and deleted rows and columns; deleting its header row removes it.

While rows are hidden, the user's actions skip them: arrow keys, Ctrl+Arrow, Page Up/Down and Ctrl+End step over them, and copy, cut, paste, Delete, fill (Ctrl+D, Ctrl+Alt+D, the fill handle), Ctrl+Enter and Ctrl+B/I/U only touch the visible rows. A paste goes to the visible rows from the anchor down, and copied formulas shift by how far each row actually moved. Sorting (from the menu, Alt+Shift+Up/Down or `sort()`) reorders only the visible rows; the hidden ones stay where they are. Deleting selected rows is refused while some of them are hidden. The find bar skips hidden cells, while `findCells()`, `toCSV()` and the other API methods see every row. Screen readers hear the real row numbers, since hidden rows keep their place in `aria-rowindex`.

`filter-change` fires after every change (`{ range, columns, hiddenRows, table?, sheet?, source }`, with `range: null` once the filter is removed, `table` the id of the table it belongs to and `sheet` the name of its sheet when a [slicer](#slicers) filtered it from another one), once for each filter that changed, including undo/redo and inserts or deletes that move the filter. User changes fire the cancelable `before-filter` first, with the same detail describing the result.

### Conditional formatting

A conditional-format rule is a range, a condition and a format: `{ range, condition, format }`. Rules live beside the grid data. They are evaluated after every recalculation, and the winning format is merged over the cell's own format when the cell is drawn. Nothing is written into the cells, so `getData()`, copy, sort and CSV export keep seeing the real formats.

```js
const sales = { start: { row: 1, col: 1 }, end: { row: 50, col: 1 } };

sheet.addConditionalFormat({
  range: sales,
  condition: { type: 'cellValue', operator: 'greaterThan', value: 100 },
  format: { backgroundColor: '#c6efce', textColor: '#006100' },
});

// A formula rule: written for the range's first cell and shifted for the others, like a filled formula
sheet.addConditionalFormat({
  range: { start: { row: 1, col: 0 }, end: { row: 50, col: 5 } },
  condition: { type: 'formula', formula: '=$F2="overdue"' },
  format: { bold: true, textColor: '#9c0006' },
  label: 'overdue',
});
```

| `condition.type` | Other properties | Matches |
|------------------|------------------|---------|
| `cellValue` | `operator`: `greaterThan`, `greaterThanOrEqual`, `lessThan`, `lessThanOrEqual`, `equal`, `notEqual`, `between`, `notBetween`; `value`; `value2` for the between operators | Cells whose value compares that way. A value is a number, text (compared ignoring case), or a formula such as `'=$B$1'` |
| `text` | `operator`: `contains`, `notContains`, `beginsWith`, `endsWith`; `text` | Cells whose text does, ignoring case |
| `date` | `period`: `yesterday`, `today`, `tomorrow`, `last7Days`, `lastWeek`, `thisWeek`, `nextWeek`, `lastMonth`, `thisMonth`, `nextMonth` | Date serial numbers in that period (weeks start on Sunday) |
| `blanks`, `notBlanks`, `errors`, `notErrors` | | Empty (or whitespace-only) cells, filled cells, cells showing an error, filled cells without one |
| `duplicates`, `unique` | | Values that occur more than once, or exactly once, in the range (ignoring case) |
| `top`, `bottom` | `rank`; `percent?` | The highest or lowest `rank` numbers of the range, or that percentage of them. Ties with the last one are included |
| `aboveAverage`, `belowAverage` | `orEqual?` | Numbers above or below the average of the range |
| `formula` | `formula` | Cells for which the formula is `TRUE` or a non-zero number |
| `colorScale` | `min`, `max`, optional `mid`: `{ type, value?, color }` | Draws: fills each number cell with a color between the stops |
| `dataBar` | `color?`, `negativeColor?`, `min?`, `max?`, `showValue?` | Draws: a bar from zero to the cell's number; negative bars grow left from the zero axis |
| `iconSet` | `icons`: `arrows3`, `arrows5`, `shapes3`, `symbols3`, `bars5`; `thresholds?`, `reverse?`, `showValue?`, `labels?` | Draws: one icon of the set, by where the number lies in the range |

Scale points (`min`, `max`, `mid`, `thresholds`) are `{ type: 'min' | 'max' | 'number' | 'percent' | 'percentile', value? }`, worked out from the numbers in the rule's range. Color scale colors must be `#rgb` or `#rrggbb`, since they are blended; other colors can be any CSS color. A rule's `format` takes `bold`, `italic`, `underline`, `strikethrough`, `textColor` and `backgroundColor`.

A few deliberate differences from Excel: empty cells only match `blanks` and `formula` rules (Excel highlights them for "less than 5"), and a number is never greater or less than text. Statistics (`top`, averages, duplicates, scales) cover the whole range, including rows hidden by a filter.

**Precedence.** Rules are kept in priority order, and new rules go first, as in Excel (`addConditionalFormat(rule, index)` puts one elsewhere). Every matching rule applies; where two set the same property, the earlier one wins. A matching rule with `stopIfTrue: true` ends the evaluation for that cell. A cell shows at most one data bar, one icon and one color scale: the first of each.

**Accessibility.** Color alone never carries the meaning. Every rule has a short label, generated from its condition ("greater than 100", "above average", "duplicate") or set with `label`. It is part of each matching cell's accessible name and of the announcement when the cell becomes active ("B6: 150, above average"). Color scales and data bars say where the cell is on the scale ("color scale 40%", "data bar 64%"), and icons have text alternatives ("up arrow"; replace them with `labels`). The icons of a set differ in shape, not only in color. A color scale picks black or white text, whichever contrasts more with the fill. With `showValue: false` the value is hidden on screen but stays in the accessible name. In forced-colors mode, where fills are dropped, highlighted cells get a marker on their left edge, color scales and data bars become a meter line under the value (dashed for negative bars), and icons take the system text color.

**Rule manager.** Alt+Shift+C (or `openConditionalFormatManager()`) opens a modal dialog that lists the rules in priority order with Edit, Move up, Move down, Delete and a Stop if true checkbox, plus a form for a new rule (applies to, rule type, values, format, label). Changes apply at once, each as one undo step, and are announced inside the dialog. Escape goes back from the form to the list and then closes the dialog. In read-only mode it shows the rules but changes nothing.

**Toolbar.** The [toolbar](#toolbar)'s Conditional formatting menu has one-step rules for the selection (`applyConditionalFormatPreset()`), Clear rules from selection (`clearSelectionConditionalFormats()`) and Manage rules (`openConditionalFormatManager()`).

Rules move with their cells when rows or columns are inserted or deleted: ranges shift, grow and shrink like range references, formulas in rules are rewritten, and a rule whose cells are all deleted is dropped (undo brings it back). Sorting moves cells, not rules. Like filters, rules survive `setData()` and aren't part of `getData()`: save them with `getConditionalFormats()` (for example on `conditional-format-change`) and restore them with `setConditionalFormats()`. Every rule change is undoable. Changes the user makes (the rule manager, `applyConditionalFormatPreset()`, `clearSelectionConditionalFormats()`) are refused in read-only mode and fire the cancelable `before-conditional-format-change` first; `conditional-format-change` (`{ rules, source }`) fires after every change. Invalid rules throw a `TypeError`, and ranges outside the grid a `RangeError`.

Each rule covers one rectangle. Clearing rules from a range removes the rules inside it and trims those it cuts across a whole edge; a rule that would no longer be one rectangle is left as it is.

### Tables

A table is a range with a name whose first row holds the names of its columns. Select some cells and choose Table in the [toolbar](#toolbar) or in the Insert menu (Alt+Shift+N), or call `addTable()`. Formulas then say what they mean, and follow as the table grows:

| Formula | Refers to |
|---------|-----------|
| `=SUM(Sales[Amount])` | The data of a column |
| `=[@Units]*[@Price]` | The cells of two columns on the formula's own row. Stored as `Sales[@Units]`, so it keeps its meaning when it is copied out |
| `Sales` or `Sales[#Data]` | All data rows, without header and totals |
| `Sales[#All]`, `Sales[#Headers]`, `Sales[#Totals]` | The whole table, its header row, its totals row |
| `Sales[[Region]:[Amount]]` | Several columns side by side |
| `Sales[[#Headers],[#Data],[Amount]]` | Parts of a column together |

They can be used wherever a reference can: in functions, `INDIRECT`, defined names, conditional formats, chart sources and the Name Box. A column name with one of `[ ] # @ '` in it has a `'` before that character. A table, column or totals row that is not there is `#REF!`. In a locale whose argument separator is `;`, that is the separator between the parts too (`Sales[[#Headers];[Amount]]`); `#Headers` and the others stay English.

While the user works in a table:

- Typing or pasting right below its last row, or right of its last column, makes the table grow. It takes on the formats, the formulas, and the conditional formats and sparklines of the last row. That is an undo step of its own, so undoing it keeps what was typed.
- A formula entered in an otherwise empty column fills the column.
- Changing a column's header renames the column in every formula that uses it. Names are always there and always different: an emptied header gets one (`Column3`), a repeated one a number (`Amount2`). A column inserted into a table gets its header at once. (A header written by `setSheetData()` or another API call renames the column without rewriting formulas.)
- The [menu of its cells](#cell-menu) (Shift+F10, the Menu key or a right click) has Add row, Totals row, Filter buttons, Table options and Convert to range.
- The totals row has a function per column (Sum, Average, Count, Count numbers, Max, Min, StdDev, Var), written as `SUBTOTAL`, so it counts only the rows a [filter](#filters) shows. It is chosen in the table's dialog or in the menu of a cell of the totals row. Sorting never moves it.
- A formula being written gets `Sales[Amount]` when the user points at all of a column's data, and `Sales[@Amount]` for a cell on the same row.
- When the header row is scrolled out of view, the column letters show the column names.

`autoExpandTables = false` turns the first two off. Calls from your code never trigger any of this.

The styles are `plain`, `blue`, `green`, `orange`, `purple` and `grey`, with banded rows or columns and a bold first or last column (`style: { name, bandedRows, bandedColumns, firstColumn, lastColumn }`).

Limits and differences from Excel: a table cannot hold the results of a formula that spills; adding a row inserts a whole sheet row when something is below the table, merged cells included, blank or not; filling a structured reference sideways does not move it to the next column. Deleting the header row or all data rows, but not the whole table, is refused for the user; from code, the table goes.

**Accessibility.** Entering a table is announced with its name and size ("Sales table, 12 rows, 5 columns"), and so is leaving it. Moving across, the name of the column comes first when it changes ("Amount, C5, 120"), and header and totals cells say that they are ("Amount, column header, Sales table"). Alt+Shift+H reads the table's own headings. Everything the table does on its own (growing, filling, renaming) is announced. In forced-colors mode lines, not fills, mark the header, the totals and the edge.

`before-table-change` (cancelable; `{ action, sheet, table }`) fires before a user's change, with `action` one of `create`, `grow`, `resize`, `fill`, `totals`, `rename`, `rename-column`, `style` and `convert`. `table-change` (`{ list: 'tables', sheet, source }`) fires after every change.

### Pivot tables

A pivot table summarises a table, or a range with a header row: which fields make the rows and columns, and which values are summed, counted or averaged. It is a formula (`GROUPBY`, or `PIVOTBY` when it has column fields) that [spills](#dynamic-arrays), so it is always up to date and there is nothing to refresh.

The dialog (Pivot table in the toolbar or the Insert menu, or `openPivotDialog()`) writes the formula from a form and reads it back when a pivot table is changed. Each field of the data has a select that says what it is used for; the fields of each area can be moved up and down, and the first rows of the result are shown as a preview. From code:

```js
sheet.insertPivotTable({
  source: 'Sales',                                      // a table's name, or 'Data!A1:D20'
  rows: [{ field: 'Region' }, { field: 'Product' }],
  columns: [{ field: 'Date', by: 'quarter' }],          // 'year', 'quarter', 'month', 'day' or { size: 100 } for numbers
  values: [{ field: 'Amount', summary: 'sum' }, { field: 'Amount', summary: 'average', caption: 'Mean' }],
  filters: [{ field: 'Status', items: ['Draft'], exclude: true }],
  rowTotals: 'all',                                     // 'none', 'grand', 'all' (with subtotals), 'grandFirst', 'allFirst'
  rowSort: { value: 0, descending: true },              // by the first value instead of by the labels
}, { cell: { row: 0, col: 5 }, name: 'ByRegion' });     // no cell: a new sheet
```

The summaries are `sum`, `average`, `count`, `countNumbers`, `max`, `min`, `product`, `median`, `stdev`, `stdevp`, `var`, `varp`, `distinct`, `shareOfSum` and `shareOfCount`; a share is of its column's total, or what `shareOf` says (`row`, `all`, `parentColumn`, `parentRow`). `valueFormats` gives each value a number format (default: that of its column).

- **Show details** (in the menu of Shift+F10 or a right click, or `showPivotDetails()`) lists the rows behind a number on a new sheet. That list is a formula too, so it stays current.
- **No room.** A pivot table that would cover filled cells shows `#SPILL!`. Its menu, and the dialog, offer to add the rows and columns it needs.
- **`GETPIVOTDATA`**`("Sum of Amount", F1, "Region", "North")` reads a number out of a pivot table, wherever it stands in it. The first argument is the value's heading as the pivot table shows it.
- **By hand.** A `GROUPBY` or `PIVOTBY` formula that was typed is a pivot table too, without the styling. When a formula says something the dialog has no field for, the dialog shows the formula and does not change it unless you start again.

A new sheet made for a pivot table or its details is not undoable, like any added sheet. [Slicers](#slicers) filter a pivot table from the sheet. Not supported: collapsing groups, calculated fields (add a column to the table instead), and column fields without row fields.

**Accessibility.** Entering a pivot table is announced with its name and size. Inside, only what changed is said: "South, Q2, Sum of Amount, 390", "Grand Total". Header and total cells carry the same words for browse mode. Totals stand out by weight and lines, not only by fill.

`before-pivot-change` (cancelable; `{ action, sheet, pivot }`) fires before a user's change, with `action` `create`, `change`, `remove` or `details`; `pivot-change` (`{ list: 'pivots', sheet, source }`) after what is stored beside the formula changed. The formula itself is reported like any cell.

### Charts

```js
sheet.addChart({
  type: 'combo',                      // column, bar, line, area, pie, doughnut, scatter or combo
  source: 'A1:D7',                    // a range, a table's name, 'Pivot!A1#' for a pivot table, or any formula
  title: 'Income, costs and margin',
  alt: 'The margin grows from a fifth to a third in half a year.',
  series: [{ type: 'column' }, { type: 'column' }, { type: 'line', axis: 'secondary' }],
  cell: { row: 0, col: 5 }, width: 560, height: 320,
});
```

| Option | Values |
|--------|--------|
| `type` | `column` (default), `bar`, `line`, `area`, `pie`, `doughnut`, `scatter`, `combo` |
| `stacking` | `stacked`, or `percent` for shares of 100% (columns, bars, areas) |
| `source` | Default: the data around the active cell |
| `seriesIn`, `headers` | `'columns'` / `'rows'`, and `{ row, col }`: whether the first row and column hold names. Both `'auto'`: worked out from the data |
| `title`, `alt` | The title, and what the chart is there to show, read before the generated description |
| `axes` | `{ category, value, secondary }`, each `{ title?, min?, max? }` |
| `legend` | `auto` (names beside up to four lines, else a legend), `none`, `top`, `right`, `bottom` |
| `dataLabels` | Write the values beside the points |
| `series` | Per series, by position (null for none): `{ name?, type?, axis?, color?, trendline? }` |
| `cell`, `width`, `height` | Where its top left corner is, and its size in px (default: beside its data) |

A chart follows its data as a formula would: through inserted and deleted rows, renamed sheets and tables, and a table that grows. Rows a filter hides are left out, empty cells are gaps, and so are errors (which the description mentions). The totals of a pivot table are not drawn. Users make and change charts in a dialog with a preview; in a read-only grid charts can still be explored. Up to 64 series and 100,000 points per series are used, and a chart that leaves some out says so.

**Accessibility.** A chart is a figure with a heading and a description in words: its type, series, range, highest and lowest value and direction. **Show as table** puts its values in a real table, for everyone. The drawing is one Tab stop, and its points are reached with the keys listed under [Keyboard shortcuts](#keyboard-shortcuts); each is read with its category, series, value and position ("March, Costs: 4,700, 3 of 6"). Series differ by pattern (bars, areas, slices) or by dash and marker (lines) as well as by color. The default colors have a contrast of at least 3:1 with a light and a dark background and stay apart with a color vision deficiency. When a sheet with charts is shown, their number is announced. Charts are moved and resized with the pointer, with the arrow keys after Move chart or Resize chart, or by typing the cell and size in the dialog. While the active cell is under a chart, that chart turns into an outline.

**Sparklines** are small charts in cells, one per cell of a range:

```js
sheet.addSparklines({
  range: { start: { row: 1, col: 7 }, end: { row: 3, col: 7 } },
  source: 'B2:G2',                    // the data of the first cell; the next one draws B3:G3
  type: 'line',                       // or 'column', 'winLoss' (up or down)
  markers: true,                      // mark each point of a line
  axis: 'group',                      // one scale for the whole range; default 'own'
});
```

The cell keeps its own value. A sparkline is described in the cell and in its announcement: "Sparkline, 6 points, from 12 to 31, highest 31, lowest 9".

`before-chart-change` (cancelable; `{ action, list, sheet, id }`, `action` `create`, `change`, `move` or `remove`) and `chart-change` (`{ list, sheet, source }`) cover both, with `list` `'charts'` or `'sparklines'`.

**On a page without a grid.** `y11n-spreadsheet/chart` has only `<y11n-chart>`:

```js
import 'y11n-spreadsheet/chart';

const chart = document.createElement('y11n-chart');
chart.data = {
  categoryName: 'Month',
  categories: ['January', 'February', 'March'],
  series: [{ name: 'Visitors', values: [1200, 1350, null] }],   // null is a gap; format is a NumberFormatOptions
};
chart.options = { type: 'line', title: 'Visitors' };            // the options above, except source and place
chart.style.height = '320px';
```

It also has `locale` and `strings` (see [Localisation](#localisation)), `heading-level` (default 3), `show-description` (show the description, which is otherwise only for screen readers), `view` (`'chart'` or `'table'`), `actions` (more buttons: `[{ id, label, icon }]`, reported by `chart-action`) and `point-select`: Enter on a point then fires `chart-point-select` with `{ series, point }`. `chart-leave` is fired by Escape in the plot.

### Slicers

A slicer is a list of a column's values on the sheet. Choosing some of them filters the table or the pivot table it belongs to. Users add them with Insert slicer… in the Insert menu (Alt+Shift+N), in the cell menu of a table or pivot table, or the toolbar's Slicer button: the dialog asks what to filter and for which columns, and makes a slicer for each. From code:

```js
sheet.addTable({ start: { row: 0, col: 0 }, end: { row: 40, col: 3 } }, { name: 'Sales' });
const id = sheet.addSlicer({ table: 'Sales', field: 'Region', columns: 2 });
sheet.setSlicerSelection(id, ['North', 'South']);
```

| Option | Description |
|--------|-------------|
| `table` or `pivot` | What it filters, by name or id. It can be on another sheet |
| `field` | The name of the column |
| `title` | Default: the name of the column |
| `cell`, `width`, `height` | The cell its top left corner is in (default: beside what it filters) and its size, 80 to 4,000 px (192 by 240) |
| `columns` | How many values are side by side, 1 to 20 (1) |
| `sort` | `'ascending'` (default) or `'descending'` |
| `sheet` | The sheet to put it on (default: the one shown) |

A slicer has no filter of its own. On a table it sets the table's [filter](#filters), so the header's filter menu and every slicer of that column show the same choice, and `before-filter` and `filter-change` fire, with `sheet` when the table is on another sheet than the one shown. On a pivot table it changes the filters in the pivot table's formula, and `before-pivot-change` and `pivot-change` fire. Undo takes a choice back. Removing a slicer leaves the filter as it is.

Values the other filters leave no rows with are listed last and marked. A chosen value stays in the list even when no cell has it any more. From 20 values on there is a search field. A slicer whose table, pivot table or column was deleted says so in place of the values; so does one on a pivot table whose formula was written by hand in a way the dialog has no fields for.

In a read-only grid slicers on tables work, those on pivot tables don't. On a protected sheet they work on tables unless `allowFilter` is `false`. The protection that counts is that of the sheet with the table.

**Accessibility.** A slicer is a group with its title, and its values are a list to choose from ([keys](#keyboard-shortcuts)). Alt+Shift+J goes from the grid to the next chart or slicer, Escape goes back. What a choice did is announced: "Region: 2 of 5 selected, 40 rows shown". Selected values have a check mark, not only a color. Moving, resizing, settings and removing are buttons in its header.

`slicer-change` (`{ list: 'slicers', sheet, source }`) and the cancelable `before-slicer-change` (`{ action: 'create' | 'change' | 'move' | 'remove', sheet, id }`) report changes to slicers, not what is chosen in them. A sheet has at most 64. Colors: `--ls-slicer-accent`.

### Dynamic arrays

A formula whose result is an array spills: its values fill the cells below and to the right of the formula's cell. Operators and single-value functions work element by element on ranges and arrays, so `=A1:A3*2`, `=UPPER(A1:A3)` and `=IF(A1:A3>1, "yes", "no")` each give three values. The array functions (`FILTER`, `SORT`, `UNIQUE`, `SEQUENCE` and the others listed under [Formula engine](#formula-engine)) return arrays of any size.

```js
import { cellKey } from 'y11n-spreadsheet';

const cell = (rawValue) => ({ rawValue, displayValue: rawValue, type: 'text' });
const data = new Map();
['North', 'South', 'North', 'East'].forEach((region, row) => data.set(cellKey(row, 0), cell(region)));
data.set('0:2', cell('=UNIQUE(A1:A4)')); // C1 spills North, South, East into C1:C3
data.set('0:4', cell('=ROWS(C1#)'));     // E1: 3
sheet.setData(data);

sheet.getData().get('0:2') // { rawValue: '=UNIQUE(A1:A4)', displayValue: 'North', type: 'text', spill: { rows: 3, cols: 1 } }
sheet.getData().get('1:2') // { rawValue: '', displayValue: 'South', type: 'text', spilledFrom: '0:2' }
```

A formula shows `#SPILL!` and spills nothing when a cell in the way holds a value, or when the result would leave the grid. Clearing the cell lets the spill through. Typing into a spilled cell blocks the spill in the same way.

`C1#` refers to everything `C1` spills, whatever its size (`=SUM(C1#)`). `@` picks one value from a range: the one on the formula's own row or column (`=@A1:A9` in `C4` is the value of `A4`).

Spilled values are computed, not stored. In `getData()` the formula's cell has `spill` (the size of the range it fills), and the cells that show its values have an empty `rawValue` and `spilledFrom` (the key of the formula's cell). `setData()` ignores spilled values in the data it is given, so the result of `getData()` can be passed back as it is. Sorting and inserting or deleting rows and columns move the stored cells only, and the formula spills again where it lands. Copying a spilled cell copies its value. CSV export of display values, filters, the status bar and number formats treat spilled values like any others.

**Accessibility.** On a spilled value the active cell is announced with "spilled from C1", on the formula's cell with "spills to C3", and on a formula showing `#SPILL!` with the reason: "the cells the result would fill are not empty" or "the result does not fit on the sheet". While the active cell is in a spill range, the range is outlined (`--ls-spill-border`), and on a spilled value the formula bar shows the formula it comes from greyed out.

### Lists and arrays in cells

A cell can hold several values, as in [Excel](https://techcommunity.microsoft.com/blog/excelblog/excel-now-supports-multiple-values-in-a-single-cell/4549756). There are two kinds: a list, whose values the user types, and an array, which a formula keeps in its cell instead of spilling.

**Lists.** Ctrl+J turns the comma-separated text of the selected cells into lists: `Ann, Bob` becomes two values. When the selection has lists and no text left to convert, it turns the lists back into text. On an empty cell it opens the editor for a new list, and in the editor it commits what was typed as a list. Formula cells are left alone. Like other edits, the conversion skips read-only cells and rows hidden by a filter, and is one undo step.

A list is edited as its items: Enter or F2 on a list shows `Ann, Bob, "Smith, J"`. Items are separated by commas; double quotes keep a comma inside an item, or keep a number as text (`"007"`). Numbers and `TRUE` / `FALSE` become values, and empty items are dropped. Comma-separated text typed right below a list becomes a list too (not with `raw-input`).

A list is stored as a formula, `={{"Ann";"Bob"}}`, in the cell's `rawValue`, so undo, copy, export and `setData()` need nothing new. `listToFormula()` and `listItemsOf()` convert between items and that formula:

```js
import { listToFormula } from 'y11n-spreadsheet';

const cell = (rawValue) => ({ rawValue, displayValue: '', type: 'text' });
sheet.setData(new Map([
  ['0:0', cell('Project')],  ['0:1', cell('Owners')],                         ['0:2', cell('Owned by Bob?')],
  ['1:0', cell('Website')],  ['1:1', cell(listToFormula(['Ann', 'Bob']))],    ['1:2', cell('=HAS(B2, "Bob")')],
  ['2:0', cell('App')],      ['2:1', cell('={{"Bob";"Cy";"Di"}}')],           ['2:2', cell('=HAS(B3, "Bob")')],
]));

sheet.getCellValues('1:1')   // { rows: 2, cols: 1, values: ['Ann', 'Bob'] }
sheet.getData().get('1:1')   // { rawValue: '={{"Ann";"Bob"}}', displayValue: 'Ann, Bob', type: 'text', array: { ... } }
```

**Arrays in cells.** Wrapping a formula in braces keeps a result that would spill in one cell: `={FILTER(A2:A9, B2:B9="x")}`. Arrays nest: `={{1,2,3};{4,5,6}}` fills two cells with an array of three values each, and `=TEXTSPLIT(A1:A3, ",")` gives one array per text.

**In formulas.** A reference to a cell with several values gives all of them: `=B2` spills them, and `=SUM(B2)`, `=COUNTA(B2)` and `=B2*2` work on the items. Four functions are made for these cells:

| Function | Result |
|----------|--------|
| `HAS(array, value)` | Whether the value is one of the items, at any depth of nesting (text is compared ignoring case) |
| `HASANY(array, values)` | Whether at least one of the values is among the items |
| `HASALL(array, values)` | Whether every one of the values is among the items |
| `FLATTEN(array, [pad_value], [levels])` | Lays nested arrays out as a table, e.g. `=UNIQUE(FLATTEN(B2:B4))` for everyone in three lists. Shorter arrays are padded with `pad_value` (default `#N/A`); `levels` is how many levels of nesting to remove (default: all) |

**Filters** list and match the individual items instead of the whole text: the filter menu of a column of lists shows each item once, and a row stays visible when one of its items is kept. `sheet.setColumnFilter(1, ['Bob'])` keeps the rows whose list has Bob in it.

**Display and the values popup.** The cell shows its values as text (`Ann, Bob`; the rows of a table are separated by `; `, and nested arrays are in braces) next to an icon. `CellData.array` has them as data: `{ rows, cols, values }`, with `values` row by row, `null` for a blank and a nested `{ rows, cols, values }` for an array inside the array. Alt+Down on the cell, a click on its icon or `showCellValues()` opens a popup with the values. Alt+Shift+V opens it too, and is the key to use on a filter header cell, where Alt+Down opens the filter menu. The popup shows a numbered list, or a table for an array with several rows and columns (up to 200 rows and 20 columns). A nested array is a button that opens it; Back or Backspace returns, and Escape or a click outside closes the popup.

**Accessibility.** The cell's accessible name and the active-cell announcement say what the cell holds, "list of 3 items" or "array of 2 rows and 3 columns", and the announcement names the key that shows the values: "Alt+Down to show the values", or "Alt+Shift+V to show the values" on a filter header cell. The popup is a dialog labelled with the cell ("Values in B2").

`list-change` (`{ cellIds, toList, source }`) fires when cells are converted with Ctrl+J, `convertToList()` or `convertListToText()`. Typing or editing a list is an edit like any other (`before-change`, `cell-change`).

### Multiple sheets

A workbook has one or more sheets, and starts with one named `Sheet1`. Formulas refer to cells on another sheet with the sheet's name and `!`: `=Sheet2!A1`, `=SUM(Data!A:A)`, and with quotes when the name needs them, `='My sheet'!A1:B2`. A reference to a sheet that doesn't exist is `#REF!`.

```js
const cell = (rawValue) => ({ rawValue, displayValue: rawValue, type: 'text' });

sheet.setData(new Map([
  ['0:0', cell('North')],
  ['0:1', cell('=SUMIF(Orders!A:A, A1, Orders!C:C)')],
]));
sheet.renameSheet('Sheet1', 'Summary');
sheet.addSheet('Orders', {
  data: new Map([
    ['0:0', cell('North')], ['0:2', cell('120')],
    ['1:0', cell('South')], ['1:2', cell('80')],
    ['2:0', cell('North')], ['2:2', cell('45')],
  ]),
});

sheet.sheets                    // ['Summary', 'Orders']
sheet.activeSheet               // 'Summary'; B1 shows 165
sheet.activateSheet('Orders');  // show the other sheet
```

**What is per sheet.** Each sheet has its own data, size, selection, scroll position, column widths, frozen panes, filter and conditional formats. `data`, `rows`, `cols`, the selection and every method that takes cell keys or ranges work on the sheet being shown; `getSheetData(name)` and `setSheetData(name, data)` reach the other sheets. Defined names, custom functions and the undo history belong to the whole workbook. `addSheet(name, options)` takes the new sheet's `data`, `rows` and `cols` (default: the size of the sheet being shown), its `index` among the tabs (default: last), `activate` to show it, its `id`, `local` (see [Saving and loading workbooks](#saving-and-loading-workbooks)) and `meta`, host data saved with the sheet. `setSheetsData({ Orders: data, Rates: data2 })` replaces the data of several sheets with one recalculation.

**Sheet ids.** Every sheet has an id that stays the same when it is renamed or moved, for hosts that store, sync or co-edit a workbook and need to tell sheets apart over time. It is a random UUID (the first sheet's too) unless `addSheet()` was given one in `options.id`, which must be a non-empty string no other sheet has (`TypeError` / `RangeError` otherwise). `getSheetId(name)` returns a sheet's id and `getSheetInfo()` lists `{ id, name }` for every sheet in tab order (with `local: true` for a local sheet). Conditional-format rules added without an id likewise get one with a random part (`cf-1-3f9a0c2e`), so rules from different sessions don't collide.

**Sheet tabs.** The tabs (`<y11n-sheet-tabs>`) appear under the grid when there is more than one sheet, or always with the `sheet-tabs` attribute, which lets users add the second sheet. They are a tab list: Left / Right and Home / End move between the tabs and show each sheet as they go. F2 or a double-click renames a sheet in place (Enter commits, Escape cancels, and a name that isn't allowed shows why), Delete asks for confirmation and then deletes the sheet, and Ctrl+Shift+Left / Right moves it. A tab can also be dragged to another position: with the mouse once it has moved a little sideways, with a finger or pen after resting on it briefly. A line shows where the tab will land, and Escape during the drag puts it back. The `+` button adds a sheet, and the Sheet options menu has Rename, Delete, Move left and Move right for the active sheet. From the grid, Ctrl+PageDown / PageUp show the next / previous sheet; Alt+PageDown / PageUp do the same, since browsers keep Ctrl+PageDown / PageUp for their own tabs. In read-only mode the tabs switch sheets but don't add, rename, delete or move them.

**References to another sheet while typing.** With a formula open, a click on another sheet's tab shows that sheet without ending the edit, and so do Ctrl+PageDown / PageUp and Alt+PageDown / PageUp in the editor. Cells picked there, with a click, a drag or the arrow keys, are written with the sheet's name: `=A1+Orders!B3`, `=A1+'My data'!B2`. Meanwhile the formula stays in view in a strip at the bottom of the grid, and the announcement says which cell is being edited. Enter commits and Escape cancels, and both show the edited cell's sheet again. With anything other than a formula in the editor, a click on a tab commits the edit first, and the sheet keys do nothing.

**Sheet names** have 1 to 31 characters, none of `: \ / ? * [ ]`, no space or apostrophe at either end, and are unique ignoring case. `addSheet()` and `renameSheet()` throw a `RangeError` for any other name, as every sheet method does for a sheet that doesn't exist. `validateSheetName(name, otherNames)` is exported and returns what is wrong with a name, or `null`.

**Undo.** Undo and redo cover all sheets: undoing a change made on another sheet shows that sheet first. Adding, removing, renaming and moving sheets are not undoable. Removing a sheet, or replacing its data with `setSheetData()`, takes the changes made on it out of the undo history.

**Keeping references right.** Inserting or deleting rows and columns rewrites the references to that sheet on every sheet, and in defined names. Renaming a sheet rewrites the formulas, defined names and conditional formats that refer to it, and the undo history. Removing a sheet keeps the text of the formulas that refer to it: they show `#REF!` until a sheet of that name exists again. The last sheet can't be removed.

**Events.** `sheet-change` (`{ sheet, previous, source }`) fires after another sheet is shown, including when undo or redo shows the sheet it changes. `sheets-change` (`{ sheets, kind, sheet, previous?, source }`, with `kind` one of `'add'`, `'remove'`, `'rename'`, `'move'`) fires after the list of sheets changes. Changes users make from the tabs fire the cancelable `before-sheets-change` first, with the same detail describing the result:

```js
sheet.addEventListener('before-sheets-change', (e) => {
  if (e.detail.kind === 'remove' && e.detail.sheet === 'Summary') e.preventDefault();
});
```

To save and restore a whole workbook, use `getWorkbook()` and `loadWorkbook()` ([Saving and loading workbooks](#saving-and-loading-workbooks)). `getColumnWidths()`, `getFilter()` and `getConditionalFormats()` return those of the sheet being shown.

### Defined names

A defined name is a name that formulas can use for a range, a constant or a function.

```js
sheet.defineName('sales', '=B2:B60');
sheet.defineName('tax', '=0.19');
sheet.defineName('withTax', '=LAMBDA(amount, amount * (1 + tax))');
// In cells: =SUM(sales), =B2*(1+tax), =withTax(B5)
```

A name is made of letters (of any script: `KDV_Oranı`, `İndirim`), digits, `_` and `.`, doesn't start with a digit, and can't look like a cell reference (`A1`) or be `TRUE` or `FALSE`; `defineName()` throws a `RangeError` otherwise. Names are not case-sensitive (Turkish `İ` matches `i`, while `ı` and `i` are different letters) and belong to the whole workbook; defining an existing name replaces it. The leading `=` of `refersTo` is optional. References without a sheet name point to the sheet given as the third argument (default: the sheet being shown). A name that is not defined is `#NAME?`.

The references a name holds move when rows or columns are inserted or deleted (and move back on undo), and follow a renamed sheet. Defining, changing and removing names is not undoable, whether it is done from code or by the user, and names survive `setData()`. `names-change` (`{ names, source }`) fires after every change, including when rows or columns move a name's references and when a sheet a name is based on or refers to is renamed or removed: save the names with `getNames()` and restore them with `setNames()`. A name whose sheet was removed has `sheet: ''`: it keeps working as a constant or with sheet-qualified references, its references without a sheet name are `#REF!`, and `setNames()` restores it like that instead of basing it on another sheet.

**Name Box.** The box at the left of the formula bar shows the active cell's reference, or a name when the selection is exactly that name's cells. It is an input. Type a cell (`C5`), a range (`A1:C3`), a reference to another sheet (`Orders!A2`) or a name that stands for cells, and press Enter: those cells are selected, on their sheet, and the focus returns to the grid. Type a name that doesn't exist yet to name the selection: it is defined as an absolute reference with the sheet's name (`=Sheet1!$A$1:$A$2`), and the new name is announced. Other text changes nothing and is announced as not valid; a name for a constant or a LAMBDA has no cells to go to. The box suggests the defined names, Escape returns to the grid, and Ctrl+G or `focusNameBox()` moves the focus to the box.

`goTo(reference)` does from code what typing in the Name Box and pressing Enter does for a reference or a name. It returns `false` when the text is neither, when the name doesn't stand for cells, or when the cells are outside the grid.

```js
sheet.goTo('Orders!A2');  // shows the Orders sheet and selects A2
sheet.goTo('sales');      // selects B2:B60
sheet.goTo('tax');        // false: a constant has no cells
```

**Name manager.** Ctrl+F3 or `openNameManager()` opens a dialog that lists the names in alphabetical order, each with what it refers to, its sheet, and Go to, Edit and Delete buttons. New name opens a form with three fields: Name, Refers to (it starts as the selection, such as `=Sheet1!$A$1:$A$2`) and Sheet (the sheet that references without a sheet name point to). Enter saves, and a name or formula that isn't valid is explained after its field (and announced). Renaming a name rewrites the formulas that use it on every sheet, so `=SUM(sales)` becomes `=SUM(revenue)`. A rename that would change what a formula means is refused as a whole, with the reason shown in the dialog: when a formula that uses the name has a `LET` or `LAMBDA` variable of the old or the new name, or calls the name and the new name is a function (`double` to `SUM`). Delete asks for confirmation, and formulas that used the name then show `#NAME?`. Go to closes the dialog and selects the name's cells. Every change is announced inside the dialog ("Name added: sales"). Escape goes back from the form to the list and then closes the dialog; a click outside or `closeNameManager()` closes it too.

**Changes by users.** Naming the selection in the Name Box and every change in the name manager fire the cancelable `before-names-change` first (`{ names, source: 'user' }`, with the names as they will be). They are refused in read-only mode, where the name manager still lists the names and goes to them. `defineName()`, `removeName()` and `setNames()` are not restricted and don't fire it.

```js
// Keep users from removing or renaming `tax`
sheet.addEventListener('before-names-change', (e) => {
  if (!e.detail.names.some((n) => n.name === 'tax')) e.preventDefault();
});
```

### Sheet protection

A protected sheet works like one in Excel: every cell is locked except those marked unlocked, so a form or a calculation can be filled in without its labels and formulas being changed.

```js
// The input cells first: they stay editable once the sheet is protected
sheet.setCellsUnlocked({ start: { row: 1, col: 2 }, end: { row: 9, col: 2 } }, true);
sheet.setSheetProtection('Sheet1', {});
```

On a protected sheet users can't edit, clear, paste into, fill or format a locked cell, empty cells included; the formula bar is read-only on one, the fill handle is hidden there, and the cell has `aria-readonly="true"`. A paste, fill, clear or format over locked and unlocked cells changes the unlocked ones and announces the rest ("3 locked cells were not changed: Sheet1 is protected"). Users also can't insert, delete, hide or show rows or columns ("Cannot insert rows: Sheet1 is protected"), set row heights, or change conditional formats (the rule manager opens read-only), data validation, tables, pivot tables, charts, sparklines and scenarios, and a sort goes ahead only when every cell it moves is unlocked. Undo and redo of a step that would change a locked cell, rows or columns, or the rules are refused; the step stays, and can be undone once the cell is unlocked again. Filtering stays allowed unless the protection says `{ allowFilter: false }`, and commenting is not allowed unless it says `{ allowComments: true }`; freezing panes, resizing columns, selecting, copying and find work as on any sheet. When no cell of a protected sheet is unlocked, the grid itself is `aria-readonly`.

The sheet's tab shows a lock and its accessible name ends in ", protected", which is also announced when a user switches to the sheet. `--ls-unlocked-cell-bg` tints the unlocked cells of a protected sheet, to show where users can type.

`CellData.unlocked` (`true` or left out) marks an unlocked cell. It can be set in the data or with `setCellsUnlocked(range, unlocked, sheet?)`, works whether or not the sheet is protected, is ignored when it isn't, and loses to `readOnly`. Like `readOnly`, it stays where it is when the cell's value is cleared or replaced (pasting moves values, not the flag), and moves with the cell when rows or columns are inserted or deleted or the rows are sorted.

`structureProtected` (attribute `structure-protected`) protects the workbook's structure: users can't add, delete, rename or move sheets, or change defined names in the Name Box or the name manager (both stay usable for going to cells). Switching sheets still works.

`setSheetProtection(name, protection | null)`, `setCellsUnlocked()` and setting `structureProtected` are not undoable and fire `protection-change` (`{ kind: 'sheet' | 'cells' | 'structure', sheet, protection, structureProtected, range?, unlocked? }`); `setSheetProtection()` also drops that sheet's undo history, whose steps were taken under other rules. Programmatic calls (`setData()`, `setCellFormat()`, `insertRows()`, `sort()`, `setFilter()`, `addSheet()`, `defineName()`, ...) are not restricted. There is no password: protection is part of the user interface, and a host that must enforce it does so where the data is saved.

`isCommandAllowed(command)` says whether a user command would be allowed now (read-only mode, the protection, the selection and the step on top of the undo stack decide), for a toolbar item or action name such as `'bold'`, `'insertRowAbove'` or `'filter'`, or one of `rowHeight`, `columnWidth`, `hideRows`, `unhideRows`, `hideColumns` and `unhideColumns`. `<y11n-toolbar>` uses it to disable what is not.

### Data validation

A validation rule says which values cells take. Users make one with Data validation… in the toolbar, the [cell menu](#cell-menu) or the Data menu (Alt+Shift+D); your code with `addValidation()`:

```js
sheet.addValidation({
  ranges: [{ start: { row: 1, col: 2 }, end: { row: 60, col: 2 } }],
  type: 'whole', operator: 'between', formula1: '=1', formula2: '=$H$1',
  prompt: { title: 'Quantity', text: 'Whole boxes only' },
  error: { style: 'warning', text: 'More than we have in stock' },
});
```

| Field | Values |
|-------|--------|
| `ranges` | Where it applies. A cell has one rule: a new rule takes its cells out of the ones they had |
| `type` | `any` (only an input message), `list`, `whole`, `decimal`, `date`, `time`, `textLength`, `custom` |
| `operator` | `between` (default), `notBetween`, `equal`, `notEqual`, `greaterThan`, `lessThan`, `greaterThanOrEqual`, `lessThanOrEqual`. For a number, date, time or text length |
| `formula1`, `formula2` | With their `=`: the limits; the condition of `custom`, which has to be TRUE; or where a list has its values (`=$H$1:$H$9`, a defined name, `=Products[Name]`). They are written for the first cell of the first range and move along for the others, as in a conditional format |
| `values` | The values of a list, in place of `formula1`: at most 1,000, of up to 1,024 characters each |
| `ignoreBlank` | Let blank cells through, and every value while the source is blank (default true) |
| `dropdown` | Offer the list in the cell, with an arrow and Alt+Down (default true) |
| `prompt` | `{ title?, text }`, shown beside the cell while it is active and read out with it |
| `error` | `{ style, title?, text? }`. `stop` (default) refuses the value and keeps the editor open, `warning` asks whether to keep it, `information` keeps it and shows the message |

What is checked is the value the cell would have, so a formula is checked by its result, and a rule can look at the cell it is on: `=COUNTIF($A$2:$A$99,A2)=1` allows no value twice. A list written in the rule is compared exactly, a list from cells ignoring case, as in Excel. A rule that is an error, or takes too long to compute, lets the value through. Clearing a cell is never refused.

A paste, fill or Ctrl+Enter is checked too: values a `stop` rule refuses are skipped and counted in the announcement. (Excel checks only what is typed.) Copying cells in the grid takes their rules along; Paste Special pastes only the rules. Calls from your code, undo and co-editors' changes are not checked, so cells can hold values their rule doesn't allow. Such a cell has a mark in its corner and `aria-invalid`, "not valid" and the reason are part of its name, `getInvalidCells()` lists them and `goToInvalidCell()` (Next invalid cell in the menus) goes from one to the next.

Rules stay in place when cells are sorted, move with inserted and deleted rows and columns, and are stored in the workbook, shared with co-editors and undoable. A sheet has at most 1,000. `validation-change` (`{ list: 'validations', sheet, source }`) fires after every change, and the cancelable `before-validation-change` (`{ action: 'set' | 'remove' | 'paste', sheet, ranges, validation?, validations? }`) before a user's, once for a paste, with the `validations` it brings. Refused values are reported by `validation-error`, as those of [your own checks](#validation-and-edit-control), which come first: a cell with one of your `validationRules` uses that one instead of a stored rule.

### Comments

A cell can have a thread of comments. Shift+F2, or Add comment… in the [cell menu](#cell-menu) and the Insert menu, opens a card beside the cell to read them, reply, change or delete one's own, and resolve or reopen the thread; Ctrl+Enter sends. Text that was not sent is kept when the card closes. Resting the pointer on a cell with comments shows them. All comments… (in the Insert menu and the toolbar) lists the sheet's threads, open or resolved, and goes to them.

```js
sheet.currentUser = { id: 'u1', name: 'Ana' };          // who writes here
const id = sheet.addComment({ row: 3, col: 1 }, 'Is this net or gross?');
sheet.replyToComment(id, 'Net.', { author: { id: 'u2', name: 'Bo' } });
sheet.getComments();  // [{ id, cell, author, text, at, edited?, parent?, resolved? }]
```

Comments are plain text of at most 32,767 characters, 10,000 to a sheet, with their time in UTC. Users change and delete only their own: those with the `id` of `currentUser`, or the same name where neither has an id. Set `currentUser` when several people work on a workbook, or everyone is "Author". Your code can change any. As with [protection](#sheet-protection), a host that must enforce who wrote what does so where the data is saved.

A comment goes with its cell when rows and columns are inserted or deleted, when cells are sorted and when they are cut and pasted; copying makes new ones. A pasted comment takes the place of the user's own in the cell, and is added beside other people's. Commenting is refused in a read-only grid unless `comments-in-read-only` is set, and on a protected sheet unless its protection has `allowComments: true`. Comments are stored in the workbook, shared with co-editors and undoable, and one that a co-editor writes on the active cell is announced.

`comment-change` (`{ list: 'comments', sheet, source }`) fires after every change, and the cancelable `before-comment-change` (`{ action, sheet, comments, text?, removed? }`, with `action` `add`, `edit`, `remove`, `resolve`, `reopen` or `paste`) before a user's. A paste fires it once, with the first comments of the pasted threads and those of the user's own threads they replace (`removed`). A cell with comments has a mark in its corner and says so in its name ("has 2 comments, Shift+F2 opens them").

### What-if analysis

What if the rate were 5%? The Data menu (Alt+Shift+D) and the toolbar's What-if menu have three ways to ask.

**Goal seek** finds the value of a cell that makes a formula give a number. The dialog shows what it found and changes the cell only with Keep it. From code:

```js
const { found, x, value, steps } = await sheet.goalSeek({
  cell: { row: 3, col: 1 },       // B4, the formula: =-PMT(B1/12, B2*12, B3)
  value: 1500,                    // what it should give
  changing: { row: 2, col: 1 },   // B3
  apply: true,                    // write x into it; default: only return it
});
```

It is a numeric search of at most 100 steps (`maxSteps`) that ends when the result is within a billionth of the size of the goal (`tolerance`): it can find another solution than the one you expect, or none, and then `found` is false and `x` the closest.

**Data tables** give a formula's result for a list of values, or for two. The values are in a row, a column or both, and the formula where they meet; a table with values in a column only has its formulas in the row above. The results are one formula, `=TABLE(row_input, column_input)`, that [spills](#dynamic-arrays): it computes the sheet again with each value in the input cell. `insertDataTable(range, { row, col })` writes it. The input cells have to be on the table's own sheet and outside it.

**Scenarios** are named sets of values for up to 32 cells, such as a best and a worst case. The manager (Scenarios…) adds, changes and deletes them, Show writes one's values into the cells as one undo step, and Summary makes a new sheet that compares them with what up to 32 result cells give in each. The summary holds values, not formulas, so it does not follow later changes. A sheet has at most 251 scenarios; they are stored in the workbook and shared with co-editors.

`scenario-change` (`{ list: 'scenarios', sheet, source }`) and the cancelable `before-scenario-change` (`{ action: 'create' | 'change' | 'remove', sheet, id?, name }`) report changes to scenarios. The cells a goal seek, a data table or a scenario fills are reported like any others.

### Saving and loading workbooks

`getWorkbook()` gives the whole workbook as plain data to store (`JSON.stringify()` it), and `loadWorkbook()` puts it back:

```js
const saved = JSON.stringify(sheet.getWorkbook());
// ... later, in this grid or another one
sheet.loadWorkbook(JSON.parse(saved));
```

A workbook (`Workbook`) is `{ format: 'y11n-workbook', version, sheets, names?, protection?, calcLocale?, meta? }` (`calcLocale`: the [calculation locale](#localisation-primitives), absent for en-US). Each sheet (`WorkbookSheet`) has its `id` (the stable sheet id), `name`, `rows`, `cols`, `cells` and, when set, `frozenRows`, `frozenCols`, `colWidths` and `rowHeights` (px by index; only heights set by hand), `defaultColWidth`, `defaultRowHeight`, `hiddenRows`, `hiddenCols` (lists of `[from, to]`), `filter` (`{ range, columns }`), `conditionalFormats`, `protection`, `local` and `meta`. `cells` holds what was typed or set, by `"row:col"` key: `{ rawValue, format?, readOnly?, unlocked? }`. Names refer to sheets by id (`{ name, refersTo, sheet }`, `sheet: null` for a name based on no sheet), so they survive renames. Computed values are never stored: no `displayValue`, no spilled values, no `spill` or `array`. Neither are the selection, scroll positions, which sheet is shown, which rows a filter hides (worked out again on load), or how tall wrapped text makes a row. `meta`, on the workbook and on each sheet, is yours: any JSON object up to 64 KB, saved and loaded as it is.

A sheet can also have `tables`, `merges`, `pivots`, `charts`, `sparklines`, `slicers`, `validations`, `comments` and `scenarios`: lists of what `getTables()` (without the column names, which are the header cells), `getCharts()` and the other getters give, and per pivot table its cell, name, formats and style (its formula is in `cells`). `merges` is `[{ id, range }]`, and `slicers` don't say what is chosen, which is the filter's. With more than one filter on a sheet, those of tables are in `tableFilters` (`[{ table, columns }]`).

**Versions.** `version` is the oldest one that can hold what the workbook has, so a workbook that uses nothing new is stored as before and older releases can read it:

| `version` | Release | For |
|-----------|---------|-----|
| 1 | 2.0 | Everything not listed below |
| 2 | 2.3 | Tables, pivot tables, charts, sparklines |
| 3 | 2.4 | Merged cells, slicers, data validation, comments, scenarios, row heights, default sizes, hidden rows and columns, `tableFilters`, borders, fonts, indents, number format codes, font sizes outside 6 to 96, `allowComments` |

A release refuses a workbook of a newer version instead of losing part of it. Where several releases share stored workbooks, update them all before users make use of what is new.

**Loading** checks the workbook first (`parseWorkbook()`, below) and throws a `WorkbookError` without changing anything when it isn't valid. Then an edit in progress is discarded, open dialogs close, every sheet is replaced, formulas are computed once, filters hide their rows again, the first sheet is shown and the undo history starts afresh. It fires `workbook-load` (`{ sheets, activeSheet }`). It returns `false`, and does nothing, while a paste is in progress. Options:

| Option | Description |
|--------|-------------|
| `sheetCells` | Cells by sheet id (`GridData`, or the `cells` form), used instead of the stored ones: the cells of local sheets |
| `preserveView` | Keep the sheet shown, and each sheet's selection and scroll position, for sheets that are still there |
| `preserveHistory` | Keep the undo history of sheets that are still there |
| `preserveEdit` | Keep an open edit and the text in the formula bar, if their cell is still there |
| `limits` | Bounds for the check, see below |

**Local sheets** hold data your app fetches for each viewer (rows from your own database, say): add one with `addSheet(name, { local: true })` (or `local: true` in the workbook). `getWorkbook()` never stores its cells, so the saved workbook has the sheet, its formats and its `meta` (where you can keep what to fetch) but not the rows; give them to `loadWorkbook(workbook, { sheetCells: { [id]: data } })`, or later to `replaceSheetData(id, data)`. Their content is never sent to co-editors. `getWorkbook({ omitCells: [id, ...] })` leaves out the cells of further sheets.

**Checking untrusted workbooks.** `parseWorkbook(json, limits?)` (also in `y11n-spreadsheet/engine`) returns a clean copy of a workbook from anywhere: unknown fields are dropped, every known one is checked, and anything wrong throws a `WorkbookError` whose `problems` list each one with its path (`sheets[0].cells["4:2"].format.decimals`). Sheet names follow the [sheet name rules](#multiple-sheets), ids are 1 to 64 letters, digits, `_` and `-`, colours must be CSS colour values (`#rgb`, `#rrggbb`, `rgb()`, `hsl()` or a name), `decimals` 0 to 20, `fontSize` 1 to 545, `indent` 0 to 15, a font family at most 128 characters of letters, digits, spaces, `-`, `,` and quotes, a number format code one that can be read and has at most 255 characters, a currency symbol at most 8 characters, a date pattern at most 64, and conditional formats are checked like `addConditionalFormat()` does. Default limits (`DEFAULT_WORKBOOK_LIMITS`, each can be changed through `limits`): 64 sheets, sizes up to 1,048,576 rows and 16,384 columns, 250,000 stored cells per sheet and 1,000,000 in all, 32,767 characters per value and 32,768 per formula (four times what can be entered, see below), 10,000 names, 1,000 conditional formats per sheet, 40,000 of each kind of object per sheet, 64 KB of `meta`. A workbook of a newer `version` than this release reads is refused; older ones are brought up to date by `migrateWorkbook()`.

**What the grid takes can be loaded.** Whatever a user or your code puts into a grid, `parseWorkbook()` and `parseOperations()` accept what `getWorkbook()` and the `operation` event then give. A text of more than 32,767 characters or a formula of more than 8,192 is refused before it is stored: the inline editor stays open and says why, a paste or fill leaves those cells out and counts them in its announcement, and so does a value a `before-change` listener wrote. The methods throw a `RangeError` and change nothing: `setData()`, `setSheetData()`, `setSheetsData()`, `addSheet()`, `fromCSV()`, `setSheetMeta()`, `defineName()`, `setNames()`, `setFilter()`, `setColumnWidths()` and those for formats and conditional formats, for texts, formats, sizes, ids, names and `meta` outside the default limits, cells outside a sheet's largest size, and keys that aren't `"row:col"`. The `data` property can't throw where it is assigned: it logs an error and keeps the previous cells. Methods that take whole sheets, all names or conditional formats accept formulas of up to 32,768 characters, since a grid can hold them: a formula of 8,192 characters grows when inserted rows or columns, or a sort, make its references longer (`A9` to `A10`), and it is kept and computed. Renaming a sheet, a name, a table or a column, and turning a table into plain cells, are refused when a formula would get longer than 8,192 characters by it. A co-editor's change can't be refused: such a formula then keeps the old name on every replica, and shows an error. A formula from your code that would grow past 32,768 characters becomes `=#REF!`. How many cells a workbook has is not checked, as you can raise that limit.

A sheet's `protection`, its cells' `unlocked` and the workbook's `protection.structure` are loaded into the grid and saved from it: loading protects those sheets (see [Sheet protection](#sheet-protection)) and sets `structureProtected`.

A workbook has at most 64 sheets, the limit `parseWorkbook()` checks: `addSheet()` throws a `RangeError` past it, and the user's Add Sheet is refused with an announcement. A co-editor's `addSheet` operation is applied as it comes (`applyRemote()` never refuses what every replica must apply), so a collaborating host that enforces the limit does so where it sequences operations.

### Saving as the user works

A host that saves the workbook while the user edits it (a document that autosaves):

- **What changed.** Listen to `operation` (every change to what `getWorkbook()` stores: edits, paste, fill, formats, rows and columns, sorts, sizes, hidden rows and columns, frozen panes, conditional formats, tables, merged cells, charts, slicers, validation, comments, sheets, names, undo and redo), `filter-change` and `protection-change` (stored too, but not operations). Skip `source: 'programmatic'` (`transaction.source` for `operation`): those are your own calls.
- **When to read it.** A paste whose clipboard read has not resolved, a cut whose clipboard write has not, and a paste, fill or clear of more than 500 cells applied over several frames are not finished: `busy` is true, and `getWorkbook()` can hold half of the change. `await sheet.settle()` before each `getWorkbook()`; it resolves once `busy` is false and the grid has fired the change's events. Where you cannot wait (`pagehide`), skip the save while `busy`.
- **Formula batches.** New formulas run during recalculation after the batch is in place. A multi-frame paste or fill containing formulas keeps the previous values visible until its final frame. The `recalculate` event can include newly written formula cells and fires before the batch’s `selection-change`. Both listeners see the final selection and results.
- **Before making it read-only.** Setting `readOnly` discards an open edit. A blur commits one (or discards a value the cell rejects), except while the user is picking a reference with the pointer or on another sheet. Call `commitEdit()` first: it ends the pick and commits as a blur would. While a large paste is still being applied it leaves the edit open instead (the write would be refused), so the order is `commitEdit()`, `await settle()`, `commitEdit()` again, then `readOnly`. (A formula bar draft is committed when the bar loses the focus, which a click on your button already caused. One left while a large paste is still being applied is refused, as any write then is, and the bar shows the cell's value again.) `cancelGestures()` ends a drag still in progress (a column resize commits on `pointerup`, which may come after your read-only switch). Filters and column widths still work in read-only mode.
- **Untrusted workbooks.** Set `calc-budget` (`1000` is a good start) when the workbook comes from someone other than the reader. A load or recalculation that runs out of it finishes with `#BUSY!` in every formula it had not finished, announces it, and computes those again with the next change; conditional-format formulas get one budget per render, and a rule that runs out of it does not apply to the cells left (they are evaluated again in the next render). The same budget applies when pasting costly formulas. The budget is checked before every cell and inside formulas, not inside one built-in call, so a single cell can overrun it by one call. What a budget leaves unfinished is provisional until the next change recomputes everything: a formula reading a `#BUSY!` cell sees an error (`ISERROR` is TRUE), and a filter loaded with the workbook hid its rows by those values (reapply it). Independently of the budget, a range read larger than 10 million cells is `#NUM!` (as a `SEQUENCE` that large is; a whole-column input that large counts as growing without end, `#SPILL!`, even where `TAKE` would have cut it short), an array that would spill over more than 250,000 cells is `#SPILL!` (every spilled cell is written into the sheet, which no deadline can interrupt), frozen rows and columns past the viewport are not rendered, and filters are evaluated in time bounded by the rows plus the stored cells (a filter over a full-height sheet costs some tens of milliseconds to load, so a workbook of many such sheets can take seconds).

### Excel files

`y11n-spreadsheet/xlsx` turns `.xlsx` files into workbooks and back. It is an entry of its own, so only a page that uses it loads it; reading and writing are each loaded when first called.

```js
import { readXlsx, writeXlsx, XlsxError } from 'y11n-spreadsheet/xlsx';

// Open: input is a File, an ArrayBuffer or a Uint8Array
try {
  const { workbook, activeSheet, report } = await readXlsx(input.files[0], { locale: sheet.locale });
  sheet.loadWorkbook(workbook);
  sheet.activeSheet = activeSheet;
  showList(report.filter((entry) => entry.severity !== 'info').map((entry) => entry.message));
} catch (error) {
  if (!(error instanceof XlsxError)) throw error;
  showError(error.message);        // "This file is protected with a password. Remove the password in Excel first"
}

// Save
const { bytes, report } = await writeXlsx(sheet.getWorkbook(), { activeSheet: sheet.activeSheet });
const file = new Blob([bytes], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
```

**What is carried** both ways: values and formulas, custom number formats, fonts, fills, borders, alignment, merged cells, column widths and row heights, hidden rows and columns, frozen panes, tables with their styles and totals, filters, conditional formats, data validation, comments, charts, sparklines, slicers on tables, defined names, protection, data tables and scenarios.

**What is not** is listed in `report`, for the person who chose the file. Each entry is `{ code, severity, sheet?, cells?, count, characters?, message }`: `severity` is `lost`, `changed` or `info`, `cells` the first hundred, `characters` how many are missing from texts that were too long, and `message` a sentence in the language of `locale`. Among what a file loses here:

- images, shapes, text boxes, form controls, macros, data connections and the data model; print setup, headers and footers; zoom and other view options; the title and other properties of the document
- links (their text stays), text with parts in different formats (it becomes plain), superscript, rotated and justified text, shrinking to fit, diagonal borders, gradients
- formulas that read other files or ask other programs (`CUBEVALUE`, `RTD`, `WEBSERVICE`), and `GETPIVOTDATA` on a pivot table of the file, which become their last values, and array formulas over a fixed range, which spill
- pivot tables, which become their values, with their slicers; timelines; the grouping of rows and columns; sheets without cells, such as chart sheets
- passwords of protected sheets (what they protect is protected without one), and what the protection allows other than filtering and comments
- names that belong to one sheet, which belong to the workbook, and hidden sheets, which are shown (`hiddenSheets: 'skip'` leaves them out)

In the other direction:

- cells with several values become text, and formulas with functions Excel doesn't have (`HAS`, `FLATTEN`, your own) become their values
- a pivot table is written as its `GROUPBY` or `PIVOTBY` formula, which needs a version of Excel that has these functions; its name, some of its number formats and slicers on it are lost
- a chart, sparklines or a rule that goes by a table, a name or a formula refers to cells in the file, so it no longer grows with the table; labels of conditional formats are lost
- sheets, defined names and tables whose names Excel refuses or keeps for itself get another one: `R` becomes `_R`, `Print_Area` `_Print_Area`, and a sheet `History` becomes `History_`
- a formula with more or fewer arguments than Excel's function takes becomes its value, as Excel would drop it
- `readOnly` cells are only locked where the sheet is protected, and `meta` and the cells of local sheets are not written

Not reported: what a chart leaves to `'auto'` comes back as the choice that was made for it, and the author in a file's properties is not read.

**Filters.** A filter by a condition, by the largest values or by dates becomes the list of values it selects (`filter-criteria`). Which these are goes by what formulas give here, not by the values the file has for them: openpyxl writes none and XlsxWriter writes 0. So a file with a filter over formulas is computed when it is read. Where that would take more than a tenth of `limits.time` or `limits.work`, the file's own values are used (`filter-values`). A row the file shows can be hidden here, when its filter doesn't select it (`filter-rows`); a row it hides for no reason a filter gives is hidden by hand. Filters by color or icon, those that can't be read, and those that by the file's own values can't have hidden its rows (a list of numbers written as in another language) keep the rows the file shows.

**Dates and widths.** Files that count days from 1904 are converted, but only numbers whose format shows a day are known to be dates. A number in a formula, or in a criterion such as `">43831"`, that may be one is left as it is and reported (`date-formulas`). Dates before 1 March 1900 show one day earlier than in Excel (`dates-1900`), which counts a 29 February 1900. In a file that gives no default column width, columns are 64 px wide, as in Excel.

**What the file keeps for `readXlsx()`.** A file written here has a part of its own that Excel doesn't show, with the ids of sheets and of what is on them, and `calcLocale`. Nothing a person wrote is in it, nor anything made from it such as a hash, which could give a deleted value away. Reading finds each thing again by where it is and in which order (comments by their ids in the file); what was moved or added in Excel can get a new id or another one's. Everything else the format has no place for is lost and in the report, or is as Excel has it: a sheet is as large as what is on it needs, a `local` sheet comes back as an ordinary one, rows hidden by hand that a filter hides too count as the filter's, and a pivot table takes its number formats from its cells.

`keepDetails: true` also stores all that, and the objects of each sheet as they were (charts, sparklines, conditional formats, merged cells, validation rules, slicers, scenarios, comments, pivot tables), so that `readXlsx()` gives them back exactly. The report still says what Excel won't have. Two things to know before you use it:

- **The texts in it stay in the file after someone deletes them in Excel**: titles, lists of allowed values, labels, scenarios. Anyone who looks inside the file can read them. Don't set it for files you pass on.
- The objects come back only on a sheet whose parts are still byte for byte as they were written, which a hash of them tells; it is only there with this option. A program that saves the file writes them anew, so this is for storing and moving files, not for a round trip through Excel. It has no effect when a name had to be changed (`renamed`); the report then has `details-not-kept`.

<details>
<summary>All report codes</summary>

`W` marks those only `writeXlsx()` gives, `RW` those of both functions; the others come from `readXlsx()`.

| Severity | Codes |
|----------|-------|
| `lost` | `font-effects`, `hyperlinks`, `comments`, `validations` RW, `blank-cells`, `sheets-skipped`, `other-sheets`, `sheet-passwords`, `local-sheets` W, `details-not-kept` W, `names` RW, `tables`, `filters` RW, `conditional-formats` RW, `charts` RW, `sparklines` RW, `slicers` RW, `scenarios` RW, `images`, `shapes`, `controls`, `macros`, `queries`, `custom-data`, `unknown` |
| `changed` | `number-formats` RW, `borders`, `font-family` RW, `font-size`, `fills`, `colors` RW, `alignment`, `rich-text`, `long-text` RW, `comment-details` RW, `merges` RW, `validation-details` RW, `hidden-formulas`, `rich-values`, `error-values` RW, `cell-lists` W, `read-only-cells` W, `unknown-functions`, `own-functions` W, `unsupported-formulas` RW, `external-links`, `pivot-formulas`, `range-values`, `data-tables` RW, `iteration`, `date-formulas`, `dates-1900` RW, `row-heights` RW, `hidden-rows`, `hidden-columns`, `column-styles`, `column-widths` RW, `outline`, `hidden-sheets`, `sheet-names`, `protection-options`, `name-scopes`, `renamed` W, `table-headers` RW, `filter-criteria`, `filter-rows`, `filter-values`, `conditional-details` RW, `chart-details` RW, `sparkline-details`, `pivot-tables`, `pivot-details` W, `fixed-sources` W, `slicer-details` RW |
| `info` | `notes`, `array-formulas`, `dates-1904`, `view-options`, `print-setup`, `protection-comments` W, `host-data` W, `table-styles`, `sort-state`, `scenario-details` RW, `properties` |
</details>

| Option | For | |
|--------|-----|---|
| `locale` | both | The language of the report and of errors |
| `signal`, `onProgress` | both | An `AbortSignal` to stop it, and a function that gets how much is done, 0 to 1 |
| `limits` | both | Bounds, as for `parseWorkbook()`, with `memory`, `work` and `time` (see below); reading adds `entries` (10,000 files in the archive), `unpackedBytes` (256 MB) and `ratio` (500) |
| `functions` | both | Reading: the names of functions you register, which are not reported as unknown then. Writing: the functions, to compute their values |
| `unknownFunctions` | reading | `keep` (default) keeps formulas with functions this engine doesn't have, their own or those of a name they use, showing `#NAME?`; `values` takes the file's values for them. `HYPERLINK()` is one of them: with `keep`, a filter on a column of links leaves out rows the file shows (`filter-rows`), with `values` it doesn't |
| `hiddenSheets` | reading | `include` (default) or `skip` |
| `activeSheet` | writing | The sheet shown when the file is opened |
| `keepDetails` | writing | `true` stores objects a second time, for reading the file back (see above). Default: `false` |
| `sheetCells`, `now` | writing | As for `HeadlessWorkbook.load()`: the workbook is computed first, so that programs that don't calculate show its values |

An `XlsxError` has a `code`: `not-a-zip`, `not-xlsx`, `xls`, `xlsb`, `encrypted`, `damaged`, `too-large` or `invalid-workbook`. With `too-large`, `limit` says which of the `limits` it is and how large (`{ name: 'cells', most: 1000000 }`), when it is one of them, and so does the message.

The converter works in slices of about 20 ms, so that a page stays usable, and stops between them when `signal` is aborted. Computing the workbook is one step, in which `signal` is not heard: before it is written, and when a file is read that has a filter over formulas, there for a tenth of `limits.time` at most. `limits.time` ends that step too, a second or two late at most, unless a function of your own (`functions`) goes on for longer. It needs no DOM: for files of many thousand cells use a worker.

**Files from strangers.** A file of a few kB can say that it has a million rules on a million cells. Besides the bounds on what a workbook can have, `limits` therefore has three on what reading or writing may cost:

- `memory`, in bytes (700 million), for which a JavaScript heap of 1 GB is enough. The process itself can be larger than its heap, so in a container of 1 GB, and on smaller machines, give less.
- `work`, in steps of something like 0.1 µs (2 billion). It is generous, so that workbooks that take long to compute are not refused.
- `time`, in milliseconds (60,000): how long the converter itself runs, without the turns it gives to others. `0` or `Infinity` switches it off. A server that opens files from strangers should set it lower: a file made for it can use all of that time.

The first two are counted alike on every machine, the third depends on its speed: a file near it can be read on one and not on another. A file over one of them is `too-large`. Writing takes about 1 kB for each formula, so a workbook with more than some 300,000 formulas needs more `memory` than the default, and a program that has it.

The counts are estimates, and running out of memory can't be caught. So a server, or a page that can't afford to hang, reads files from strangers in a worker it can end. That is the last line of defence, and nothing in the converter replaces it:

```js
// read-worker.js
import { parentPort, workerData } from 'node:worker_threads';
import { readXlsx } from 'y11n-spreadsheet/xlsx';

const { workbook, report } = await readXlsx(workerData, { limits: { memory: 300e6 } });
parentPort.postMessage({ workbook, report });
```

```js
import { Worker } from 'node:worker_threads';

function readFromStranger(bytes, ms = 60_000) {
  return new Promise((resolve, reject) => {
    const worker = new Worker(new URL('./read-worker.js', import.meta.url), {
      workerData: bytes,
      resourceLimits: { maxOldGenerationSizeMb: 500 },
    });
    const timer = setTimeout(() => {
      worker.terminate();
      reject(new Error('This file takes too long'));
    }, ms);
    worker.once('message', resolve);
    worker.once('error', reject);      // an XlsxError, or out of memory
    worker.once('exit', () => { clearTimeout(timer); reject(new Error('This file could not be read')); });
  });
}
```

In a browser it is a `new Worker(url, { type: 'module' })` and the same `terminate()`.

Files were checked with openpyxl and LibreOffice, not with Excel itself (see [Known limits](#known-limits)).

### Cell formats

| Property | Type | Description |
|----------|------|-------------|
| `bold`, `italic`, `underline`, `strikethrough` | `boolean` | Text styling |
| `textColor`, `backgroundColor` | `string` | CSS colors: `#rgb`, `#rrggbb` (with or without opacity), `rgb()`, `hsl()` or a name |
| `textAlign` | `'left' \| 'center' \| 'right'` | Horizontal alignment |
| `verticalAlign` | `'top' \| 'middle' \| 'bottom'` | Vertical alignment (default middle) |
| `wrap` | `boolean` | Wrap text instead of truncating it. The row grows with it (see [Row heights](#row-heights)) |
| `indent` | `number` | Steps from the edge the text is aligned to, 0 to 15 |
| `fontFamily` | `string` | Font names, as in CSS (`"Times New Roman", serif`). A font a reader's device doesn't have is replaced |
| `fontSize` | `number` | Font size in px, 1 to 545 |
| `borders` | `CellBorders` | `{ top?, right?, bottom?, left? }`, each `{ style, color? }` with `style` one of `thin`, `medium`, `thick`, `dashed`, `dotted`, `double`, `hair` |
| `numberFormat` | `NumberFormatOptions` | `{ type: 'number' \| 'currency' \| 'percent' \| 'scientific' \| 'date' \| 'custom', decimals?, currencySymbol?, thousandsSep?, datePattern?, code? }` |

The `date` type renders date serial numbers (as returned by `DATE`, `TODAY`, `NOW`) using `datePattern` (default `YYYY-MM-DD`; tokens `YYYY YY MM M DD D HH H mm ss`). Times are rounded to the second, with or without seconds in the format, as `HOUR` and `MINUTE` do.

**Number format codes.** The `custom` type takes a code as Excel writes it, in its en-US form and at most 255 characters:

| Code | Value | Shown |
|------|-------|-------|
| `#,##0.00;[Red](#,##0.00)` | `-1234.5` | `(1,234.50)`, in red |
| `0.0,,"M"` | `1234567` | `1.2M` |
| `[h]:mm` | `1.5` | `36:00` |
| `h:mm AM/PM` | `0.75` | `6:00 PM` |
| `# ?/?` | `2.25` | `2 1/4` |
| `[<10]"low";0` | `5` | `low` |

Supported are up to four sections (positive, negative, zero, text), conditions, the eight color names and `[Color 1]` to `[Color 56]`, thousands separators and scaling, percent, scientific notation, fractions, dates and times with elapsed hours, minutes and seconds, text in quotes, `_x` and `*x`. `[$€-407]` shows the symbol; month and day names are in the section's language when that locale is registered (`tr-TR`, or one added with `defineLocale()`), else in the reader's. A code that can't be read shows the plain number; `formatCodeProblem(code)` says what is wrong and where. TEXT uses the same codes.

A color in a code wins over the cell's text color and is darkened or lightened until it has a contrast of 4.5:1 with the cell's background. A negative number whose code shows it only by color or brackets is read as "minus 5" by screen readers.

**Numbers that don't fit.** A number without a number format is rounded to its column's width, then shown in scientific notation, and one with a number format becomes `####`, as in Excel. Screen readers, the cell's tooltip, the formula bar and copies have the whole number. `overflow-numbers="clip"` cuts its text off instead.

**Borders.** A line between two cells belongs to both. Either may have it; where they differ, the heavier line is drawn, then the darker one. `setCellFormat()` and `setRangeFormat()` change borders side by side, and `null` removes one. `setSelectionBorders()` draws what users choose from the toolbar's Borders menu, on both sides of each line. When cells are sorted their other formats move with them and the borders stay.

**The Format cells dialog.** Ctrl+1, More formats… in the toolbar's number formats, or Format cells… in the [cell menu](#cell-menu) opens a dialog with the tabs Number (with a sample of the active cell and a field for the code), Alignment, Font, Border, Fill and Protection. It starts with what the selected cells have in common and changes only what was touched, as one undo step; locking and unlocking cells is not undoable. The Font and Fill tabs show the contrast of text and background.

**What is refused.** `setCellFormat()`, `setRangeFormat()`, `formatSelection()` and `setSelectionBorders()` throw a `RangeError` for a value the table above doesn't allow, a format code that can't be read, a length or number outside the [limits of a workbook](#saving-and-loading-workbooks) and cells outside the sheet, and then change nothing.

Changes a user makes to formats fire the cancelable `before-format-change` first, with the detail of `format-change` (`borders` and `unlocked` are there when they are part of the change).

### Toolbar

`<y11n-toolbar>` is an optional element with buttons for what the grid can do. It is separate from the grid, so it goes wherever your layout wants it. Point it at a grid and it wires itself: its controls show the format of the selected cells, follow undo, the filter, frozen panes and read-only mode, and act on the selection.

```html
<y11n-toolbar for="sheet"></y11n-toolbar>
<y11n-spreadsheet id="sheet"></y11n-spreadsheet>
```

```js
toolbar.target = sheet; // from script, instead of the for attribute
```

**Choosing the controls.** `items` lists the controls to show, in order: names of items, names of groups, and `|` for a separator. Without it the toolbar shows everything.

```html
<y11n-toolbar for="sheet" items="history | bold italic textColor | sortAscending filter"></y11n-toolbar>
```

```js
toolbar.items = 'history | bold italic textColor | sortAscending filter';
toolbar.items = ['history', '|', 'bold', 'italic'];              // an array works too, and is type-checked
toolbar.items = TOOLBAR_ITEMS.filter((item) => item !== 'paste'); // everything but
```

| Group | Items |
|-------|-------|
| `history` | `undo`, `redo` |
| `clipboard` | `cut`, `copy`, `paste`, `pasteSpecial` |
| `font` | `bold`, `italic`, `underline`, `strikethrough`, `fontFamily`, `fontSize`, `textColor`, `backgroundColor`, `borders` (a button that draws the last borders again, and a menu of the others) |
| `alignment` | `textAlign` (left, center, right), `verticalAlign` (top, middle, bottom), `wrap`, `merge` (a menu: merge and center, merge, merge across, unmerge) |
| `number` | `numberFormat` (General, Number, Currency, Percent, Scientific, Date, and More formats…, which opens the Format cells dialog), `decreaseDecimals`, `increaseDecimals` |
| `styles` | `conditionalFormat` (a menu), `clearFormat` |
| `cells` | `insert` (a menu: row above / below, column left / right), `delete` (a menu: row, column), `autoFit` |
| `data` | `sortAscending`, `sortDescending`, `filter`, `reapplyFilter`, `list`, `autoSum`, `validation` (its dialog), `whatIf` (a menu: goal seek, data table, scenarios) |
| `objects` | `table`, `pivotTable`, `chart`, `sparklines` (each opens its dialog: to insert one, or to change the one the active cell is in), `slicer` (its dialog), `comments` (the list of all comments) |
| `view` | `freeze` (a menu: up to the active cell, first row, first column, unfreeze), `find`, `names` |

A group name is a group of its own, with a separator on each side. An unknown name is skipped with a console warning. `TOOLBAR_GROUPS` and `TOOLBAR_ITEMS` hold these names.

| Property | Attribute | Type | Default | Description |
|----------|-----------|------|---------|-------------|
| `target` | - | `Y11nSpreadsheet \| null` | `null` | The grid to act on and to follow |
| `htmlFor` | `for` | `string` | `''` | The id of that grid, looked up in the toolbar's document or shadow root. The grid may be added later or replaced by another with the same id. `target` wins |
| `items` | `items` | `string \| ToolbarItemSpec[] \| null` | `null` | The controls to show; null for all of them |
| `label` | `label` | `string` | `'Spreadsheet toolbar'` | The toolbar's accessible name. Give each toolbar its own when a page has several |
| `readOnly` | `read-only` | `boolean` | `false` | Disables the controls that change cells |

With a target, the toolbar sets the properties below itself. Without one it shows what they say, so it can be wired by hand: `bold`, `italic`, `underline`, `strikethrough`, `textColor`, `backgroundColor`, `textAlign`, `verticalAlign`, `wrap`, `fontFamily`, `fontSize`, `numberFormat` (as in a [cell format](#cell-formats)), `canUndo`, `canRedo` (both default to true), `filtered` and `frozen`.

**Events.** Every control fires an event before it acts, and `preventDefault()` stops it, so your code can step in. Without a target the events are all the toolbar does.

| Event | Detail | Fired by |
|-------|--------|----------|
| `format-action` | `{ action, value }` | The formatting controls (the color controls when a color is chosen, not while the picker is dragged). `action` is `bold`, `italic`, `underline`, `strikethrough` (`value`: the new state), `textColor`, `backgroundColor`, `textAlign`, `verticalAlign`, `wrap`, `fontFamily`, `fontSize`, `numberFormat` (`value`: the new value, so `{ [action]: value }` is a cell format; no `numberFormat` value means General), `borders` (`value`: a preset, as for `setSelectionBorders()`) or `clearFormat` |
| `conditional-format-action` | `{ action }` | The Conditional formatting menu: `duplicates`, `unique`, `aboveAverage`, `belowAverage`, `top10`, `bottom10`, `colorScale`, `dataBar`, `iconSet`, `clear` or `manage` |
| `toolbar-action` | `{ action, tab? }` | Everything else: `undo`, `redo`, `cut`, `copy`, `paste`, `pasteSpecial`, `decreaseDecimals`, `increaseDecimals`, `insertRowAbove`, `insertRowBelow`, `insertColumnLeft`, `insertColumnRight`, `deleteRow`, `deleteColumn`, `autoFit`, `sortAscending`, `sortDescending`, `filter`, `reapplyFilter`, `list`, `autoSum`, `validation`, `whatIf`, `mergeCenter`, `mergeCells`, `mergeAcross`, `unmerge`, `table`, `pivotTable`, `chart`, `sparklines`, `slicer`, `comments`, `formatCells` (`tab`: the tab of the dialog), `freeze`, `freezeFirstRow`, `freezeFirstColumn`, `unfreeze`, `find` or `names` |

```js
// Paste values only, whatever was copied
toolbar.addEventListener('toolbar-action', (e) => {
  if (e.detail.action !== 'paste') return;
  e.preventDefault();
  sheet.paste({ mode: 'values' });
});
```

What the toolbar does with a target is all public API: `toggleFormat()`, `formatSelection()`, `setSelectionBorders()` and `clearSelectionFormat()` for `format-action`; `applyConditionalFormatPreset()`, `clearSelectionConditionalFormats()` and `openConditionalFormatManager()` for `conditional-format-action`; and for `toolbar-action` the methods listed under "The selection, and what a user does to it" in [Methods](#methods), plus `sortSelection()`, `toggleFilter()`, `paste()`, `openPasteSpecial()`, `openFormatDialog()`, `openValidationDialog()`, `mergeSelection()`, `unmergeSelection()`, `openSlicerDialog()`, `openAllComments()`, `openDataMenu('whatIf')`, `openFind()` and `openNameManager()`. So a toolbar button does exactly what the keyboard shortcut in its tooltip does, with the same checks, cancelable events and announcements. It reads the grid's state with `getSelectionFormat()`, `canUndo`, `canRedo`, `getFilter()`, `frozenRows`, `frozenCols`, `readOnly` and `isCommandAllowed()`.

**Read-only.** In read-only mode the controls that change cells are disabled. Copy, Fit column width, Filter, Reapply filter, What-if, Comments, Freeze panes, Find and the name manager stay available, as they do in a read-only grid. On a [protected sheet](#sheet-protection) the toolbar disables what the grid's `isCommandAllowed()` refuses: Insert, Delete and Conditional formatting always, the controls that change cells while the selection has no unlocked cell, Filter when the protection does not allow it, and Undo or Redo when the step is refused.

**Keyboard.** The toolbar is one Tab stop. Left and Right move between its controls (wrapping around), Home and End go to the first and last. Tab leaves it, and Shift+Tab comes back to the control it was left on. Down or Up on a menu button opens its menu at the first or last item; in a menu, Up and Down move, Enter chooses, Escape closes it and returns to the button. The buttons' tooltips name the grid's keyboard shortcut for the same action. A control used from the keyboard (or by a screen reader) keeps the focus after it acts, so Bold and then Italic, or Undo several times, work; a control that becomes disabled while it has the focus (Undo after the last step) hands it to its neighbor, and a dialog opened this way returns the focus to its button when it closes.

**Mouse.** A click on a button, on a disabled control or on the toolbar between the controls does not move the keyboard focus: it stays in the grid, so you can click Bold and go on typing. A select or color control needs the focus to open and gives it back to the grid once a value is chosen. A disabled control still shows its tooltip, so a greyed-out icon can be identified. A menu opened with the mouse takes the focus only when Down or Up is pressed; Escape closes it, and so does any other key, which goes to the grid as usual. A click while a cell is being edited commits the edit first; if the edit is a formula kept open on another sheet, the click only ends the edit.

**Theming.** The toolbar is outside the grid's shadow DOM, so it takes its own custom properties: set the ones it shares with the grid (`--ls-font-family`, `--ls-text-color`, `--ls-border-color`, `--ls-focus-ring`) on both elements or on a common ancestor, and see `--ls-toolbar-*` under [Theming](#theming).

### Events

```js
// Single cell edited
sheet.addEventListener('cell-change', (e) => {
  console.log(e.detail.cellId, e.detail.value, e.detail.oldValue);
});

// Selection moved
sheet.addEventListener('selection-change', (e) => {
  console.log(e.detail.range); // { start: { row, col }, end: { row, col } }
});

// Undo or redo became available or stopped being available, or new data started a fresh history
sheet.addEventListener('history-change', (e) => {
  undoButton.disabled = !e.detail.canUndo;
  redoButton.disabled = !e.detail.canRedo;
});

// Bulk operation (paste, cut, clear, fill, import, row/column insert/delete, sort, undo, redo)
sheet.addEventListener('data-change', (e) => {
  console.log(e.detail.updates, e.detail.source, e.detail.operation);
});

// Rows/columns were inserted or deleted (also on undo/redo)
sheet.addEventListener('structure-change', (e) => {
  const { axis, kind, index, count, source } = e.detail; // e.g. 'row', 'insert', 2, 1, 'user'
});

// Column widths changed (also on undo/redo, and when widths move with inserted/deleted columns)
sheet.addEventListener('column-resize', (e) => {
  const { columns, source } = e.detail; // columns: [{ col, width }]
  localStorage.setItem('widths', JSON.stringify(sheet.getColumnWidths()));
});

// Row heights set by hand or the default height changed; null: the row fits its content again
sheet.addEventListener('row-resize', (e) => {
  const { rows, defaultHeight, source } = e.detail; // rows: [{ row, height }]
});

// Rows or columns were hidden or shown by hand
sheet.addEventListener('visibility-change', (e) => {
  const { axis, hidden, source } = e.detail; // axis: 'row' | 'col'; hidden: every hidden range of it, [[from, to], ...]
});

// A filter changed (also on undo/redo; range is null once it was removed; table: the id of the table it is on)
sheet.addEventListener('filter-change', (e) => {
  const { range, columns, hiddenRows, table, source } = e.detail; // columns: [{ col, values }]
});

// A range was sorted (also on undo/redo; on undo the detail describes the sort that was undone)
sheet.addEventListener('sort-change', (e) => {
  const { range, keys, hasHeader, source } = e.detail; // keys: [{ col, direction }]
});

// The conditional-format rules changed (also on undo/redo, and when rows/columns move them)
sheet.addEventListener('conditional-format-change', (e) => {
  const { rules, source } = e.detail; // all rules, in priority order
  localStorage.setItem('rules', JSON.stringify(rules));
});

// What is on a sheet beside its cells changed (also on undo/redo, and when rows/columns move it)
for (const type of ['table-change', 'pivot-change', 'chart-change', 'merge-change', 'slicer-change', 'validation-change', 'comment-change', 'scenario-change']) {
  sheet.addEventListener(type, (e) => {
    const { list, sheet: name, source } = e.detail; // list: 'tables' | 'merges' | 'pivots' | 'charts' | 'sparklines' | 'slicers' | 'validations' | 'comments' | 'scenarios'
  });
}

// Cells were turned into lists, or lists into text (Ctrl+J, convertToList(), convertListToText())
sheet.addEventListener('list-change', (e) => {
  const { cellIds, toList, source } = e.detail; // toList: false when lists became text
});

// Another sheet is shown (also when undo/redo shows the sheet it changes)
sheet.addEventListener('sheet-change', (e) => {
  const { sheet: name, previous, source } = e.detail; // sheet names
});

// A sheet was added, removed, renamed or moved
sheet.addEventListener('sheets-change', (e) => {
  const { sheets, kind, sheet: name, previous, source } = e.detail; // kind: 'add' | 'remove' | 'rename' | 'move'; previous: the old name of a renamed sheet
});

// A sheet's protection, its unlocked cells or the workbook's structure protection changed (always from code)
sheet.addEventListener('protection-change', (e) => {
  const { kind, sheet: name, protection, structureProtected } = e.detail; // kind: 'sheet' | 'cells' | 'structure'
});

// The defined names changed: from code, by the user (Name Box, name manager), or when inserted or deleted rows/columns move their references
sheet.addEventListener('names-change', (e) => {
  const { names, source } = e.detail; // names: [{ name, refersTo, sheet }]
});

// loadWorkbook() replaced the workbook
sheet.addEventListener('workbook-load', (e) => {
  const { sheets, activeSheet } = e.detail; // sheets: [{ id, name, local? }]
});

// What a change did to the stored workbook, as operations another grid or a server can replay
// (every change by the user, undo, redo or code; not loads, protection, filters, local sheets' content or applyRemote())
sheet.addEventListener('operation', (e) => {
  const { transaction, inverse } = e.detail; // transaction: { id, ops, sequenced, source, applied }
  socket.send(JSON.stringify(transaction));
});

// This grid's user moved, selected, started or ended an edit, or showed another sheet (see Presence)
sheet.addEventListener('presence-change', (e) => {
  const { sheet: sheetId, activeCell, range, editing } = e.detail;
});

// The locale or strings property changed (a connected toolbar follows it)
sheet.addEventListener('locale-change', (e) => {
  console.log(e.detail.locale); // 'tr-TR', or null when unset
});
```

Events about changes carry a `source`: `'user'`, `'undo'`, `'redo'`, `'programmatic'`, or `'remote'` for a change `applyRemote()` applied.

### Validation and edit control

Rules that users make and that are stored with the workbook are described under [Data validation](#data-validation). This section is about control by your code, which nobody can change in the grid.

Use `validationRules` to offer a fixed set of choices or limit a number. For example, this grid accepts one status in A2:A100 and a quantity from 0.5 through 100 in B2:B100.

```js
const id = sheet.getSheetId(sheet.activeSheet);
sheet.validationRules = [
  {
    sheet: id,
    range: { start: { row: 1, col: 0 }, end: { row: 99, col: 0 } },
    type: 'list',
    values: ['Open', 'In progress', 'Done'],
  },
  {
    sheet: id,
    range: { start: { row: 1, col: 1 }, end: { row: 99, col: 1 } },
    type: 'number',
    min: 0.5,
    max: 100,
  },
];
```

The status bar and the active cell's announcement give the limits or the shortcut to hear the choices. On a choice cell, click the arrow or press **Alt+Down**. Use the arrow keys to browse, Enter or OK to accept one value, and Escape to cancel. Focus returns to the cell. **Alt+Shift+L** opens the same picker even on a filter header or a cell holding several values, where Alt+Down keeps its usual action.

- A `list` rule accepts one of the supplied non-blank strings. Pick a label, or type or paste it exactly, including case and decimal punctuation. Labels such as `0012` and `=2+2` use the same text formulas as [`literalCell`](#using-the-engine-on-a-server). Callbacks see the stored raw value. Assigning a rule throws `RangeError` if a label's stored value exceeds `DEFAULT_WORKBOOK_LIMITS.rawValueLength` or its quoted formula exceeds `DEFAULT_WORKBOOK_LIMITS.formulaLength`. For several items in one cell, see [Lists and arrays in cells](#lists-and-arrays-in-cells).
- A `number` rule needs a finite `min`, `max` or both. Bounds are inclusive and apply to the stored number, so `15%` typed with automatic formatting is checked as `0.15`. With `locale="tr-TR"`, type `1,5` for `1.5`. Formulas fail this check even if they return numbers.
- Rules use stable sheet IDs and fixed, zero-based addresses. They follow a sheet through renames and moves. Inserting or deleting rows and columns leaves the addresses unchanged. Assign a new array to change the rules or `[]` to remove them. Rules belong to the host and stay out of workbook JSON, undo history and collaboration transactions.

The grid skips locked cells first. For a changed, nonempty input, the **first matching rule** in array order runs before `validateCell`. A cell without one is checked by the [rule stored](#data-validation) for it instead. Only inputs that pass reach the callback; a warning that asks the user comes last, after everything that may refuse. Each can reject a value and trigger `validation-error`. The remaining changes go to `before-change`. Clearing a cell bypasses both validation steps. Programmatic writes, remote changes and undo/redo also bypass them.

Opening the inline editor or a dropdown fires the cancelable `cell-edit-start` event. Accepting a choice makes one undoable edit.

```js
// Lock individual cells: the user can't edit, clear, paste into, fill or format them
sheet.setData(new Map([
  ['0:0', { rawValue: 'Total', displayValue: 'Total', type: 'text', readOnly: true }],
]));

// Reject invalid input. Clearing a cell is never validated.
sheet.validateCell = (cellId, value) =>
  cellId.endsWith(':1') && isNaN(Number(value)) ? 'Quantity must be a number' : null;

sheet.addEventListener('validation-error', (e) => {
  console.log(e.detail.errors); // [{ cellId, value, message }]
});

// Veto or redirect editing
sheet.addEventListener('cell-edit-start', (e) => {
  if (e.detail.cellId === '0:3') e.preventDefault();
});

// Inspect, rewrite or cancel user changes before they are applied
sheet.addEventListener('before-change', (e) => {
  for (const change of e.detail.changes) change.value = change.value.trim();
  // e.detail.changes.splice(i, 1) skips a cell; e.preventDefault() cancels everything
});

// Veto keyboard row/column insertion or deletion
sheet.addEventListener('before-structure-change', (e) => {
  if (e.detail.kind === 'delete') e.preventDefault();
});

// Veto a user resize (border drag, Alt+Shift+Left/Right, auto-fit); same detail as column-resize
sheet.addEventListener('before-column-resize', (e) => {
  if (e.detail.columns.some(({ width }) => width < 40)) e.preventDefault();
});

// Veto a change of row heights, or of which rows and columns are hidden; same details as row-resize and visibility-change
sheet.addEventListener('before-visibility-change', (e) => {
  if (e.detail.axis === 'col') e.preventDefault();
});

// Veto a user's format change; same detail as format-change
sheet.addEventListener('before-format-change', (e) => {
  if (e.detail.borders) e.preventDefault();
});

// Veto a user sort (Alt+Shift+Up/Down or sortSelection()); same detail as sort-change
sheet.addEventListener('before-sort', (e) => {
  if (e.detail.range.start.col === 0) e.preventDefault();
});

// Veto a sheet being added, deleted, renamed or moved from the sheet tabs; same detail as sheets-change, describing the result
sheet.addEventListener('before-sheets-change', (e) => {
  if (e.detail.kind === 'remove') e.preventDefault();
});

// Veto a change to the defined names made in the Name Box or the name manager; detail: { names, source: 'user' }, names as they will be
sheet.addEventListener('before-names-change', (e) => {
  if (e.detail.names.length > 50) e.preventDefault();
});
```

When Enter or Tab commits a rejected value in the inline editor, the editor stays open, shows the message below the cell (`part="validation-message"`, linked with `aria-describedby`) and announces it. If focus moves away instead, the edit is discarded. A rejected formula-bar entry is not applied and the message is announced. For paste, fill and Ctrl+Enter, rejected and read-only cells are skipped and the rest is applied; the count is announced.

`before-change` fires for user edits, pastes, cuts, clears and fills (`detail.operation` says which), after read-only and validation filtering. It does not fire for undo/redo or API calls such as `fromCSV`. Rewritten values are not validated again.

### Formula engine

Formulas start with `=`. A formula is parsed once into a syntax tree and evaluated from it. The engine records the cells and ranges each formula reads, so a change recalculates only the formulas it can reach; a large range counts as one dependency, and its values are read once per recalculation. Supported syntax:

**Operators**: `+`, `-`, `*`, `/`, `^`, `%` (after a value: `50%`), `&` (concat), `=`, `<>`, `<`, `>`, `<=`, `>=`, `:` (range), `@` (one value of a range), `#` (what a cell spills: `A1#`). As in Excel, `^` is left-associative and `-2^2` is 4.

**Values**: numbers (`1.5`, `1e3`), text in double quotes, `TRUE` / `FALSE`, and array literals (`{1,2;3,4}`: commas between columns, semicolons between rows; the elements can be expressions).

**References**: cells (`A1`, `$A$1`), ranges (`B2:D10`), whole columns and rows (`A:A`, `$A:$C`, `1:1`), references to other sheets (`Sheet2!A1`, `'My sheet'!A1:B2`, `Data!A:A`; a sheet name of letters of any script, digits, `_` and `.` needs no quotes: `Satış!A1`), columns of [tables](#tables) (`Sales[Amount]`, `[@Price]`) and [defined names](#defined-names). A whole-column reference is as tall as the grid (`=ROWS(A:A)` is the number of rows) and is read up to the last row that holds anything on any sheet, values and spilled results alike, so `A:A` and `Other!A:A` pair up in `SUMIFS` or `XLOOKUP`. A formula's own spilled results don't count for what it reads: `=A:A*2` gives one result per row of data, wherever it is entered. Two such formulas that each read the other's results can't settle and one of them shows `#SPILL!`.

**Built-in functions**:

| Category | Functions |
|----------|-----------|
| Aggregates | `SUM`, `SUBTOTAL`, `AVERAGE`, `MIN`, `MAX`, `COUNT`, `COUNTA`, `PRODUCT`, `MEDIAN`, `SUMPRODUCT` |
| Statistics | `STDEV`, `STDEV.S`, `STDEV.P`, `VAR`, `VAR.S`, `VAR.P` |
| Conditional aggregates | `SUMIF`, `COUNTIF`, `AVERAGEIF`, `SUMIFS`, `COUNTIFS`, `AVERAGEIFS` |
| Logic | `IF`, `IFS`, `IFERROR`, `IFNA`, `AND`, `OR`, `NOT`, `TRUE`, `FALSE` |
| Lookup | `VLOOKUP`, `HLOOKUP`, `XLOOKUP`, `INDEX`, `MATCH`, `XMATCH` |
| References | `ROW`, `COLUMN`, `ROWS`, `COLUMNS`, `OFFSET`, `INDIRECT`, `ADDRESS` |
| Pivots | `GROUPBY`, `PIVOTBY`, `PERCENTOF`, `GETPIVOTDATA` |
| Dynamic arrays | `FILTER`, `SORT`, `SORTBY`, `UNIQUE`, `SEQUENCE`, `TRANSPOSE`, `VSTACK`, `HSTACK`, `TAKE`, `DROP`, `CHOOSECOLS`, `CHOOSEROWS`, `TOCOL`, `TOROW` |
| Several values in a cell | `HAS`, `HASANY`, `HASALL`, `FLATTEN` |
| Variables and functions | `LET`, `LAMBDA`, `MAP`, `REDUCE`, `BYROW`, `BYCOL` |
| Math | `ABS`, `ROUND`, `ROUNDUP`, `ROUNDDOWN`, `INT`, `MOD`, `POWER`, `SQRT`, `CEILING`, `FLOOR` |
| Text | `CONCAT`, `TEXTJOIN`, `TEXTSPLIT`, `UPPER`, `LOWER`, `LEN`, `TRIM`, `LEFT`, `RIGHT`, `MID`, `SUBSTITUTE`, `FIND`, `TEXT`, `VALUE` |
| Date | `DATE`, `TODAY`, `NOW`, `YEAR`, `MONTH`, `DAY`, `WEEKDAY`, `EDATE`, `EOMONTH` |
| Financial | `PMT`, `FV`, `PV`, `NPV` |
| Information | `ISBLANK`, `ISNUMBER`, `ISTEXT`, `ISLOGICAL`, `ISERROR`, `ISERR`, `ISNA`, `NA` |

The functions take their arguments in Excel's order. Omitted arguments use their defaults, e.g. `=XLOOKUP(75, A1:A9, B1:B9, , -1)`. Criteria in `SUMIF`/`COUNTIF`/`AVERAGEIF` and the `*IFS` functions accept operators (`">5"`, `"<>x"`) and wildcards (`*`, `?`, `~` to escape). `XLOOKUP` supports match modes `0`, `-1`, `1` (not wildcard mode `2`) and search modes `1`/`-1`, as does `XMATCH`. `XLOOKUP` returns a single value, or the whole matching row (or column) when the return range has several columns (or rows).

Text that is compared ignoring case (`=` and `<>`, lookups, criteria, wildcards, `SEARCH`, `UNIQUE`, `SORT`, `SWITCH`, conditional formats, and sheet and name lookups) is compared the same way in every browser locale, and Turkish `İ` counts as `i`: `="İSTANBUL"="istanbul"` is `TRUE`, and `"İst*"` matches `istanbul`. The dotless `ı` is a letter of its own, so `"ISTANBUL"="ıstanbul"` is `FALSE`. `EXACT` and `FIND` stay case-sensitive, and `LOWER` and `UPPER` don't depend on the locale either (`LOWER("İ")` is `i` with a combining dot). The fold is exported as `foldCase(text)`.

**Filtered totals.** `SUBTOTAL` skips rows hidden by a [filter](#filters) on the referenced sheet and cells whose formulas call `SUBTOTAL`. With 10, 20 and 30 in B2:B4, put `=SUBTOTAL(9,B2:B4)` in B5 and `=SUBTOTAL(109,B2:B5)` in B6. Both show 60, then 40 when you filter out 20. `=SUM(B2:B4)` stays at 60. Rows [hidden by hand](#hidden-rows-and-columns) are counted by the codes 1 to 11 and left out by 101 to 111, as in Excel; `AGGREGATE` tells them apart by its options.

Each co-editor sees totals for their own filter. Changing, reapplying, undoing or removing a filter updates dependent formulas without sending a collaboration transaction. `HeadlessWorkbook.load()` and `renderWorkbook()` apply the saved criteria to the formatted values on load. With no saved filter, every row counts. Like grid edits, `setSheetCells()` keeps that row visibility until the next load. For a standalone `FormulaEngine`, supply `filteredRows(sheetName)` as an option returning a set of zero-based hidden row indices, then call `engine.recalculateFilters(['Data'])` when the filter on Data changes. The option `hiddenRows(sheetName)` does the same for rows hidden by hand.

**Arrays.** Operators and single-value functions work element by element on ranges and arrays, and a result that is an array spills (see [Dynamic arrays](#dynamic-arrays)): `=A1:A3*2`, `=IF(A1:A3>1, "yes", "no")`, `=SUMPRODUCT((A1:A3>1)*A1:A3)`. `HAS`, `HASANY`, `HASALL` and `FLATTEN` are described under [Lists and arrays in cells](#lists-and-arrays-in-cells).

**References as values.** `INDEX` returns a reference when it is given one, so `=SUM(A1:INDEX(A1:A9, 3))` adds up `A1:A3`, and a row or column index of `0` gives the whole column or row. `OFFSET` and `INDIRECT` return references too. `ROW()` and `COLUMN()` without an argument are the row and column of the formula's own cell; `ROW`, `COLUMN`, `ROWS` and `COLUMNS` also take a range. `ADDRESS` writes and `INDIRECT` reads `A1`-style references only.

**LET and LAMBDA.** `LET` names intermediate values: `=LET(net, B2-C2, net*net)`. `LAMBDA` makes a function, which can be called on the spot (`=LAMBDA(x, x*2)(4)`), bound by `LET`, stored as a defined name (`=double(4)`), or passed to `MAP`, `REDUCE`, `BYROW` and `BYCOL`:

```
=MAP(A1:A3, LAMBDA(v, v*2))
=REDUCE(0, A1:A3, LAMBDA(total, v, total+v))
=BYROW(A1:C3, LAMBDA(row, SUM(row)))
```

A function that takes a `LAMBDA` also takes the name of a built-in or custom function: `=BYROW(A1:C3, SUM)`.

**GROUPBY and PIVOTBY.** `GROUPBY(row_fields, values, function, [field_headers], [total_depth], [sort_order], [filter_array], [field_relationship])` groups rows and aggregates each group; `PIVOTBY(row_fields, col_fields, values, function, [field_headers], [row_total_depth], [row_sort_order], [col_total_depth], [col_sort_order], [filter_array], [relative_to])` spreads the groups over columns too. The function is a name (`SUM`), a `LAMBDA`, or several side by side (`HSTACK(SUM, AVERAGE)`). [Pivot tables](#pivot-tables) are such formulas. They follow Microsoft's description of the functions; the exact arrangement of header rows has not been compared with Excel in every case.

```
=GROUPBY(Sales[Region], Sales[Amount], SUM)
=PIVOTBY(Sales[Region], Sales[Quarter], Sales[Amount], SUM)
=GROUPBY(Sales[Region], Sales[Amount], HSTACK(SUM, PERCENTOF))
```

**Errors and blanks.** A name or function that is not defined is `#NAME?`. A formula that can't be parsed is `#ERROR!`. `#SPILL!` and `#CALC!` (for example a `FILTER` that keeps nothing) come with arrays. A blank cell is `""` to `&` and equal to both `0` and `""`. Aggregates skip a blank cell, whether it is in a range or given on its own: `=COUNT(A1)` and `=COUNTA(A1)` are 0 for an empty `A1`. `SUM`, `AVERAGE`, `MIN`, `MAX`, `COUNT`, `PRODUCT` and the other numeric aggregates count only the numbers in a reference, range or array, skipping text (even `1.5` as text) and `TRUE`/`FALSE`; given directly, `"1.5"` and `TRUE` count (`=SUM("1.5",TRUE)` is 2.5). The A-variants (`AVERAGEA`, `MAXA`, …) count text in a range as 0 and `TRUE` as 1. Error text typed into a cell (`#N/A`) is an error to the formulas that read it, `AND` and `OR` over a range that holds an error give that error, and a result too large for a number is `#NUM!` (`=2^1024`).

**Custom functions**:

```js
sheet.registerFunction('TAX', (ctx, amount, rate) => {
  return Number(amount) * Number(rate);
});
// Use in cells: =TAX(B1, 0.2)
```

The `ctx` argument provides `getCellValue(ref)` and `getRangeValues(start, end)` for reading other cells, `cell` (the `{ row, col }` of the formula's cell, 0-based) and `sheet` (the name of the formula's sheet).

`registerFunction(name, fn, options)` takes two options. `args` says how each argument is passed, and `volatile: true` recalculates the function on every change, like `NOW`.

```js
// 'number' arguments make the function work element by element:
// =NET(B2, 0.19) is one value, =NET(B2:B9, 0.19) spills eight
sheet.registerFunction('NET', (ctx, gross, rate) => gross / (1 + rate), { args: ['number', 'number'] });

sheet.registerFunction('ROLL', () => 1 + Math.floor(Math.random() * 6), { volatile: true });
```

| `args` entry | The function receives |
|--------------|-----------------------|
| `'number'`, `'text'`, `'value'` | A single value. Given an array or a range of several cells, the function is called once per element and the results form an array. A blank cell arrives as `0`, `''` or `undefined` respectively. `'value'` also receives an error in the argument as its code (`'#N/A'`) instead of failing the call |
| `'array'` (default) | The argument as it is: a `RangeValue` (`{ values, rows, cols }`, row by row) for ranges and arrays |
| `'reference'` | The reference itself, a `RefValue` (`top`, `left`, `bottom`, `right`, 0-based; `rows`, `cols`; `sheet.name`), not its values |

Arguments beyond the listed kinds use the last one.

A function can return a JavaScript array, which spills like any other array result: an array of arrays is a table of rows, and a flat array is a column.

```js
// =MULTIPLES(3, 4) spills 3, 6, 9, 12 down a column
sheet.registerFunction('MULTIPLES', (ctx, n, count) =>
  Array.from({ length: Number(count) }, (_, i) => Number(n) * (i + 1)));
```

### Theming

Style the component using CSS custom properties:

```css
y11n-spreadsheet {
  --ls-font-family: 'Inter', system-ui;
  --ls-font-size: 14px;
  --ls-cell-width: 120px;
  --ls-cell-height: 32px;
  --ls-header-bg: #f8f9fa;
  --ls-border-color: #dee2e6;
  --ls-selection-border: 2px solid #0d6efd;
  --ls-selection-bg: rgba(13, 110, 253, 0.08);
  --ls-text-color: #212529;
}
```

<details>
<summary>All CSS custom properties</summary>

| Property | Default | Description |
|----------|---------|-------------|
| `--ls-font-family` | `system-ui` | Font family |
| `--ls-font-size` | `13px` | Base font size |
| `--ls-text-color` | `#333` | Cell text color |
| `--ls-cell-width` | `100px` | Column width (any CSS length, e.g. `7rem`), unless the sheet has its own default |
| `--ls-cell-height` | `28px` | Row height (any CSS length), unless the sheet has its own default. Rows with wrapped or large text are taller |
| `--ls-header-bg` | `#f3f3f3` | Header background |
| `--ls-border-color` | `#e0e0e0` | Cell border color |
| `--ls-selection-border` | `2px solid #1a73e8` | Selection outline |
| `--ls-selection-bg` | `rgba(26, 115, 232, 0.1)` | Selection fill |
| `--ls-focus-ring` | `2px solid #1a73e8` | Focus indicator |
| `--ls-editor-bg` | `#fff` | Inline editor background |
| `--ls-cell-bg` | `#fff` | Background of frozen cells (set it to your grid background) |
| `--ls-frozen-line-color` | `#9aa0a6` | Line below frozen rows and right of frozen columns |
| `--ls-editor-shadow` | `0 2px 6px rgba(0,0,0,0.2)` | Editor drop shadow |
| `--ls-formula-bar-bg` | `#f8fafc` | Formula bar background |
| `--ls-formula-ref-bg` | `#fff` | Name Box background |
| `--ls-formula-input-bg` | `#fff` | Background of the formula input and the Raw / Formatted toggle |
| `--ls-name-box-width` | `9em` | Width of the Name Box |
| `--ls-formula-mode-active-bg` | `#dbeafe` | Active mode toggle background |
| `--ls-ref-highlight-border` | `#1a73e8` | Reference highlight border |
| `--ls-ref-highlight-bg` | `rgba(26, 115, 232, 0.15)` | Reference highlight fill |
| `--ls-header-selected-bg` | `#dbe7fb` | Row/column header background for selected rows/columns |
| `--ls-readonly-cell-bg` | `transparent` | Background of read-only cells |
| `--ls-unlocked-cell-bg` | `transparent` | Background of the unlocked cells of a protected sheet |
| `--ls-fill-handle-color` | `#1a73e8` | Fill handle square |
| `--ls-fill-preview-bg` | `rgba(26, 115, 232, 0.08)` | Cells a fill-handle drag will fill |
| `--ls-fill-preview-border` | `#1a73e8` | Dashed outline of those cells |
| `--ls-validation-bg` / `--ls-validation-color` / `--ls-validation-border` | `#fdecea` / `#8a1c12` / `#d93025` | Validation message |
| `--ls-comment-mark` | `#b3480f` | Mark of a cell with comments |
| `--ls-input-message-bg` / `--ls-input-message-color` / `--ls-input-message-border` | `#fffbe6` / `#333` / `#8a6d00` | Input message of a data validation rule, and the note that what is typed is ignored |
| `--ls-hidden-line-color` | `#5f6368` | Double line where rows or columns are hidden |
| `--ls-hidden-values-mark` | `#c26a1a` | Mark of a merged cell with values under it |
| `--ls-filter-button-color` / `--ls-filter-button-bg` | `#555` / `#fff` | Filter button in a header cell |
| `--ls-filter-active-color` | `#1a73e8` | Filter button of a filtered column, and the menu's OK button |
| `--ls-filtered-row-header-color` | `#1a73e8` | Row numbers of a filtered table |
| `--ls-filter-menu-bg` | `#fff` | Filter menu background |
| `--ls-data-bar-color` / `--ls-data-bar-negative-color` | `#8fb8ea` / `#f0a1a1` | Conditional-format data bars without a color of their own, for positive / negative numbers |
| `--ls-table-blue` / `-green` / `-orange` / `-purple` / `-grey` | `#1f5fa8` / `#2b6e3f` / `#a04a08` / `#6a3fa0` / `#505a66` | Header, lines and (mixed into the cell background) bands of tables in that style |
| `--ls-table-header-color` | `#fff` | Text of table headers |
| `--ls-pivot-header-bg` / `--ls-pivot-rule` | `--ls-header-bg` / text color | Header cells of pivot tables, and the lines of their totals |
| `--ls-chart-1` … `--ls-chart-8` | see `SERIES_COLORS` in `src/charts/palette.ts` | Colors of chart series and slices, in order (also on `<y11n-chart>`) |
| `--ls-chart-pattern` | `#fff` | Lines of the patterns on bars, areas and slices |
| `--ls-chart-border` / `--ls-chart-accent` | `#767676` / `#1a73e8` | Border of a chart in the grid, and of the one in use |
| `--ls-slicer-accent` | `#1a73e8` | Selected values of a slicer |
| `--ls-dialog-control-border` | text color | Borders of the fields and buttons in the dialogs |
| `--ls-spill-border` | `#1a73e8` | Outline of the spill range the active cell is in |
| `--ls-array-icon-color` / `--ls-array-icon-hover-bg` | `#5f6368` / `rgba(0, 0, 0, 0.08)` | Icon of a cell that holds several values, and its background when hovered |
| `--ls-sheet-bar-bg` / `--ls-sheet-bar-height` | `--ls-header-bg` / `30px` | Sheet tab bar |
| `--ls-sheet-tab-color` / `--ls-sheet-tab-active-color` | `--ls-text-color` | Text of a sheet tab / of the active one |
| `--ls-sheet-tab-active-bg` | `--ls-cell-bg` | Background of the active sheet tab |
| `--ls-sheet-tab-accent` | `#1a73e8` | Line above the active sheet tab, and the border of the rename field |
| `--ls-sheet-tab-hover-bg` | 10% of the text color | Hovered sheet tabs, buttons and menu items |
| `--ls-sheet-tab-max-width` | `160px` | Widest a sheet tab gets; longer names are cut with an ellipsis |
| `--ls-sheet-delete-bg` / `--ls-sheet-delete-color` | `#c5221f` / `#fff` | Delete button of the sheet delete confirmation |
| `--ls-name-delete-bg` / `--ls-name-delete-color` | `--ls-sheet-delete-bg` / `--ls-sheet-delete-color` | Delete button of the name manager's delete confirmation |
| `--ls-find-bg` | `#fff` | Find bar background |
| `--ls-find-status-color` | `#555` | Find bar match count |
| `--ls-status-bg` / `--ls-status-color` | `#f8fafc` / `#555` | Status bar under the grid |
| `--ls-toolbar-bg` | `#f8fafc` | Toolbar background (set the `--ls-toolbar-*` properties on `<y11n-toolbar>`) |
| `--ls-toolbar-hover-bg` | `#e8eaed` | Hovered toolbar button |
| `--ls-toolbar-active-bg` / `--ls-toolbar-active-border` | `#d3e3fd` / `#a8c7fa` | Pressed toolbar button (Bold on a bold cell) |
| `--ls-toolbar-input-bg` | `#fff` | Background of the toolbar's Font, Font size and Number format fields |

</details>

The inline editor is exposed as a CSS part:

```css
y11n-spreadsheet::part(editor) {
  font-weight: bold;
}
```

### Keyboard shortcuts

| Key | Action |
|-----|--------|
| Arrow keys | Move active cell |
| Shift + Arrow | Extend selection |
| Ctrl/Cmd + Arrow | Jump to the edge of the data region |
| Ctrl/Cmd + Shift + Arrow | Extend selection to the edge of the data region |
| Ctrl + Space | Select entire column(s) |
| Shift + Space | Select entire row(s) |
| Ctrl/Cmd + Shift + 8 or Ctrl/Cmd + `*` | Select the block of data around the active cell, keeping focus there |
| Ctrl + Shift + Space, Ctrl+A | Select all |
| Tab / Shift+Tab | While editing: commit and move right / left. Otherwise: move to the next / previous control |
| Enter / Shift+Enter (editing) | Commit edit and move down / up |
| Ctrl/Cmd + Enter (editing) | Commit the value into every selected cell |
| Alt + Enter (editing) | Start a [new line](#line-breaks-in-cells) in the cell or the formula bar* |
| Enter, F2 | Start editing |
| Escape | Cancel edit / clear selection |
| Delete, Backspace | Clear selected cells |
| Alt + = | AutoSum: on a cell, start a SUM of the numbers above it (or to its left); on a range, write a SUM under each column (or right of a single row) |
| Ctrl + ; / Ctrl + Shift + ; | Enter today's date / the current time (inserted at the caret while editing) |
| Ctrl + ' / Ctrl + Shift + ' | Edit with the formula / the value of the cell above |
| Ctrl + Shift + 1 / 3 / 4 / 5 / ` | Number (2 decimals, separators) / date / currency / percent / general format |
| Alt + Shift + H | Read the active cell with the headings from `headerRow` and `labelColumn`; pressed again, also its format, its input rule and whether it is locked. The grid uses the same optional row and column indexes on every sheet. Empty or repeated labels are skipped. Normal navigation stays concise. |
| Ctrl + 1 | Open the Format cells dialog* |
| Ctrl + 9 / Ctrl + Shift + 9 | Hide the rows of the selection / show the hidden rows in or next to it* |
| Alt + Shift + S | Announce the Sum, Average and Count of the selection |
| Ctrl/Cmd + D | Fill down (copy the top row of the selection into the rest) |
| Ctrl/Cmd + R | Fill right (copy the left column of the selection into the rest) |
| Ctrl + Alt + D / Ctrl + Alt + R | Fill series down / right: continue the filled leading rows/columns of the selection into its empty cells, like dragging the fill handle. With no empty cells selected, Ctrl+Alt+D fills down as far as the data next to the selection goes, like double-clicking the fill handle (on macOS use Ctrl+Option) |
| Ctrl/Cmd + Shift + = (or Ctrl+Alt+=, Ctrl+Numpad +) | Insert as many rows/columns as are selected, before the selection. Needs whole rows (Shift+Space) or columns (Ctrl+Space) selected |
| Ctrl/Cmd + - (or Ctrl+Alt+-, Ctrl+Numpad -) | Delete the selected whole rows/columns |
| Alt + Shift + F | Freeze the rows above and the columns left of the active cell; press again to unfreeze |
| Ctrl/Cmd + Home | Go to A1, or with frozen panes to the first unfrozen cell |
| Alt + Shift + Left / Right | Narrow / widen the selected columns by 8px; the new width is announced (on macOS use Option) |
| Alt + Shift + 0 | Fit the selected columns to their content |
| Alt + Shift + Up / Down | Sort ascending / descending by the active cell's column: the selection, or the table around the active cell (on macOS use Option) |
| Ctrl/Cmd + Shift + L | Add a filter to the selection or the table around the active cell; remove the filter |
| Alt + Down | Open the filter menu on a header, show the values in a multi-value cell, or open a validation dropdown (on macOS use Option) |
| Alt + Shift + L | Open the validation dropdown, including on filter headers and multi-value cells |
| Alt + Shift + V | Show the values of a cell that holds several, also on a filter header cell (on macOS use Option) |
| Ctrl/Cmd + J | Turn the comma-separated text of the selected cells into lists, or lists back into text; on an empty cell, start a new list. While editing: commit what was typed as a list |
| Ctrl/Cmd + PageDown / PageUp (or Alt + PageDown / PageUp) | Show the next / previous sheet. While typing a formula: show it without ending the edit, to pick a reference there |
| Ctrl/Cmd + G | Go to the Name Box. There: type a cell, a range or a name and press Enter to select it, or a new name to name the selection; Escape returns to the grid |
| Ctrl/Cmd + F3 | Open the name manager. In it: Enter saves the form, Escape goes back from the form to the list and then closes the dialog |
| Ctrl + Alt + L | Reapply the filter, after edits (on macOS use Ctrl+Option) |
| Alt + Shift + C | Open the conditional-format rule manager (on macOS use Option) |
| Alt + Shift + P | Announce where the co-editors are: their sheet and cell, and who is editing (see [Presence](#presence); on macOS use Option) |
| Ctrl/Cmd + F | Find. In the find bar: Enter / Shift+Enter (or F3 / Shift+F3) next / previous match, Escape closes |
| Ctrl+C / X / V | Copy / Cut / Paste |
| Ctrl + Shift + V | Paste values only |
| Ctrl + Alt + V | Paste Special: values, formats, validation, comments, transpose (on macOS use Ctrl+Option) |
| Ctrl+Z | Undo |
| Ctrl+Shift+Z / Ctrl+Y | Redo |
| Any printable character | Start editing with that character |
| Shift + F2 | Read or write the comments of the active cell*. In the card: Ctrl/Cmd+Enter sends, Escape closes it and keeps what was not sent |
| Alt + Shift + N | Open the Insert menu: table, pivot table, chart, sparklines, slicer, comment, and the charts, slicers and comments of the sheet |
| Alt + Shift + D | Open the Data menu*: data validation, next invalid cell, goal seek, data table, scenarios |
| Shift + F10, Menu key | Open the [menu of commands](#cell-menu) for the cell and the selection |
| Alt + Shift + J | Go to the next chart or [slicer](#slicers) of the sheet |

\* These can be left to the page or the browser with `disabledShortcuts` (see [Properties](#properties)). Those with Ctrl are Control on macOS too, not Cmd.

In a chart:

| Key | Action |
|-----|--------|
| Left / Right | Previous / next point |
| Up / Down | Same point of the previous / next series |
| Home / End | First / last point |
| Page Up / Page Down | A tenth of the points back / on |
| H / L | Highest / lowest point of the series |
| Enter | Go to the cell behind the point |
| T | Show the values as a table, and back |
| Escape | Back to the grid |
| Arrows after Move chart / Resize chart | Move by a cell / change the size; Enter or Space keeps it, Escape puts it back |

In a slicer:

| Key | Action |
|-----|--------|
| Arrows, Home / End, Page Up / Page Down | Move through the values |
| Letters | Go to the value that starts with them |
| Space, Enter | Show only this value; pressed on the only selected one, show all |
| Ctrl/Cmd + Space | Add the value to those selected, or take it out. The Several values button makes Space do that |
| Ctrl/Cmd + A | Select all |
| Tab / Shift+Tab | To the buttons of its header and the search field |
| Escape | Back to the grid |
| Arrows after Move / Resize | As in a chart |

During formula editing, arrow keys insert cell references instead of navigating. The mouse does the same where a reference fits, which is right after `=`, an operator, `(`, `,` or `:`: a click on a cell puts its reference into the formula, and a drag puts a range (`=SUM(` and a drag from A1 to B2 gives `=SUM(A1:B2`). Typing then goes on after the reference. Anywhere else in a formula, and in any other edit, a click on a cell commits the edit. To pick cells on another sheet, see [Multiple sheets](#multiple-sheets).

On a sheet tab:

| Key | Action |
|-----|--------|
| Left / Right | Go to the previous / next tab and show its sheet (wraps around) |
| Home / End | Go to the first / last tab and show its sheet |
| F2 | Rename the sheet in place (Enter commits, Escape cancels) |
| Delete, Backspace | Delete the sheet, after a confirmation |
| Ctrl/Cmd + Shift + Left / Right | Move the sheet one place left / right |

A sheet tab can also be dragged to another position; Escape during the drag puts it back.

Drag the right border of a column header, or the lower border of a row header, to resize the column or row (Escape during the drag cancels it); with whole columns selected, all of them get the new width. Double-click the border to fit it to its content. Without a pointer, Row height… and Column width… in the [cell menu](#cell-menu) take a number.

With the mouse, drag the square at the bottom-right corner of the selection (the fill handle) to fill adjacent cells. A run of two or more numbers continues its linear trend (`1, 2` → `3, 4, 5`; `10, 20` → `30, 40`), a single date steps by a day, day and month names continue and wrap (`Mon` → `Tue`, `Nov, Dec` → `Jan`, keeping their case), and text ending in a number counts up (`Item 1` → `Item 2`, `Q09` → `Q10`; `Row 1, Row 3` → `Row 5`). Other text, formulas and single numbers repeat, with relative references shifted. Double-click the fill handle to fill down as far as the column to the left (or right) has data, stopping above any filled cell. From the keyboard, select the cells to continue plus the empty cells after them and press Ctrl+Alt+D (down) or Ctrl+Alt+R (right); Ctrl+D / Ctrl+R copy instead of continuing a series.

### Using the engine on a server

`y11n-spreadsheet/engine` is everything that works without a browser: the formula engine, the workbook format, the types and the helpers, with no custom elements, no Lit and no DOM. It runs in Node, Deno, Bun and workers, and computes a workbook exactly as the grid shows it: number formats are applied by the same code.

```js
import { HeadlessWorkbook, renderWorkbook } from 'y11n-spreadsheet/engine';

const book = HeadlessWorkbook.load(JSON.parse(body), {
  functions: { VAT: (ctx, net) => Number(net) * 0.2 }, // the custom functions your grids register
  now: () => serialNowInTheUsersTimezone(),            // for NOW() and TODAY(); default: the server's clock
  sheetCells: { [ordersSheetId]: rows },               // the cells of local sheets
});
book.cell(sheetId, 'B6');          // { key: '5:1', ref: 'B6', raw: '=SUM(B2:B4)', value: 49.5, type: 'number', display: '$49.50' }
book.cells(sheetId, 'A1:F50');     // the cells in a range, row by row: read a large sheet a page at a time
book.setSheetCells(sheetId, rows, { rows: n + 1 }); // new rows for a sheet, and its size; formulas are computed again once
book.render();                     // every sheet: { id, name, rows, cols, cells: RenderedCell[] }
renderWorkbook(workbook, options); // the same in one call
```

`load()` checks the workbook with `parseWorkbook()` first (pass `limits` to change its bounds), so it can take a request body as it is. A rendered cell (`RenderedCell`) is `{ key, ref, raw, value, type, display, error?, spilledFrom?, spill?, borders?, rowSpan?, colSpan? }`: `display` is the text the grid shows, number format applied, and `value` the value with full precision (`FormulaEngine.cellValue()`: a number, text, a boolean, `CellArray`, `{ error }` or `null`). Blank cells are left out, and so are those covered by [merged cells](#merged-cells), whose first cell has a `rowSpan` and `colSpan`. A rendered sheet also has what decides its layout, when it is set: `rowHeights` (`[{ row, height? }]`, with `fit: true` in place of a height for a row whose wrapped or large text needs measuring), `colWidths`, `defaultRowHeight`, `defaultColWidth`, `hiddenRows` and `hiddenCols` (`[from, to]` pairs, a filter's rows included), and `merges`, the merged ranges.

```js
// What a cell would be if others held something else; the workbook stays as it is
book.evaluateWith([{ sheet: sheetId, cell: 'B1', value: 0.06 }], { sheet: sheetId, cell: 'B4' }); // 1110.21
book.goalSeek({ cell: { sheet: sheetId, cell: 'B4' }, goal: 1500, changing: { sheet: sheetId, cell: 'B3' } });
                                   // { found: true, x: 141422.03, value: 1500, steps: 4 } (rounded here)
book.validate();                   // cells whose value breaks its validation rule: [{ sheet, cell: RenderedCell, rule }]
book.hiddenRows(sheetId);          // the rows not shown, as a Set
book.numberFormat(sheetId, 'B4');  // the number format of a cell
book.functionNames();              // every function its formulas can call
```

`deadline` is a moment in time (or a function that returns one, asked again and again), so what it lets through depends on the machine. It is looked at inside functions too, so that evaluation ends within a second or so of it, whatever a formula asks for. `maxBytes` and `maxSteps` are counted instead: about how much memory the values of all formulas may take, with the arrays and ranges a formula holds while it is computed, and how many steps (parts of a formula, cells read, values a function is given; something like 0.1 µs each). `EvalLimitError`, an `EvalTimeoutError` with `limit` (`'bytes'` or `'steps'`) and `most`, ends the evaluation then. For workbooks from strangers use them together with a worker that can be ended.

`evaluateWith()` takes a list of targets too and then returns a list; an override is a `value`, or a `rawValue` to be read as if typed into the workbook's JSON. `validate(sheetId, { deadline })` checks one sheet (`undefined`: all), and gives up with `EvalTimeoutError` at the deadline: run it where workbooks are saved, since the grid checks only what users enter.

Checking a workbook does not bound the work of computing it: `=SEQUENCE(1000000, 10)` is a valid formula. Compute workbooks you don't trust in a `worker_threads` Worker with a timeout and `resourceLimits`, and terminate it when it runs out. The entry resolves with `import.meta.resolve('y11n-spreadsheet/engine')`, for a Worker started from source.

`book.tables(sheetId)` gives the tables of a sheet with their column names, and `book.charts(sheetId, { locale? })` its charts with their values (`data`, what `<y11n-chart>` takes) and a `description` in words, for a report or an alternative text.

To write values from your own data into cells so they read back exactly, use `literalCell(value, format?)`: text stays text (`00123`, `TRUE` and `=A1` included, written as a text formula), numbers keep every digit, booleans become `TRUE` / `FALSE`, a `Date` becomes a date serial with a date format, and `null` an empty cell.

```js
import { literalCell } from 'y11n-spreadsheet/engine';

literalCell('00123')                  // { rawValue: '="00123"' }
literalCell(1234.5, { bold: true })   // { rawValue: '1234.5', format: { bold: true } }
literalCell(new Date(2026, 10, 30))   // { rawValue: '46356', format: { numberFormat: { type: 'date', datePattern: 'YYYY-MM-DD' } } }
```

Text that is an error code (`#N/A`) is the one exception: it reads back as that error, which shows the same text.

### Collaboration (operations)

For co-editing, a change is described as operations: plain data that names sheets by their stable id, cells by `"row:col"` and values by their raw value, so another grid or a server can replay it. The grid emits them (`operation`) and applies another grid's (`applyRemote()`); the functions further below are in both entries and work without a browser.

A **transaction** (`Transaction`) is what one action did: `{ id: 'clientId:n', ops, sequenced, source, applied }`. Its operations are of two kinds:

| Last writer wins (by coordinates) | Sequenced (applied in order, at the head of the log) |
|---|---|
| `setCells { sheet, cells: [{ key, value?, format?, borders? }] }`: `value` is the raw value (`''` empties the cell), `format` the whole format without its borders (`null` removes it), `borders` all of the cell's borders (`null` removes them); a write without one of them leaves it as it is | `structure { sheet, axis, kind, index, count }`: rows or columns inserted or deleted |
| `setColumnWidths { sheet, columns: [{ col, width \| null }] }`, `setRowHeights { sheet, rows: [{ row, height \| null }] }`, `setDefaultSizes { sheet, rowHeight?, colWidth? }`, `setHidden { sheet, axis, ranges }` (every hidden range of that axis) | `sort { sheet, range, keys, hasHeader, targets, order }`: the permutation the sort made (`order[i]` moved to `targets[i]`), not the spec, whose outcome depends on the locale and the viewer's filter |
| `setFrozen { sheet, rows, cols }` | `addSheet { sheet, name, index, rows, cols, local?, meta?, cells? }`, `removeSheet { sheet }`, `renameSheet { sheet, name }`, `moveSheet { sheet, index }` |
| `setConditionalFormats { sheet, rules }` | `setName { name, refersTo, sheet }` (sheet id or `null`), `removeName { name }`, `renameName { name, newName }` |
| `setSheetMeta { sheet, meta \| null }` | `setTable { sheet, table }`, `removeTable { sheet, table, was }`, `renameTable { sheet, table, from, to }`, `renameTableColumn { sheet, table, tableName, range, column, from, to }` (`column` counts from the table's first) |
| `setObject { sheet, list, object }`, `removeObject { sheet, list, id }`, with `list` `merges`, `pivots`, `charts`, `sparklines`, `slicers`, `validations`, `comments` or `scenarios`: one object as a whole | |

`OPERATIONS_VERSION` is 3. Version 2 (release 2.3) added the operations for tables, pivot tables, charts and sparklines; version 3 (2.4) those for row heights, default sizes, hidden lines, merged cells, slicers, validation, comments and scenarios, and the `borders` of a write. The constant is there for a server to compare when a client connects.

**Update the server and all clients together**, and have a client of another version reload before it edits. An older release refuses an operation, an object or a number format type it doesn't know, but it doesn't notice everything: 2.3 takes a `setCells` or `setConditionalFormats` that has something new inside a format and drops that part without a word (`fontFamily`, `indent`, `negative` of a number format), and the `borders` of a write that has a value or a format too. A 2.3 server stores and passes on what is left, a 2.3 client shows it, and the workbooks differ from then on without an error. A 2.3 client that refuses a transaction goes on without it (its session has counted it already), so it differs too. From 2.4 on a session stops instead (see `error` below).

Every operation has a `type` field with its name. `isSequenced(op)` tells the kinds apart; a transaction with any sequenced operation has `sequenced: true`.

```js
import { parseOperations, applyOperations, transformOperation, transformContext, invertOperation } from 'y11n-spreadsheet/engine';

const tx = parseOperations(JSON.parse(body));         // check a submitted transaction (throws OperationError)
const snapshot = applyOperations(workbook, log);      // replay accepted transactions on a workbook's JSON
const moved = transformOperation(op, accepted, transformContext(workbookBeforeAccepted));
const undo = invertOperation(op, sheetBeforeOp);      // the operation that writes back what op overwrote
```

- `parseOperations(json, limits?)` is the counterpart of `parseWorkbook()`: unknown fields are dropped, every value is checked (formats and conditional formats exactly as `parseWorkbook()` checks them), and an `OperationError` lists each problem with its path (`ops[0].cells[3].format.textColor`). Limits (`DEFAULT_OPERATION_LIMITS`): the workbook limits, plus 10,000 operations and 50,000 cell entries (`setCells` writes and `addSheet` cells) per transaction. `source` defaults to `'remote'` and `applied` to `true`.
- `applyOperations(workbook, transactions, { functions?, onSkip? })` returns the workbook after the transactions, without changing the one it is given: sheets it does not touch are shared, a touched sheet's cells are copied once. Structural operations rewrite formulas on every sheet, the defined names and conditional formats and move frozen panes, column widths and the filter exactly as the grid does. Operations on a local sheet's content are ignored (its meta, name, place and removal apply). An operation that does not fit the workbook as it is (a sheet that is gone, cells outside the sheet, a name that is taken) is skipped and reported to `onSkip(op, reason)`. `functions` names the custom functions your grids register, so a renamed defined name is not rewritten where a formula calls one of them.
- `transformOperation(op, over, context)` moves a last-writer-wins operation made before the sequenced operation `over` so that it applies after it: writes follow their cells through inserted and deleted rows and columns and through a sort, formulas in them are rewritten like stored ones, writes to deleted cells and operations on a removed sheet are dropped (it returns `null` when nothing is left). `context` gives the sheet names as they were before `over` (`transformContext(workbook)`). Sequenced operations are replayed, not transformed.
- `invertOperation(op, before)` gives the last-writer-wins operation that undoes `op`, from `before`: the operation's sheet (`WorkbookSheet`) as it was just before `op` applied.

**In the grid.** Every change to what `getWorkbook()` stores fires `operation` with `{ transaction, inverse? }`: user edits, pastes, fills, formats, rows and columns, sorts, sizes, hidden lines, frozen panes, conditional formats, tables and the other objects, sheets, names and `setSheetMeta()`, by the user, undo, redo or code (`source`). `transaction.id` is `clientId:n` (`clientId` is a random UUID per element). A sort is sent as the permutation it made; a reset column width as `null`; a row/column change, a sort and their undo and redo as the structural operation followed by whatever replaying it would not give the same way (the cells, formulas and widths an undone deletion brings back), so a grid or `applyOperations()` that replays the log stores exactly what this grid stores. `inverse` (for a transaction of last-writer-wins operations only) writes back what it overwrote. Not emitted: loads (`setData()`, `setSheetData()`, `setSheetsData()`, `replaceSheetData()`, `loadWorkbook()`), protection, filters (each viewer's own), the selection and view, property assignments (`rows`, `frozenRows`, …), read-only and unlocked flags, the content of local sheets (their add, rename, move, removal and meta are sent), and `applyRemote()` itself.

```js
// The wire: a server orders transactions and relays them to the other clients
sheet.addEventListener('operation', (e) => server.submit(e.detail.transaction));
server.onTransaction((tx, author) => sheet.applyRemote(tx, { author: author.name }));
```

`applyRemote(transaction, { author?, onSkip? })` applies another grid's transaction (checked with `parseOperations()` first; an `OperationError` changes nothing) as `applyOperations()` would: on whichever sheet it names, shown or not, skipping what does not fit (`onSkip(op, reason)`) and ignoring operations on a local sheet's content. It is not the user's change: nothing goes into the undo history, nothing is emitted, and `read-only`, protection, read-only cells and `validateCell` do not apply. The grid stays out of the user's way: the focus stays where it is; the selection, an open edit and the scroll position follow their cells through inserted and deleted rows and columns; an edit survives a write to its cell (the user's commit comes later and wins) and is cancelled, with an assertive announcement, when its row, column or sheet is deleted. Changes that concern the user (their active cell, rows and columns of the sheet shown, a sort there, the sheet shown renamed or deleted) are announced in a polite live region of their own, at most one announcement a second ("C13 changed by Ana", "Ana inserted 2 rows above row 5"). The events of the sheet shown fire with `source: 'remote'`. A transaction that arrives during a progressive paste (a large paste or fill applied over several frames) waits for it, and `applyRemote()` returns `false`; `flush()` finishes the paste at once, so that it goes out before what is applied next (`CollabSession` calls it). A row or column change makes a paste still waiting for the clipboard give up, as a local one does.

What was cut is still moved by the next paste when others edit in between: only a write into the cut cells, a sort of them or the removal of their sheet makes it a copy, as does any change the user makes here. Formulas that were cut follow the rows, columns, sheets and tables they refer to.

`replaceSheetData(sheetId, data, size?)` gives a local sheet the rows your app fetched for this viewer (by id, so a co-editor's rename cannot misroute them): only what differs is recalculated, nothing is emitted, the changes made on that sheet leave the undo history while every other sheet keeps its own, and the selection stays. Work in progress on another sheet, such as a paste, is not disturbed.

The sheet is sized too, whether it is shown or not: it takes `size.rows` and `size.cols` (`SheetSizeOptions`), keeps its size where none is given, and always grows to hold every cell of `data`. Whole-column references end at a sheet's size, so `=SUM(Orders!B:B)` on another sheet reads every row you give, even while that sheet is not shown. Pass the size to make the sheet smaller when fewer rows come back (`{ rows: rows.length + 1 }` for a header row); a smaller sheet keeps its selection inside it. The size is this viewer's, like the rows: it is not emitted and not undoable. `HeadlessWorkbook.setSheetCells(sheetId, cells, size?)` sizes a sheet the same way, and the cells given to `loadWorkbook()` and `HeadlessWorkbook.load()` as `sheetCells` grow their sheets to hold them.

`replaceSheetData()` throws a `TypeError` for a sheet that is not local: a shared sheet's cells are the workbook's, and replacing them without emitting would leave co-editors with other content (use `setSheetData()` or `loadWorkbook()`). A change your listener makes in answer to a remote transaction (say, on `data-change` with `source: 'remote'`) is this grid's own: it is emitted and recorded for undo like any other local change. The events of a transaction are fired once all of it is applied. In the same way `operation` is fired before the other events of a change (all but the cancelable `before-…` ones), so what a listener changes goes out after the change it answers. Filters, sheet protection and read-only or unlocked flags are each reader's own and are never replicated: protection is enforced by your server (it refuses what a user may not change), and a filter is the reader's view.

**Undo while others edit.** Undo covers only the user's own changes, and never overwrites a co-editor's:

- Undo and redo of cell edits, formats, column widths and conditional formats write each field (a cell's value, its format, a width, the rules) only where it still holds what the change left there. What a co-editor changed since stays; redo then holds only what was undone. When nothing is left, nothing happens and the user hears why ("Nothing undone: Ana changed those cells since"; "Undone, except 2 cells Ana changed since" when part was).
- A co-editor's row/column change or sort on a sheet moves the user's history there with the cells (keys, formulas, widths, rules), down to the user's own newest row/column change or sort on that sheet: that one and everything older on the sheet are dropped, as are the sheet's redo steps.
- Undo of a row/column change or a sort is applied to the cells as they are now, so co-editors' writes in moved rows move with them; it is sent as the inverse structural operation followed by the writes that put back what the change destroyed (deleted cells, formulas it turned into `#REF!`, rules, widths), each only where it is still as the change left it.

**Collaborative mode.** With a server that orders changes (below), set `collaborative` (property or attribute). The user's sequenced actions (inserting or deleting rows or columns, sorting, the undo and redo of those, adding, renaming, moving or deleting sheets, changing names) are then proposals: emitted with `applied: false` and made only when `confirmTransaction(id)` says the server took them, recorded for undo and announced then. The user can go on meanwhile: an open edit, the text in the formula bar and a selection made since follow their cells when the change is made, and an edit whose cell it deletes is cancelled with an announcement. Who went to another sheet meanwhile stays there when their row or column change or their sort is made. Another sequenced action waits behind one that is proposed, and so do undo and redo: steps are taken in the order they were asked for, so Ctrl+Z right after an insertion that still waits undoes the insertion once it is made, and the user hears that it waits. What the user wrote in cells after it (values, formats) is undone at once and before it, also when the insertion has been made meanwhile (limits below). When one of them fails, those waiting behind it are dropped, and the user hears so. `rejectTransaction(id, { reason })` with `'stale'` proposes it again, made on the workbook as it is now (an insertion moved below rows a co-editor inserted above it, a sort computed again), under a new id; when it no longer fits (its rows were deleted) it is dropped and the user hears so, as for `'denied'` and `'gave-up'`. Cell edits, formats, widths, frozen panes and rules still apply at once; a refused one is rolled back with `rejectTransaction(ids, { reason: 'denied', restore? })` (by default its `inverse`), taken out of the undo history and announced. Programmatic calls (`insertRows()`, `sort()`, `addSheet()`, …) apply at once (`applied: true`) in every mode, so the grid never has to roll back a structural change it showed the user, except that a programmatic one a server refuses can only be undone by reloading.

An action asked for while another waits comes out as with a server that answers at once. When the user selected cells anew after asking for the one that waits, or the action names its rows or column itself (a menu, a dialog), it is for the cells they saw then, and goes along with them over what is made before. When they didn't (the same key pressed twice), it is for what is selected once the one before is made: a second deletion takes the next row. What depends on the data (the block a sort is over, whether it has a header) is worked out in its turn. The user's checks and the `before-…` event come then too. Not done, with an announcement of why:

- an action whose cells are gone in its turn, or the column a sort is by, or whose rows an earlier sort took apart;
- a deletion of rows or columns among which a co-editor inserted others, which the user hasn't seen;
- what was asked for after an action that failed and was meant for what it would have left selected;
- an action on a sheet that isn't shown any more, while the user types or has a dialog open;
- any that waits once the grid is made read-only or its sheet is protected;
- a row for a table when another one has taken the free row below it;
- renaming a sheet to a name that another sheet only gives up with a change that still waits, and a table with the name of one that waits.

Turning `collaborative` off makes what waits at once, in order, undo and redo included, and emits it with `applied: true`; an answer to the old proposal that comes later is ignored. End the session first (`session.dispose()`) when nobody will answer any more, so that nothing is kept waiting.

Undoing everything gives the workbook as it was at the start, whatever waited. Where that needs it, all that was made while a row or column change or a sort waited is undone after that change, in the order it was made, and what was undone meanwhile can't be redone. That is so when any of it

- wrote to cells the change deletes, or formulas that refer to such cells,
- was more than values and formats of cells: a comment, merged cells, a size, hidden rows or columns, a filter, a conditional format or a validation rule.

It is always so while a change of a table waits. Also:

- Undoing a row or column change that waited can be redone even after an edit made while the undo waited.
- An undo of an edit that waits leaves a cell alone that the user writes to again before its turn. What was in the cell before that edit can't be brought back by undoing then, the one exception to getting back to the start.

**What is open while others edit.** An open edit, a dialog, a menu, a popup and an unsent comment follow the cells they are for when rows, columns, a sheet's name or (comments) a sort move them, and so do the references typed in them, also in a formula that is only half typed (text that only looks like a cell, such as `Q4` in the text a rule looks for, stays); what is saved goes to the cells where they are by then. When the cells are deleted, or the workbook is loaded again with `preserveView`, what is open closes and the user hears why, and that typed text is lost if it is. The focus goes to the active cell. What is still typed then was meant for the text that is gone, so it does nothing until the user does something else: a navigation key, a click, Enter, F2 or Escape. The announcement says so, and a note over the grid (`part="lost-edit-note"`, hidden from screen readers, which have heard it) for as long as it is so. Names of tables and columns that a co-editor changes are not rewritten in what is typed; saving then says what is wrong. An unsent comment does not go along with cells that are cut and pasted.

**`CollabSession`** wires a grid to such a server; it is in both entries, transport-agnostic and DOM-free (it drives the grid through the `CollabGrid` interface, which the element implements, so it can be tested without a browser):

```js
import { CollabSession } from 'y11n-spreadsheet';

sheet.collaborative = true;
sheet.loadWorkbook(doc.snapshot);                // the workbook at doc.head
const session = new CollabSession(sheet, {
  connectionId: hello.connectionId,
  head: doc.head,
  lastStructuralSeq: doc.lastStructuralSeq,
  submit: (s) => fetch(`/spreadsheets/${id}/transactions`, { method: 'POST', body: JSON.stringify(s) }),
  authorName: (userId) => people.get(userId)?.name,
  onResyncNeeded: async () => session.resync(await loadSnapshot()), // { workbook, head, lastStructuralSeq }
});
stream.onMessage((message) => session.receive(message));     // { type: 'tx' | 'reject' | 'resync', … }
```

The server it expects (ERP ADR-0089, ADR-0091): a submission is `{ connectionId, txId, base, sequenced, ops }`; it is refused if `base > head`, if `base < lastStructuralSeq` (any operation: its coordinates are stale) or if it is sequenced and `base < head`, and otherwise gets `seq = head + 1`. Every accepted transaction comes back on the stream as `{ type: 'tx', seq, base, txId, sequenced, ops, author }`, the submitter's own included (that is its confirmation); a refusal, `{ type: 'reject', txId, reason, head, lastStructuralSeq }`, only to the submitter, after every lower-numbered `tx`; `{ type: 'resync' }` when the client must reload. Resending a `txId` that was taken answers with that transaction again rather than taking it twice; the session sends the same operations under it again, never others.

What the session does: one transaction in flight, the cell changes made meanwhile sent together after it; a co-editor's write to a field that a change still waiting also writes is held back (the waiting change comes after it and wins) and is what a refused change gives way to; each structural operation received moves the waiting changes, their inverses and what is held back; a proposal not sent yet is made again after anything arrives; a change refused as stale (`isRetriable`, by default `STALE_BASE` and `STALE_STRUCTURE`) is resent, moved, up to `maxRetries` (5) times, then rolled back with an announcement; any other refusal rolls it back (a proposal is dropped). A gap in the stream, `resync`, or a programmatic structural change overtaken by others calls `onResyncNeeded`; `resync(snapshot)` loads it with `loadWorkbook(…, { preserveView: true })` and makes the waiting cell changes again on it, or drops them, announced, when structural changes it never saw came between; messages that arrive between `onResyncNeeded` and `resync()` are kept and applied after the snapshot, so it may be older than the last of them; a snapshot older than what the grid shows is brought forward with the transactions that came in, and where the session doesn't have them, ignored or, when one is needed, asked for once more; the change that was in flight is resent under the same `txId`, as it was, and shown again once the server answers (it may be in the snapshot already). A programmatic structural change refused or overtaken is lost with the reload, and so are the cell changes made after it. An open edit goes on over a reload, unless structural changes that the session never saw came between.

`session.error` is `null` until a transaction or a snapshot can't be read (a newer version made it) or can't be applied. The session then stops: it sends nothing and takes nothing, and the head stays before that transaction. Cell changes made meanwhile wait; proposals are refused (`'gave-up'`), those that wait and those made later, so that the user hears that they are not made and undo doesn't wait for them. `onError(error)` is called once, to tell the user and make the grid read-only, say; without it `receive()` and `resync()` throw the error. `resync(snapshot)` with one this version can read lets it go on, with the changes made meanwhile; usually the page has to be reloaded for a newer version.

`createMemorySequencer(initialWorkbook, { manual?, authorize? })` is that server in memory, for tests, demos and grids on one page: `connect({ author, onMessage, manual? })` gives each client a connection (`submit`, `deliver(n)`); `process(n)` takes held submissions, `rejectNext(reason?, connectionId?)` forces a refusal, `requestResync(connectionId)` asks for a reload, and `log`, `workbook()` and `snapshot()` show what it holds.

### Presence

Where co-editors are is not part of the workbook: your app relays it. Each grid fires `presence-change` (bubbles, composed) when its own user's place changes: the sheet shown, the active cell, the selection, or an edit starting or ending; never when nothing changed, and once when the grid first renders. The detail (`PresenceChangeDetail`) is `{ sheet, activeCell, range, editing }`: `sheet` is the sheet's id (`getSheetId()`), `activeCell` a `"row:col"` key, and while a cell is edited they are the edited cell's, even when another sheet is shown to pick a reference. It can fire on every arrow key, so throttle what you send.

```js
sheet.addEventListener('presence-change', (e) => presenceChannel.send({ id: me.id, name: me.name, ...e.detail }));
presenceChannel.onUpdate((everyoneElse) => {
  sheet.collaborators = everyoneElse; // [{ id, name, color?, sheet, activeCell, range?, editing? }]
});
```

`collaborators` (`Collaborator[]`, a property only) shows each co-editor whose sheet is shown with an outline in their colour around their active cell and a name tag in its top right corner ("Ana", or "Ana +1" when two are on one cell, someone editing first), so the colour never carries who it is alone. Both sit inside the cell, so they stay visible in frozen panes and at the sheet's edges, and they come and go with virtual rendering. A collaborator without a `color` gets one from their `id`; the tag's text is white, so pick colours it reads on. In forced-colours mode the outline is dashed and the tag bordered. Assign a new array when anything changes (the grid compares by identity and never changes yours); entries on another sheet, or a sheet or cell this grid does not have, are not drawn. `range` is not drawn yet.

Screen readers hear who is on a cell when they land on it, after its value (", Ana is here", ", Bo is editing", ", Ana and Bo are here"); joining, leaving and moving are silent. Alt+Shift+P announces everyone's position ("Ana: Sheet1 B3, editing. Bo: Sheet2 A1.", or "No one else is here"). `goToCollaborator(id)` shows their sheet and makes their active cell the active one, as a user's navigation does (an open edit is committed first); it returns `false` for an unknown id, or a sheet or cell this grid does not have.

## Types

All types are exported for TypeScript consumers:

```ts
import type {
  CellData,          // { rawValue, displayValue, type, format?, readOnly?, unlocked?, spill?, spilledFrom?, array? }
  CellArray,         // { rows, cols, values: CellArrayItem[] }: the values of a cell that holds several, row by row
  CellArrayItem,     // string | number | boolean | null | CellArray
  CellCoord,         // { row, col }
  GridData,          // Map<string, CellData>
  SelectionRange,    // { start: CellCoord, end: CellCoord }
  FormulaContext,    // { getCellValue, getRangeValues, cell?, sheet? }
  FormulaFunction,   // (ctx: FormulaContext, ...args: unknown[]) => unknown
  FormulaFunctionOptions, // { args?: FormulaArgumentKind[], volatile? }
  FormulaArgumentKind,    // 'number' | 'text' | 'value' | 'array' | 'reference'
  CellChangeDetail,
  SelectionChangeDetail,
  SelectionInfo,         // { range, activeCell }: what getSelection() returns
  HistoryChangeDetail,   // { canUndo, canRedo }
  ToolbarItem,           // 'undo' | 'bold' | 'filter' | ...: a control of <y11n-toolbar>
  ToolbarGroup,          // 'history' | 'clipboard' | 'font' | 'alignment' | 'number' | 'styles' | 'cells' | 'data' | 'objects' | 'view'
  ToolbarItemSpec,       // ToolbarItem | ToolbarGroup | '|'
  FormatActionDetail,    // { action, value? }
  ConditionalFormatActionDetail, // { action }
  ToolbarActionDetail,   // { action: ToolbarAction, tab? }
  DataChangeDetail,
  BeforeChangeDetail,    // { changes: ProposedChange[], operation }
  CellEditStartDetail,   // { cellId, value }
  ValidationErrorDetail, // { errors: [{ cellId, value, message }], operation }
  StructureChangeDetail, // { axis, kind, index, count, source }
  SortDetail,            // { range, keys: [{ col, direction }], hasHeader, source }
  SortKey,               // { col, direction? }
  SortOptions,           // { hasHeader? }
  SortDirection,         // 'ascending' | 'descending'
  ColumnResizeDetail,    // { columns: [{ col, width }], defaultWidth?, source }
  RowResizeDetail,       // { rows: [{ row, height | null }], defaultHeight?, source }
  VisibilityChangeDetail, // { axis, hidden: [[from, to]], source }
  CellFormat,            // see Cell formats
  NumberFormatOptions,   // { type, decimals?, currencySymbol?, thousandsSep?, datePattern?, code? }
  CellBorders,           // { top?, right?, bottom?, left? }: BorderEdge each
  BorderEdge,            // { style: BorderStyle, color? }
  BorderPreset,          // 'none' | 'all' | 'outline' | 'inside' | 'insideHorizontal' | 'insideVertical' | BorderSide
  CellFormatChange,      // a CellFormat whose borders may be null: setCellFormat(), setRangeFormat()
  FormatChangeDetail,    // { cellIds, format, borders?, unlocked?, source }
  FormatTab,             // 'number' | 'alignment' | 'font' | 'border' | 'fill' | 'protection'
  OverflowNumbers,       // 'fit' | 'clip'
  ShortcutId,            // 'formatCells' | 'hideRows' | 'unhideRows' | 'comments'
  LineCommand,           // 'rowHeight' | 'columnWidth' | 'hideRows' | ...: isCommandAllowed()
  FreezeChangeDetail,    // { rows, cols, source }
  FilterColumn,          // { col, values }
  FilterInfo,            // { range, columns, hiddenRows, table? }
  FilterTarget,          // { table?: name | id | null }: which of several filters
  FilterChangeDetail,    // { range | null, columns, hiddenRows, table?, sheet?, source }
  SheetValidation,       // { id, ranges, type, operator?, formula1?, formula2?, values?, ignoreBlank?, dropdown?, prompt?, error? }
  ValidationInput,       // the same with an optional id: addValidation()
  InvalidCell,           // { cell, rule: id, message }: getInvalidCells(). In y11n-spreadsheet/engine: { sheet, cell, rule }, of HeadlessWorkbook.validate()
  BeforeValidationChangeDetail, // { action, sheet, ranges, validation? }
  SheetComment,          // { id, cell, author: { id?, name }, text, at, edited?, parent?, resolved? }
  CommentThread,         // what commentThreads(comments) gives
  BeforeCommentChangeDetail, // { action, sheet, comments, text? }
  GoalSeekOptions,       // { cell, value, changing, apply?, maxSteps?, tolerance? }
  SheetScenario,         // { id, name, comment?, cells: [{ cell, value }] }
  BeforeScenarioChangeDetail, // { action, sheet, id?, name }
  MergeKind,             // 'center' | 'cells' | 'across': mergeSelection()
  MergedRange,           // { range, anchor, display, rows, cols }: mergeAt()
  SheetMerge,            // { id, range }: merged cells as stored
  BeforeMergeChangeDetail, // { action, sheet, range, cleared }
  AddSlicerOptions,      // { table?, pivot?, field, title?, cell?, width?, height?, columns?, sort?, sheet? }
  SlicerChanges,         // { title?, cell?, width?, height?, columns?, sort? }: updateSlicer()
  SheetSlicer,           // { id, source, field, title?, anchor, columns, sort }: getSlicers()
  BeforeSlicerChangeDetail, // { action, sheet, id }
  ObjectsChangeDetail,   // { list, sheet, source }: table-change, merge-change, comment-change, ...
  ConditionalFormatRule,        // { id, range, condition, format?, stopIfTrue?, label? }
  ConditionalFormatRuleInput,   // the same, with an optional id
  ConditionalFormatCondition,   // { type: 'cellValue' | 'text' | ... | 'iconSet', ... }
  ConditionalFormatStyle,       // { bold?, italic?, underline?, strikethrough?, textColor?, backgroundColor? }
  ConditionalFormatResult,      // { format, labels, ruleIds, dataBar?, icon?, scale? }
  ConditionalFormatPreset,      // 'duplicates' | 'aboveAverage' | 'top10' | 'colorScale' | ...
  ConditionalFormatChangeDetail, // { rules, source }
  ConditionalThreshold,         // { type: 'min' | 'max' | 'number' | 'percent' | 'percentile', value? }
  ConditionalColorStop,         // ConditionalThreshold & { color }
  ConditionalIconSetName,       // 'arrows3' | 'arrows5' | 'shapes3' | 'symbols3' | 'bars5'
  AddSheetOptions,       // { data?, rows?, cols?, index?, activate?, id?, local?, meta? }
  SheetSizeOptions,      // { rows?, cols? }: replaceSheetData() and HeadlessWorkbook.setSheetCells()
  SheetInfo,             // { id, name, local? }
  Workbook,              // { format: 'y11n-workbook', version: 1 | 2 | 3, sheets, names?, protection?, calcLocale?, meta? }
  WorkbookSheet,         // { id, name, rows, cols, cells, local?, frozenRows?, frozenCols?, colWidths?, filter?, conditionalFormats?, protection?, meta?, ... }: see Saving and loading workbooks
  WorkbookCell,          // { rawValue, format?, readOnly?, unlocked? }
  WorkbookName,          // { name, refersTo, sheet: sheet id | null }
  WorkbookLimits,        // { sheets, rows, cols, cellsPerSheet, cells, rawValueLength, formulaLength, names, conditionalFormatsPerSheet, objectsPerSheet, metaBytes }
  WorkbookProblem,       // { path, message }: one entry of WorkbookError.problems
  WorkbookLoadDetail,    // { sheets: SheetInfo[], activeSheet }
  ResolvedName,          // { sheetId, sheet, start, end }: resolveName()
  RecalculateDetail,     // { changes: Record<sheetId, string[]> }: `recalculate` event
  ViewportRange,         // { sheetId, sheet, startRow, endRow, startCol, endCol }: getViewport()
  LoadWorkbookOptions,   // { sheetCells?, preserveView?, preserveHistory?, preserveEdit?, limits? }
  GetWorkbookOptions,    // { omitCells? }
  CellValue,             // number | string | boolean | null | CellArray | { error }: FormulaEngine.cellValue()
  RenderedCell,          // { key, ref, raw, value, type, display, error?, spilledFrom?, spill?, borders?, rowSpan?, colSpan? }
  RenderedSheet,         // { id, name, rows, cols, cells: RenderedCell[], rowHeights?, colWidths?, hiddenRows?, hiddenCols?, merges?, ... }
  HeadlessLoadOptions,   // { functions?, now?, sheetCells?, limits?, deadline?, maxBytes?, maxSteps? }
  FormulaEngineOptions,  // { now?, calcLocale?, deadline?, maxBytes?, maxSteps?, filteredRows?, hiddenRows? }
  EvalTimeoutError,      // thrown when evaluation passes `deadline`
  EvalLimitError,        // an EvalTimeoutError: formulas take more than `maxBytes` or `maxSteps`
  LiteralValue,          // string | number | boolean | Date | null | undefined
  SheetChangeDetail,     // { sheet, previous, source }
  SheetsChangeDetail,    // { sheets, kind: 'add' | 'remove' | 'rename' | 'move', sheet, previous?, source }
  DefinedName,           // { name, refersTo, sheet }
  NamesChangeDetail,     // { names: DefinedName[], source }
  OperationDetail,       // { transaction: Transaction, inverse?: Operation[] }: the operation event
  ApplyRemoteOptions,    // { author?, onSkip? }: applyRemote()
  Collaborator,          // { id, name, color?, sheet, activeCell, range?, editing? }: collaborators
  PresenceChangeDetail,  // { sheet, activeCell, range, editing }: the presence-change event
  SheetProtection,       // { allowFilter?, allowComments? }: setSheetProtection()
  ProtectionChangeDetail, // { kind: 'sheet' | 'cells' | 'structure', sheet, protection, structureProtected, range?, unlocked? }
  ListConversionDetail,  // { cellIds, toList, source }
  ListItem,              // string | number | boolean
  CellValidator,
  ValidationRule,        // { sheet, range, type: 'list', values } or { sheet, range, type: 'number', min?, max? }
} from 'y11n-spreadsheet';
```

Utility functions for coordinate conversion, dates, and delimited text:

```ts
import { cellKey, parseKey, colToLetter, letterToCol, refToCoord, coordToRef } from 'y11n-spreadsheet';

cellKey(0, 0)         // "0:0"
parseKey("0:0")       // { row: 0, col: 0 }
colToLetter(0)        // "A"
letterToCol("AA")     // 26
refToCoord("B3")      // { row: 2, col: 1 }
coordToRef({row:0, col:0}) // "A1"

import { dateToSerial, dateSerialToDate, parseDelimited, serializeDelimited } from 'y11n-spreadsheet';

dateToSerial(2024, 0, 1)          // 45292 (month is 0-indexed)
parseDelimited('a,"b,c"\n1,2')    // [['a', 'b,c'], ['1', '2']]
serializeDelimited([['a', 'b,c']]) // 'a,"b,c"'

import { adjustFormulaForStructureChange } from 'y11n-spreadsheet';

adjustFormulaForStructureChange('=SUM(A1:A3)', { axis: 'row', kind: 'insert', index: 1, count: 1 })
// '=SUM(A1:A4)'

// With several sheets, the third argument names the formula's sheet and the sheet that changed
adjustFormulaForStructureChange('=SUM(Data!A1:A3)+A2', { axis: 'row', kind: 'insert', index: 1, count: 1 },
  { formulaSheet: 'Summary', changedSheet: 'Data' })
// '=SUM(Data!A1:A4)+A2'
```

Helpers for number format codes and borders:

```ts
import { formatNumber, formatCodeProblem, formatCodeOf, optionsForCode, numberFormatKind, borderPreset, mergeFormat } from 'y11n-spreadsheet';

formatNumber(-1234.5, { type: 'custom', code: '#,##0.00;(#,##0.00)' }) // '(1,234.50)'
formatCodeProblem('0.00"x')               // { reason: 'quote', position: 4 }; null for a code that can be read
formatCodeOf({ type: 'percent', decimals: 1 }) // '0.0%': the code of any number format
optionsForCode('0.00%')                   // { type: 'percent', decimals: 2 }: the simplest format that says the same
numberFormatKind({ type: 'custom', code: 'd mmm' }) // 'date'
borderPreset(range, 'outline', { style: 'thin' }) // Map of cell key → { top?, right?, bottom?, left? }, the cells around the range included
mergeFormat({ bold: true }, { borders: { top: { style: 'thin' } } }) // a format with a change made to it
```

`parseFormatCode()`, `renderNumber()` and `renderText()` give the text together with the color and whether a minus sign is missing from it, and `builtinFormatCode(id)` / `builtinFormatId(code)` the formats Excel files refer to by number.

Helpers for lists, sheet names and formula text:

```ts
import { listToFormula, listItemsOf, listToText, parseListText } from 'y11n-spreadsheet';

listToFormula(['Ann', 'Bob', 3])          // '={{"Ann";"Bob";3}}', the rawValue of a list
listItemsOf('={{"Ann";"Bob";3}}')         // ['Ann', 'Bob', 3]; null for a value that isn't a list
listToText(['Ann', 'Smith, J', '007'])    // 'Ann, "Smith, J", "007"', the text a list is edited as
parseListText('Ann, Bob, "Smith, J", 3')  // ['Ann', 'Bob', 'Smith, J', 3]

import { validateSheetName, isValidName, renameSheetInFormula, renameNameInFormula } from 'y11n-spreadsheet';

validateSheetName('a/b', [])              // 'A sheet name cannot contain : \ / ? * [ or ]'
validateSheetName('Data', ['Summary'])    // null: the name is fine
isValidName('tax')                        // true: usable as a defined name ('A1' is not)
renameSheetInFormula('=Data!A1', 'Data', 'My data') // "='My data'!A1"
renameNameInFormula('=SUM(sales)&"sales"', 'sales', 'revenue') // '=SUM(revenue)&"sales"': text in quotes is left alone

import { parseFormula, tokenizeFormula, mapFormulaReferences, formatReference } from 'y11n-spreadsheet';

parseFormula('A1+2')                      // the syntax tree (FormulaNode) of a formula, given without its '='
tokenizeFormula('Data!A1+2')              // its tokens (FormulaToken[]), with offsets and parsed references
mapFormulaReferences('=Data!A1+B2', (ref, text) => text.sheet + '$' + formatReference(ref))
// '=Data!$A1+$B2': rewrite every reference, leaving the rest of the formula as written
```

## Exports

The package has five entries. `y11n-spreadsheet` registers the custom elements and exports everything. `y11n-spreadsheet/standalone` is the same as one file with Lit bundled into it, for a page that loads the grid lazily from a bundle with its own copy of Lit (a shared `lit` import there would make the bundler import the page's entry chunk a second time); it imports nothing, so it is about 450 KB gzipped. `y11n-spreadsheet/engine` exports only what works without a browser (no custom elements, no Lit, no DOM): the formula engine, `HeadlessWorkbook` and `renderWorkbook`, `parseWorkbook`, `migrateWorkbook`, `WorkbookError`, `DEFAULT_WORKBOOK_LIMITS`, `literalCell`, `displayText`, `plainNumber`, the [operations](#collaboration-operations) functions, the types and every helper below except `SelectionManager`, `ClipboardManager` and `findDataEdge`. See [Using the engine on a server](#using-the-engine-on-a-server). `y11n-spreadsheet/chart` is `<y11n-chart>` alone (see [Charts](#charts)). `y11n-spreadsheet/xlsx` reads and writes Excel files (see [Excel files](#excel-files)) and also works without a browser. The main entry loads the dialogs, the comment card and the drawing of charts when they are first used.

The package also exports internal modules if you need them standalone:

```ts
import { FormulaEngine } from 'y11n-spreadsheet';
import { SelectionManager } from 'y11n-spreadsheet';
import { ClipboardManager } from 'y11n-spreadsheet';
import { Y11nFormulaBar } from 'y11n-spreadsheet';
import { Y11nToolbar, TOOLBAR_GROUPS, TOOLBAR_ITEMS } from 'y11n-spreadsheet';
import { Y11nConditionalFormatDialog } from 'y11n-spreadsheet';
import { Y11nSheetTabs, Y11nNameManager } from 'y11n-spreadsheet';

// Conditional formatting without the component: validate rules and evaluate them over your own data
import { ConditionalFormatEvaluator, normalizeConditionalRule, describeCondition } from 'y11n-spreadsheet';

// The values formulas compute with: arrays, references and LAMBDA functions
import { RangeValue, RefValue, LambdaValue } from 'y11n-spreadsheet';

// How text is compared ignoring case: foldCase('İSTANBUL') === foldCase('istanbul')
import { foldCase } from 'y11n-spreadsheet';

// Numbers, dates and formulas as a reader of another locale writes them (see Localisation)
import { resolveLocale, defineLocale, formatGeneral, parseLocalInput, canonicalLiteral } from 'y11n-spreadsheet';
import { localizeFormula, canonicalizeFormula, FOLDED_TEXT_ORDER } from 'y11n-spreadsheet';
```

`FormulaEngine` works without the component, on one or more `GridData` maps:

```ts
const engine = new FormulaEngine();        // starts with one sheet, 'Sheet1'; new FormulaEngine({ now }) sets the clock of NOW() and TODAY(), { calcLocale: 'tr-TR' } the calculation locale
engine.setData(data);                      // the cells of the active sheet
engine.setSheetSize(100, 26);              // bounds spills and whole-column references
engine.addSheet('Data', otherData);
engine.defineName('tax', '=0.19');
engine.recalculate();                      // computes displayValue and type, and spills arrays into the maps
engine.changes                             // Map of sheet name → keys of the cells the last recalculation changed
engine.spillRange('0:2')                   // { rows: 3, cols: 1 }, or null when the cell doesn't spill
engine.blockedSpill('0:6')                 // for a formula showing #SPILL!: the size its result needs; null otherwise
engine.referenceOf('Data!A1:C3')           // { sheet: 'Data', start: { row: 0, col: 0 }, end: { row: 2, col: 2 } }
engine.referenceOf('tax')                  // null: not a reference, or a name that doesn't stand for cells

engine.evaluate('=SUM(A1:A3)')             // { displayValue: '6', type: 'number' }
engine.evaluateValue('=SUM(A1:A3)')        // 6: the value instead of its text
engine.evaluateValue('=A1:A3*2')           // a RangeValue: { values: [2, 4, 6], rows: 3, cols: 1 }
engine.evaluateValue('=1/0')               // '#DIV/0!'
engine.evaluateCommitted('=A1>0')          // against the results of the last recalculation: precedents are not computed again
engine.cellValue('0:0')                    // the cell's value with full precision: 0.1 + 0.2 is 0.30000000000000004, its text '0.3'
engine.replaceSheets([{ name: 'A', data, rows: 100, cols: 26 }], [{ name: 'tax', formula: '=0.19', sheet: 'A' }])
                                           // every sheet and name at once, keeping custom functions
```

`setData()`, `updateData()`, `recalculateAffected()`, `evaluate()` and `evaluateValue()` take a sheet name as an optional argument (default: the active sheet, set with `setActiveSheet()`). `<y11n-sheet-tabs>` holds no sheets itself: give it `sheets` (`[{ id, name }]`) and `activeId`, and apply the `sheet-select`, `sheet-add`, `sheet-rename`, `sheet-remove` and `sheet-move` events it fires (their detail types are exported as `SheetSelectDetail`, `SheetRenameDetail`, `SheetRemoveDetail` and `SheetMoveDetail`).

`<y11n-name-manager>` works the same way: give it `names` (`DefinedName[]`), `sheets` (the sheet names), `activeSheet`, `selectionRef` (what a new name refers to at first) and `status` (the outcome to announce), and apply its `name-save` (`NameSaveDetail`: `{ name, refersTo, sheet, previous? }`), `name-remove` and `name-go` (`{ name }`) and `name-close` events.

The Name Box is part of `<y11n-formula-bar>`: set `selectionLabel` to show a name instead of `cellRef`, and `names` for its suggestions. It fires `name-box-commit` (`NameBoxCommitDetail`: `{ value }`) on Enter and `name-box-cancel` on Escape; `resetNameBox()` shows the selection again and `focusNameBox()` focuses the box. In the formula bar's shadow root the Name Box is `input.name-box` and the formula input is `textarea.formula-input`. It grows to `max-field-height` (200 px) while it is edited. Alt+Enter starts a new line in it and fires `formula-bar-line-break`; with the property `lineBreaks` set to false it commits like Enter.

## Known limits

What was not checked for this release:

- Excel files were not opened in Excel. The files the converter writes were read by openpyxl, and opened, computed and saved again by LibreOffice, whose file was read back. What Excel makes of them is untested, and so is reading files with everything a real Excel puts into them. The same goes for pasting between the grid and Excel, which follows the HTML Excel is known to write.
- Number format codes follow Microsoft's description and what is known of Excel's behavior; the expected results of the tests were not computed by Excel.
- No screen reader was run. The accessibility tree, names, announcements and axe's rules are tested in Chromium; NVDA, JAWS and VoiceOver were not tried with what is new.
- The end-to-end tests run in Chromium only, with forced colors emulated. Firefox, Safari, contrast themes of Windows and real touch devices were not tried.
- The Turkish texts were not read by a native speaker.

What works differently from Excel, or isn't there:

- Validation also checks pastes and fills. Rows fit their content on each reader's device, so heights can differ a little between readers.
- A cell has one thread of comments, and comments are plain text, without mentions.
- Rows and columns can't be grouped, sheets can't be hidden, and there are no images, links, rich text within a cell, or print layout.
- Goal seek changes one cell; there is no Solver and no iterative calculation.
- Merged cells can be sorted only when every row is merged alike, and tables can't have them (nor in Excel). Rows don't grow for text merged over several of them, as in Excel.
- A slicer filters one table or pivot table, not several at once, and there are no timelines.
- Right-to-left layout is not supported.
- Touch keyboards have no way to start a new line in a cell.
- Pivot tables, timelines and other parts of an Excel file that are not carried over are listed under [Excel files](#excel-files).

---

## Contributing

### Prerequisites

- Node.js 22+
- npm

### Setup

```bash
git clone <repo-url>
cd accessible-spreadsheet-component
npm install
npx playwright install  # for E2E tests
```

### Development

```bash
npm run dev        # Vite dev server at http://localhost:5173
npm run storybook  # Storybook at http://localhost:6006
```

The `index.html` at the project root has a test harness.

Storybook is the getting-started site. It has three parts: **Getting Started** (installation and a five-step tutorial), **Examples** (one runnable file per feature, shown in the Code panel next to the result) and **Reference** (the sections of this README, plus the list of every formula function).

To add an example, write `stories/examples/<name>.ts`: a default-exported function that returns the element to show, with a comment at the top saying what it demonstrates. Import the package as `'y11n-spreadsheet'` and use only its public API, since the file is displayed as it is. Then add a story for it in the group's `stories/*.stories.ts` with `parameters: example('<name>')`, and its id to `e2e/storybook-a11y.spec.ts`.

### Testing

Automated tests cannot run a screen reader. Before a release that touches them, check by hand with NVDA and JAWS (Windows) and VoiceOver (macOS): entering and leaving a table and a pivot table; a table growing while you type below it; reading a chart in browse mode, moving through its points (each should be read once, with its position) and leaving with Escape; the insert dialogs; the Format cells dialog and its tabs; the cell menu with entries that are disabled and say why; moving over hidden rows; a cell with a validation rule, its input message and a refused value; the comment card, a reply and a co-editor's comment arriving; goal seek while it searches; moving onto and off merged cells, and one that hides values; choosing values in a slicer, several too, and hearing the result; and Alt+Enter in both editors, with Up and Down between the lines. None of this was done for 2.4 (see [Known limits](#known-limits)).

Check by hand in Excel too, since it can't run here: a workbook with every feature written with `writeXlsx()`, opened and saved there, and read back.

```bash
npm test                 # Unit tests (Vitest)
npm run test:watch       # Unit tests in watch mode
npm run test:e2e         # E2E tests headless (Playwright)
npm run test:e2e:headed  # E2E tests in visible browser
npm run test:e2e:ui      # E2E tests with Playwright UI
npm run typecheck        # TypeScript type checking
npm run check:xlsx-interop # after a build: opens files of the converter in LibreOffice and openpyxl (needs both; not part of CI)
```

### Project structure

```
src/
  index.ts                          # y11n-spreadsheet: engine.ts plus the components
  engine.ts                         # y11n-spreadsheet/engine: what works without a DOM
  xlsx.ts                           # y11n-spreadsheet/xlsx: readXlsx(), writeXlsx()
  chart.ts                          # y11n-spreadsheet/chart: <y11n-chart> alone
  types.ts                          # Types & coordinate utilities
  y11n-spreadsheet.ts               # Main component: state, history, wiring
  grid/                             # What the component is made of
    axis-layout.ts, window.ts       # Sizes and hidden lines of an axis; scrolling and what is in view
    styles.ts, cell-look.ts, cell-text.ts, cell-borders.ts # How cells look
    parts/                          # Popups and panels inside the grid: find bar, filter menu, pickers, managers
    objects-host.ts                 # What an extension may ask of the grid, and the grid of it
    extensions/                     # Tables, pivots, charts, formats, sizes, validation, comments, what-if, merged cells, slicers in the grid
  objects/                          # What every kind of sheet object needs: storage, order, commands
  tables/ pivot/ charts/ merges/ slicers/ validation/ comments/ whatif/ lines/ # Features without a DOM; none imports another
  sheet-objects.ts                  # The list of object kinds
  formats/                          # Number format codes, borders, contrast, formats in words
  engine/                           # Parser, functions, formula engine, workbook format, HeadlessWorkbook
  xlsx/                             # The Excel converter: zip, XML, and read/ and write/, loaded separately
  collab/                           # Operations, applying and transforming them, CollabSession
  components/                       # Toolbar, formula bar, sheet tabs, menu, chart and dialogs (loaded when opened)
  controllers/                      # Selection, clipboard, row fitting, drag to resize, what floats over the grid
  directives/inline-style.ts        # styleMap that never writes a style attribute (strict CSP)
  locale/  i18n/                    # Locales; the grid's text, one file per part in English and Turkish
  utils/                            # References, sorting, series, typed input, delimited text, ...
  **/__tests__/                     # Unit tests beside the source
e2e/                                # Playwright E2E tests (e2e/csp/: the page csp.spec.ts serves under a strict CSP)
stories/
  guides/                           # Getting Started pages (MDX)
  examples/                         # One file per example: what a story runs and what its Code panel shows
  reference/                        # Reference pages (MDX), made of sections of this README
  support/                          # example(): story parameters for an example file; readmeSection()
  *.stories.ts                      # One per example group
```

### Build

```bash
npm run build  # Outputs ES module to dist/
```

The build externalizes `lit` as a peer dependency and produces `dist/index.js`, `dist/engine.js`, `dist/chart.js` and `dist/xlsx.js` (code they share is in `dist/chunks/`) with TypeScript declarations, then `dist/standalone.js` in a separate single-entry build with Lit bundled (`vite.standalone.config.ts`, which refuses a chunk that imports anything; `node scripts/check-standalone-dist.mjs` checks the result). `node scripts/check-engine-dist.mjs` then loads `y11n-spreadsheet/engine` from `dist/` in plain Node and fails if it reaches Lit or defines elements; `npm run typecheck` also compiles `src/engine.ts` without the DOM library (`tsconfig.engine.json`), and `src/xlsx.ts` likewise (`tsconfig.xlsx.json`). `node scripts/check-xlsx-dist.mjs` checks that the converter runs in plain Node and stays within its size.

## License

MIT
