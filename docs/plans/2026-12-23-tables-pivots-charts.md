# Tables, pivot tables and charts

**Why.** The grid computes like Excel but has none of the three things people build *on* a sheet of
data: tables that grow and are referred to by name (`Sales[Amount]`), pivot tables, and charts. This
plan adds all three (and sparklines), in one release (2.3.0), without breaking a 2.2 host.

**Measures.** The plan is reviewed for accessibility, Excel feature parity, compatibility and modularity.

## 1. Design in one page

| Feature | What is stored | What computes it | What is new in the UI |
|---|---|---|---|
| Table | A small object on the sheet: id, name, range, totals row, style | The engine: `Sales[Amount]` resolves to a reference | Table dialog, growing, totals row, banding, cell menu |
| Pivot table | A `GROUPBY` / `PIVOTBY` formula in one cell, which spills, plus a small object for what a formula can't hold (name, number formats, style) | The engine | Field-list dialog that writes the formula and reads it back |
| Chart | An object on the sheet: type, source (formula text), titles, position | Pure functions: values → model → geometry | `<y11n-chart>`, chart dialog |
| Sparkline | An object on the sheet: cells, source, type | The same pure geometry | Drawn in the cell, described in text |

1. **The truth stays in cells.** A table's column names are its header cells; its calculated columns and totals
   are the formulas in its cells. The object holds no copy of either, so nothing can get out of step.
2. **A pivot table is a formula.** It is always up to date, and values, undo, protection and storage of the
   formula need nothing new. The engine attaches a *layout* to the result (which rows are headers, subtotals,
   totals), from which styling, spoken context, `GETPIVOTDATA`, "Show details" and pivot charts are derived.
3. **Objects are plumbed once**, through a registry of kinds (tables, pivots, charts, sparklines).
4. **Sequenced actions are commands, not recorded writes.** A command ("grow Sales by 1 row") computes its
   operations on the workbook as it is when it is made, proposed again, undone or redone.

### Modules

```
src/objects/                 DOM-free, generic: names no feature
  kind.ts                    ObjectKind<T> (below)
  collection.ts              get / set / remove / canonical order / equality over any kind
  command.ts                 WorkbookView, Command, OperationsBatch: plan, stale-check, invert
src/tables/                  DOM-free
  table.ts                   SheetTable + its kind; names, totals formulas, styles
  columns.ts                 column names from header cells
  structured-refs.ts         resolve a parsed `T[[#Headers],[a]:[b]]` to a rectangle
  rewrite.ts                 rename table / column; qualify `[@a]`; structured refs -> A1
  operations.ts              apply / transform / invert / move over a structure change: setTable, removeTable, renameTable, renameTableColumn
  commands.ts                create, resize, grow, fill column, add row, totals, rename header, convert to range
src/pivot/                   DOM-free
  pivot.ts                   SheetPivot + its kind (name, value formats, style, anchor cell)
  group.ts  functions.ts     the grouping algorithm; GROUPBY, PIVOTBY, PERCENTOF, GETPIVOTDATA on the engine
  layout.ts                  reading an ArrayLayout: role, keys and spoken text of a cell
  model.ts                   PivotModel <-> formula; fields; details formula
src/charts/                  DOM-free
  chart.ts  sparkline.ts     SheetChart, SheetSparkline + their kinds
  data.ts                    source values -> ChartData
  scale.ts  geometry.ts      nice ticks; ChartData + size -> marks, and locate(series, point) for any point
  describe.ts  navigate.ts   summary and point text; the keyboard model as a pure state machine
src/sheet-objects.ts         composition: SHEET_OBJECT_KINDS = [tables, pivots, charts, sparklines], SheetObjects type
src/components/
  y11n-chart.ts              draws a ChartData; usable without a grid
  chart-svg.ts               marks -> svg templates, patterns, marker shapes
  y11n-menu.ts               a menu of commands (role=menu), used by the cell menu and Insert menu
  y11n-table-dialog.ts  y11n-pivot-dialog.ts  y11n-chart-dialog.ts     hold no document state, fire events
  modal.ts                   modal controller (trap, Escape, opener); the name manager moves to it too
src/grid/
  objects-host.ts            ObjectsHost and GridExtension (below)
  extensions/{tables,pivots,charts}.ts
src/i18n/ns/{tables,pivots,charts}.ts      en + tr
```

**Layers**, each importing only its own and earlier ones:

1. *Foundation*: `types`, `locale/`, `i18n/`, `utils/`, `engine/parser.ts`, `engine/values.ts`, `engine/calc-locale.ts`, new `engine/arrays.ts`, new `collab/operation-types.ts`, `objects/`
2. *Features*: `tables/ | pivot/ | charts/`, which don't import each other (`charts/data.ts` takes the pivot's `ArrayLayout` type, which lives in `engine/arrays.ts` beside `RangeValue`)
3. `sheet-objects.ts`
4. *Engine and collab*: `engine/{functions*,formula-engine,display,filter,workbook,headless}`, `collab/*`
5. *UI parts*: `directives/`, `controllers/`, `components/`
6. `grid/`   7. `y11n-spreadsheet.ts`, `index.ts`, `engine.ts`, `chart.ts`, `standalone.ts`

Moves that make this true, done first and re-exported from where they were: `isValidName` from `formula-engine.ts` to `parser.ts`; `Registrar`, `asArray`, `checkArraySize`, `MAX_ARRAY_CELLS` from `functions.ts` to `engine/arrays.ts`; the operation *types*, `isSequenced`
and `operationFields` from `collab/operations.ts` / `session.ts` to `collab/operation-types.ts`. `WorkbookCell` moves to `types.ts`, and so do the stored object *types* (`SheetTable`, `SheetPivot`, `SheetChart`, `SheetSparkline`), like `ConditionalFormatRule` today: they are the public JSON format, while everything that acts on them stays in its feature. Lexing and printing `T[…]` stays in `parser.ts` (a `STRUCT` token and a `struct` node); `tables/structured-refs.ts` only resolves it.

`src/__tests__/module-boundaries.test.ts` walks the import graph and fails on an import against this order or a cycle. Edges and cycles that exist today are a checked-in list which may only shrink. `import type` counts for the order, not for cycles.

### The seams

```ts
interface ObjectKind<T extends { id: string }> {
  key: string;                                          // the field in WorkbookSheet; narrowed in sheet-objects.ts
  limit: number;                                        // how many a user may have on a sheet
  normalize(input: unknown, ctx: NormalizeContext): T | null;   // validates; reports problems with paths
  clone(o: T): T;
  adjust(o: T, change: StructureChange): T | null;      // rows / columns inserted or deleted on its sheet
  mapFormulas(o: T, map: (formula: string) => string): T;       // source, relative source
  lastWriterWins: boolean;                              // true: setObject / removeObject; false: has its own operations
}

/** What a feature may ask of the grid. Nothing else is reachable from an extension. */
interface ObjectsHost {
  readonly view: WorkbookView;            // sheets, cells, objects, names, engine queries (read only)
  readonly l10n: Localization;
  readonly readOnly: boolean;
  readonly selection: { range: SelectionRange; active: CellCoord; sheet: string };
  run(command: Command, options: { announce?: string }): boolean;  // vet, apply or propose, record, emit
  refuse(key: Refusal): boolean;          // read-only and protection checks, announced
  select(sheet: string, range: SelectionRange): void;
  announce(text: string): void;
  openDialog(dialog: TemplateResult, onClose?: () => void): void;  closeDialog(): void;
  requestUpdate(): void;
}

/** What the grid asks of a feature. The grid loops over its extensions; it has no feature branches. */
interface GridExtension {
  cell?(row: number, col: number, cell?: CellData): CellDecoration | null;   // classes, style, graphic, srText
  announce?(cell: CellCoord, previous: CellCoord | null): { before?: string; after?: string } | null;
  headings?(cell: CellCoord): string[] | null;                 // Alt+Shift+H, instead of the host's headerRow
  divert?(batch: UserEdit): Command[];                         // before a user batch: take header edits out of it
  committed?(batch: UserEdit): Command[];                      // after a user batch: growth, calculated columns
  dataRegion?(cell: CellCoord): SelectionRange | null;         // sort, filter
  menu?(cell: CellCoord): MenuEntry[];                         // cell menu
  layer?(viewport: GridViewport): TemplateResult | null;       // charts
  key?(e: KeyboardEvent): boolean;
}
```

`_renderCell` and `_getAnnouncement` call `cell()` / `announce()` through one helper each, so features add no branch there. Budget: under 600 lines added to the 12,893 of `y11n-spreadsheet.ts`
(delegates, the host object, hook calls).

*What a new kind touches*, honestly: its own module, `sheet-objects.ts`, its extension, its strings and its exports. Storage, limits, `setObject`, structure changes, formula rewriting, diff, session
fields, undo and lifecycle are inherited. Only a kind whose meaning is workbook-wide (tables) adds operations of its own, in its own `operations.ts`, which `collab/operations.ts` and `apply.ts` dispatch to by type.

Several extensions combine by fixed rules, in the order tables, pivots, charts: `cell` and `announce` are merged, `menu` and `layer` concatenated, `divert` chained (each sees what the last left), `committed` all run (each command its own undo step, undone in reverse: growth first, then the column fill made on the grown table), `headings`, `dataRegion` and `key` take the first answer.

The engine takes features through three narrow seams: `setTables()` (structured references), `setSpillFormats()` (pivot number formats) and `RangeValue.layout?`, metadata a function may attach to its result. Array operations make a new `RangeValue`
without it, so only a cell whose *whole* result is a pivot has one.

## 2. Excel tables

**Object.** `{ id, name, range, totalsRow, style: { name, bandedRows, bandedColumns, firstColumn, lastColumn } }`. `range` includes header and totals row; at least one data row.
Ids are random (`utils/ids.ts` in the grid; callers of the pure modules pass them in), so two clients never mint the same one.

**Column names** are a pure function of the header cell's stored `rawValue` and number format, needing no evaluator, so the engine, `applyOperations` and the grid agree:
literal text as it is (line breaks as spaces); a number or date as `formatNumber()` shows it canonically; a text constant `="2024"` its text; any other formula or a blank `Column3`; a duplicate gets a number (`Amount2`).
Making a table through the UI turns formula, number and date headers into text, as Excel does.

**Structured references.** Tokenizer: `[` after a name, or where an operand may start, begins one `STRUCT` token up to its matching `]` (`'` escapes `[ ] # @ '`). Forms: `T`, `T[]`, `T[Col]`, `T[[a]:[b]]`, `T[#All]`,
`[#Data]`, `[#Headers]`, `[#Totals]`, `T[[#Headers],[Col]]`, `T[[#Headers],[#Data],[a]:[b]]`, `T[@Col]`, `T[@[a b]]`, `T[@]`, `T[#This Row]`, `T[[#This Row],[Col]]`; inside the table also without its name. The result is a `RefValue`,
so functions, `:`, dependency tracking and filtered `SUBTOTAL` work unchanged. Allowed in `INDIRECT`, defined names, conditional formats, chart sources, the Name Box. Unknown table or column, or no totals row: `#REF!`. `@` outside the data rows: `#VALUE!`.

- *Stored qualified*: what a user types as `[@Amount]` or `[Amount]` in a table is stored as `Sales[@Amount]`, as Excel stores it, so copying it out keeps its meaning. The editor shows the stored form. Unqualified text written by an API or a co-editor
  still evaluates (the table around the cell) and is renamed with it.
- Formulas that resolve a table are recorded as its readers: a changed header cell or `setTables()` recomputes only those.
- Table names and defined names share one namespace, checked both ways. LET / LAMBDA variables win over both, defined names over tables.
- Locale: only the separators *between* `[..]` items are localised (`;` in tr). Column names are never touched; specifiers stay English in every locale (documented).
- Copy and fill leave structured references as they are (Excel moves the column when *filling* sideways; documented difference). A deleted column gives `#REF!`; undo brings it back.

**Behaviour.** Only user edits trigger these; programmatic writes and remote changes never do. All are commands (section 5), so they are vetted, undoable and announced.

- *Grow*: typing or pasting directly below (no totals row) or right of a table extends it when the cells are free. Its own undo step, as Excel's AutoCorrect. `autoExpandTables` (default `true`) turns it off.
- *New rows* (growth, inserted rows, "Add row") take from the last data row: the cell format where the new cell has none; the calculated column's formula; and conditional formats and sparklines whose range ended there grow with it.
- *Calculated columns*: a formula entered in an otherwise empty column fills it, as its own undo step. A column counts as calculated when more than half of its data cells hold the same relative formula. Derived from cells each time.
- *Header edits*: see section 5. A cleared header gets its default name, a duplicate a number, a formula its value.
- *Add row* (cell menu, `addTableRow()`): directly below the last data row when that row is free there; with a totals row or something else below, a sheet row is inserted above it, which also moves the cells beside the table (said in the message). It is refused, with the reason, when that row would go through another table or a pivot's output beside it. On the sheet's last row the sheet grows by one row.
- *Totals row*: on / off; per column None, Sum, Average, Count, Count numbers, Max, Min, StdDev, Var, written as `=SUBTOTAL(109,Sales[Amount])`.
- *Sort* from the active cell takes the table's data rows, never the totals.
- *Filter*: a sheet has one filter (a stated limit). "Create table" offers "Filter buttons", ticked when the sheet has no filter. Turning it on in a second table moves it, and says so: "Filter moved from Sales to Costs; Sales shows all its rows". When a table's range changes,
  a filter whose range was exactly the table's header and data rows follows it.
- *Structure changes* move and resize tables with the filter's rules. A user deletion that would take the header or all data rows but not the whole table is refused with a message; through the API or from a co-editor the table is dropped.
- *Convert to range* rewrites references to `Data!$B$2:$B$9` / `$B5` and keeps values. *Resize* by typing a range in the dialog.
- *Spills* inside or into a table give `#SPILL!`, as in Excel.
- *Pointing* at exactly a table column's data while editing a formula writes `Sales[Amount]`; a cell in the same row of the same table `Sales[@Amount]`.

**Spoken and seen.**

- Live announcement: entering a table "Sales table, 12 rows, 5 columns"; moving across, the column name when it changes: "Amount, C5, €120"; header cells "Amount, column header, Sales table"; totals "Amount total, sum, €4,200"; leaving "Left Sales table".
- The same facts are in the cell for browse mode as sr-only text (header and totals cells only, so data cells aren't noisy). Table header cells keep `role="gridcell"`: the grid's `columnheader` row is A, B, C.
- `Alt+Shift+H` (read the headings) uses the table's header and first column inside a table.
- When a table's header row is scrolled out of view and the active cell is in the table, column letters show the column names after the letter ("C Amount"), as Excel does.
- Forced colours: header bold with a 2 px `CanvasText` rule below, totals a double rule above, table edge a solid outline; banding is not information and is dropped.
- Styles: `plain`, `blue` (default), `green`, `orange`, `purple`, `grey`, each light and dark through custom properties (`--ls-table-*`). They are checked in a unit test for 4.5:1 text and 3:1 edges, light and dark.

**API.** `addTable(range?, options)`, `getTables()`, `updateTable(id, changes)`, `removeTable(id)` (to range), `addTableRow()`, `openTableDialog()`; events `before-table-change` (cancelable), `table-change`.

## 3. Pivot tables

**Functions**, useful on their own:

- `GROUPBY(row_fields, values, function, [field_headers], [total_depth], [sort_order], [filter_array], [field_relationship])`
- `PIVOTBY(row_fields, col_fields, values, function, [field_headers], [row_total_depth], [row_sort_order], [col_total_depth], [col_sort_order], [filter_array], [relative_to])`
- `PERCENTOF(subset, all)`; `GETPIVOTDATA(data_field, pivot_table, [field, item]...)` over a pivot formula's layout.
- *Functions as values*: `SUM` where a LAMBDA is expected (`BYROW(A1:C3,SUM)`), in vectors with optional labels: `HSTACK(SUM,AVERAGE)`, `VSTACK(HSTACK(SUM,AVERAGE),{"Total","Mean"})`. LET variables, defined names, tables and custom functions win over a built-in's name.
- *N value columns with M functions*: M = 1 applies to every column; N = 1 gives one column per function; N = M pairs them; anything else is `#VALUE!`. (`expected`: pairing is reported by users, not in Microsoft's text.)
- Totals say "Total" (one level) or "Grand Total" (with subtotals), in the workbook's `calcLocale`, never the reader's locale.
- A `filter_array` may cover the data rows or header and data rows. Grouping is by typed value (case folded; blanks a group), one `Map` pass; aggregation is groups × values; deadline and 10-million-cell caps apply.
- `conformance/pivot.json` covers every argument value, marked `docs` or `expected`.

**Layout.** `ArrayLayout`: header rows, label columns; per row and column `item | subtotal | grand`; field and value captions; group keys; the index of the value field per column. `engine.arrayLayout(key)` answers for any cell of the spill.

**Model ↔ formula.** The dialog offers only what a formula can say. `D(f)` is `Sales[f]` or an absolute column range without its header; `H(f)` the same with it.

| In the dialog | In the formula |
|---|---|
| Row fields (≥ 1), in order | `row_fields` = field, or `HSTACK(field, …)` |
| Column fields | none: `GROUPBY`; else `PIVOTBY` with `col_fields` likewise |
| Field as it is | `Sales[[#Headers],[#Data],[Region]]`, i.e. `H(f)` |
| With a caption | `VSTACK("Area",D(f))` |
| Date by year / quarter / month / day | `VSTACK("Year",IF(ISBLANK(D(f)),"",YEAR(D(f))))`, the same around `"Q"&ROUNDUP(MONTH(D(f))/3,0)`, `MONTH`, `DAY`; without the test an empty cell is in 1899; the header text never goes through `YEAR` |
| Number in bins of 100 | `VSTACK("Price",IF(ISBLANK(D(f)),"",FLOOR(D(f),100)))` |
| Values: field, function, caption | `VSTACK("Sum of Amount",D(f))`, several in `HSTACK`; functions paired with them in `HSTACK` |
| Sum, Average, Count, Count numbers, Max, Min, Product, Median, StdDev(p), Var(p) | `SUM`, `AVERAGE`, `COUNTA`, `COUNT`, … |
| Distinct count | `LAMBDA(x,ROWS(UNIQUE(x)))` |
| Share of sum / Share of count | `PERCENTOF` / `LAMBDA(x,y,ROWS(x)/ROWS(y))` |
| "Shares are of": one choice for the whole pivot, shown only with column fields | `relative_to` 0–4: column, row, grand, parent column, parent row. In `GROUPBY` always the grand total |
| Totals for rows and for columns: none / grand / grand and subtotals / grand first / both first | `total_depth` 0, 1, 2, −1, −2 (no other combination is offered) |
| Sort: labels ascending / descending per field, *or* by one value | `{1,-2}`, *or* `-3` |
| Filter by items (keep / leave out; blanks) | `VSTACK(TRUE,…)`, as long as the fields with their header (Excel wants equal lengths), over the product of `ISNUMBER(XMATCH(D(f),{…}))` / `ISNA(…)`, with `ISBLANK(D(f))` |

`parse(print(m))` equals `m` for every model the dialog can build (fast-check property over exactly this table). A formula outside it opens as "This pivot table was changed by hand", with its formula and a "Start again" button; it is never silently rewritten.

**Pivot object.** `{ id, name, cell, valueFormats: (NumberFormatOptions | null)[], style: 'pivot' | 'none' }`, last writer wins, following its cell over structure changes. It is presentation only: without it (a typed `PIVOTBY`) everything works, unstyled. When its cell no longer holds a pivot formula
it is ignored, and removed by the next user change of that cell.
Number formats: `display.ts` asks one function, `numberFormatOf(engine, key, cell)`: the cell's own format, else for a spilled cell the pivot's format for that column's value field. The engine is told the formats with `setSpillFormats()`; grid and headless go through it, `headless-parity.test.ts` compares them. `CellFormat` is not changed.

**Dialog** (insert and edit). A form, not a drag surface:

- *Data*: a table's name or a range, suggested from the active cell. *Place in*: a new sheet or a cell. A new sheet is sized for the result plus 200 rows and 20 columns of headroom.
- *Fields*: each has a labelled select "Rows / Columns / Values / Filter / Not used". Each area is an ordered list with Move up, Move down, Remove and Options buttons; focus stays on the moved item and its new place is announced.
- *Filters*: a checkbox list of values with All / None and search (the filter menu's pattern).
- *Preview*: a real `<table>` of the first rows, not live; its size is said once in the status line.
- *No room*: the status says why ("B12 is in the way", "40 more rows are needed") with a button "Add rows". A `#SPILL!` pivot says the same when its cell is active.

**Show details** (cell menu): a new sheet with `=VSTACK(Sales[#Headers],FILTER(Sales,…))` for the cell's group. Live, unlike Excel's copy.

**Spoken.** Entering a pivot: its name and size. Inside, what changed: "North, 2024, Sum of Amount, 120"; "Grand Total". Label cells name their field. Header and total cells carry the same as sr-only text. Totals are bold with a rule above, also in forced colours.

**API.** `insertPivotTable(model, target?)`, `getPivotTable(cell)`, `updatePivotTable(cell, model)`, `openPivotDialog()`, `showPivotDetails()`.

## 4. Charts and sparklines

**Object.** `{ id, type, stacking?, source, seriesIn: 'auto' | 'columns' | 'rows', headers: 'auto' | { row, col }, title?, alt?, axes?, legend, dataLabels, series?: per-series type / axis / colour / name / trendline, anchor: { row, col, dx, dy, width, height } }`.

- Clustered / stacked / 100% column and bar; line; area (plain, stacked, 100%); pie; doughnut; scatter; combo with a secondary axis; linear trendline.
- `source` is formula text: `Data!$A$1:$C$9`, `Sales`, `Sales[[Region]:[Amount]]`, `Pivot!A1#`, `HSTACK(…)`, rewritten like a defined name's formula, so charts follow inserted rows, renames, table growth and pivots. Totals of a pivot are left out using its layout.
- Rows hidden by the filter are left out; blanks are gaps; errors are gaps and are said to be errors.
- Values are the committed ones (volatile functions not rolled again), cached until a cell of the source changes, for the sheet shown. Above 2,000 points per series *drawing* is thinned (min/max per pixel); navigation, table and description use every point.

**`<y11n-chart>`, structure.** A `figure` labelled by its heading, containing in order: heading; description (the author's `alt` first, then a generated summary: type, axes, number of series and points, range, highest and lowest, direction); buttons "Show as table", and in an editable grid "Edit", "Move", "Size", "Delete"; the plot.

- *The plot* is one Tab stop: `role="application"` with `aria-roledescription="interactive chart"`, named by the title, described by a visible key hint ("Arrow keys move between points, Escape leaves"). `application` makes NVDA and JAWS pass the arrow keys. The SVG inside is `aria-hidden`.
- *Points*: `navigate.ts` holds (series, point) over the full data, not over drawn nodes. The current point is shown by a ring at `locate(series, point)`, whether or not that point was drawn, and read through one of two proxy elements (`role="img"`, `aria-label` "Q3, Revenue: €1,200, 3 of 4") that take turns having real focus, so each move is a focus change every screen reader reads. No per-point nodes, no live region.
- *Keys*: Left / Right points; Up / Down series; Home / End first and last; Page Up / Page Down a tenth of the points; `H` / `L` the series' highest and lowest; `Enter` selects the point's cell in the grid; `T` the table; Escape to the plot, then to the grid's active cell, scrolled into view. Single letters act only while the plot has the focus (2.1.4).
- *Browse mode* finds the figure, its heading, description and button; the values are in the table, one button away. Reading them all needs no application mode.
- *Show as table* swaps the drawing for a real `<table>` (caption, column and row headers), for everyone. Over 1,000 rows it is paged.
- *Not colour alone*: patterns on bars, areas and slices; dashes and marker shapes on lines; direct labels at the ends of up to four lines when those are far enough apart, else a legend. Default colours are 3:1 against the background in light and dark, adjacent ones distinguishable with colour-vision deficiency (unit test computes both).
- *Focus ring*: two rings, light and dark, visible on any mark. Forced colours: system colours, patterns kept. No motion. At 400% zoom a chart is as wide as the viewport and the table scrolls in its own region, focusable and labelled.

**In the grid.** The scroller *is* `role="grid"`, which may only hold rows, so charts live in a sibling layer after it in the tab order, moved with the scroll position and clipped below headers and frozen panes.

- *Scrolling through*: wheel events over a chart scroll the grid (not prevented when the chart's own table can scroll); a touch drag that starts on a chart pans the grid.
- *Focus is never obscured* (2.4.11): when a chart or a point gets the focus, the grid scrolls until it is clear of headers and frozen panes, as `_ensureCellVisible` does for cells. When the grid has the focus and the active cell is under a chart, that chart becomes an outline with its title until the cell moves away; the outline is drawn around the cell's own focus indicator, never over it.
- *Finding them*: showing a sheet with charts says "3 charts on this sheet. Alt+Shift+J goes to the next chart". The Insert menu lists the sheet's charts.
- *Move and resize*: pointer drag (handles of 24 px); "Move" and "Size" buttons start a mode in which arrows move by a cell or resize, Enter keeps, Escape cancels, announced; the dialog has number fields with stepper buttons, the single-pointer alternative (2.5.7). No new meaning for `Alt+Shift+arrows`.

**Dialog.** Type (radio cards), source, series direction, headers, title, description, axis titles and bounds, legend, labels, per-series options, position and size; preview with the same component.

**Sparklines.** `{ id, range, source, type: 'line' | 'column' | 'winLoss', markers, color?, axis: 'own' | 'group' }`; `source` is relative to the first cell, like a conditional format's formula. `aria-hidden` drawing with sr-only text and live text: "Sparkline, 12 values, from 3 up to 12, highest 14, lowest 2".

**API.** `addChart(options)`, `getCharts()`, `updateChart(id, changes)`, `removeChart(id)`, `openChartDialog(id?)`, `addSparklines()`, `getSparklines()`, `removeSparklines(range?)`; events `before-chart-change`, `chart-change`.

## 5. Shared plumbing

**Finding commands without the toolbar.** *Cell menu*: right click, the Menu key or Shift+F10 on a cell of a table, pivot or sparkline opens `y11n-menu` with that object's commands (Add row, Totals row, Table options, Resize, Convert to range; Edit pivot table, Show details). Shift+F10 is handled from `keydown`, not left to the browser's `contextmenu`, so it also works on a Mac (Fn+Shift+F10), where Control+click opens it too. The first table or pivot entered after the grid gets the focus adds "Shift F10 for its commands" to the announcement. On other cells the browser's menu is untouched, and Shift + right click always gives it.
*Insert menu*: `Alt+Shift+N`: table, pivot table, chart, sparklines, and the sheet's charts. All in the README's shortcut table; none clashes with an existing grid shortcut. (No direct create-table key: browsers keep Ctrl+T, and Chrome keeps Alt+Shift+T for its toolbar.) The toolbar gets a group `objects` (`table`, `pivotTable`, `chart`, `sparklines`).

**Commands.** `Command = { label, plan(view: WorkbookView): Operation[] | null }`. `host.run(command)`:

1. Checks read-only and protection; asks `plan` for the operations; every cell they write, the header cell of `renameTableColumn` included, goes through `_vetUserBatch()` (locked cells, validation rules, `validateCell`, `before-change`), unless the write was already vetted as part of the user's own batch. If a cell the command needs is refused, the whole command is; optional ones (calculated-column fill) are left out.
2. *Applies* them with one function, `_runOperations(ops, { source, emit, announce })`, made from today's `_applyRemoteOp` by giving its context a `source`. The contract: each applier changes state and recalculates silently; then the runner fires the DOM events once per event type with that source (`data-change`, `format-change`, `table-change`, …), and emits **exactly one** transaction, or none (`remote`, a confirmed proposal). `_swallowEmit` is not used on this path. Remote transactions behave as today; the present tests are the gate.
3. *Records* one batch `{ command, ops, undo }`: `undo` are the inverse operations, each with what must still be there for it to apply.

**Undo.** `invert()` is part of each operation's module (a `setTable` gives the earlier table; `removeTable` the table and the original text of each rewritten formula; renames the reverse rename). An undo or redo keeps each part only where the object, or the cell field, still is as the batch left it, the rule of `_staleChecked()`. Then:

- *A co-editor's structure change* moves recorded batches with `moveRecorded(op, change)`, defined beside each operation (`transformOperation()` can't: it refuses sequenced operations). Ranges, anchors, cell keys and formulas move; a part whose cells or object were deleted goes; a batch with nothing left is dropped. A co-editor's sort drops command batches of that sheet that write cells, and keeps the others.
- *Renames reach the history*: `renameTable` and `renameTableColumn`, local or remote, and a **remote** `removeTable` rewrite the formulas held by every undo and redo batch (cell, structure, sort, command) through `_rewriteStoredFormulas()`, as sheet and name renames do. So an older batch still matches what is stored, and puts back formulas that work. A **local** `removeTable` leaves the history alone: older batches are reached only after the removal itself is undone, which brings back the original text they match, and unlike a rename the rewrite could not be reversed. (Tested: enter `=SUM(Sales[Amount])`, convert to range, undo, undo, redo, redo.)
- *Structure batches* get `objects?: Array<{ sheetId, before, after }>` for the sheet and for every sheet whose objects' sources were rewritten. `_structuralStep()` restores them where they still are as the change left them, and adds the matching `setTable` / `setObject` operations to what it emits, like the rules and widths beside them.
- *Commands that add a sheet* (a pivot or details on a new sheet) are not undoable, like adding a sheet: an undo that removes it could delete a co-editor's work.

**Collaborative mode.** A command whose operations include a sequenced one is proposed through one new intent, `{ kind: 'command', command, sent }`:

- `_proposalOps()` calls `plan()` on the workbook as it is then (again after a refusal), so a co-editor's resize or rename is never overwritten by an old whole object. `plan` returns null when the object is gone: "proposal discarded", as today.
- `_transformProposals()`: commands hold ids and *offsets inside the object*, not sheet coordinates; the few that hold a range (create table) are moved with `shiftIndex` or marked stale.
- `_applyProposal()` applies exactly the operations that were sent and emits nothing. While a command waits, the grid collects the fields it emits (`operationFields()`: cells, formats, widths, rules, objects); any last-writer-wins field of the proposal among them is left out, since that later write reaches the server after the proposal and wins there. The collection starts empty at every `_emitProposal()`: a command planned again after a stale refusal goes to the end of the session's queue, behind the edits made meanwhile, so it was planned on them and wins over them.
- A command planned again is vetted again, on its new operations. What is applied on confirmation is what was vetted and sent last.
- `CollabSession`, on the confirmation of its own proposal, sets the `inverse` of the *earliest* waiting entry that writes a field the proposal wrote to the proposal's value (a later entry's inverse is the earlier entry's value already). So if the server refuses the later write, it rolls back to what the server holds, not to what was there before the proposal. (Today's undo proposals with cell writes have the same gap; this closes it too.)
- Undo and redo of such a batch are commands too, planned when proposed.
- Commands made only of last-writer-wins operations (charts, sparklines, pivots, formats) apply at once.

**Header edits.** A user edit (typing, paste, fill, clear, formula bar) that writes a table's header cells is first vetted whole, as any batch (`_vetUserBatch()`, so `before-change` sees and may rewrite or refuse the header write). What survives is split by `divert()`: the header writes become the command *rename column* (not vetted twice); the rest goes on as before. Both fire `data-change` / `cell-change` as the undiverted edit does today. Its operation `renameTableColumn { sheet, table, tableName, col, from, to }` writes the header cell **and** rewrites every formula
in one step, so no state exists in which `T[Old]` is broken. In collaborative mode the header keeps its old text until the server accepts it (as a sheet rename does); a refusal leaves everything as it was and says so. Undo is the reverse rename. A header written by an API call or a raw remote `setCells` changes the column's name without rewriting
formulas; that is documented on `setCell()`.

**Operations.**

| Operation | Class |
|---|---|
| `setTable { sheet, table }`, `removeTable { sheet, table, was }`, `renameTable { sheet, table, from, to }`, `renameTableColumn` | sequenced: their meaning is workbook-wide, like names |
| `setObject { sheet, kind, object }`, `removeObject { sheet, kind, id }` for `pivots`, `charts`, `sparklines` | last writer wins, per object |

- *Self-describing*: `removeTable.was` holds the table's name, sheet name, range, totals row and column names, so `transformOperation` can rewrite in-flight formulas (`Sales[Amount]` → `Data!$B$2:$B$9`, `@` by the written cell's row) with no change to `TransformContext` or `CollabGrid`. In-flight formulas follow both renames too.
- `applyOperations` and the grid call the same functions (`tables/operations.ts`, `objects/collection.ts`); the oracle covers every new operation.
- *Filter*: the stored filter follows its table inside `setTable`'s shared function, so both sides move it alike.
- Canonical order by id in storage. A kind's `limit` is checked only when a user or the API adds an object here; remote operations are applied whatever the count (as a remote `addSheet` is), because clients that count at different moments would otherwise differ.
- Tables on a *local* sheet: their operations are never emitted; formulas a rename or removal rewrites on shared sheets are emitted as `setCells`.
- `diffWorkbooks` covers objects, so undoing a structure change brings back what it dropped. `CollabSession` gets one field kind, `{ kind: 'object', sheet, object, id }`.
- *Mixed versions*: a 2.2 client or server refuses the new operation types when it parses them; no existing operation or cell format gets a new meaning, so nothing is dropped silently. `OPERATIONS_VERSION` (2) is exported for hosts to compare when a client connects; the changelog says to upgrade the server first, then clients.

**Storage.** `WorkbookSheet.tables? / pivots? / charts? / sparklines?`, each through its kind's `normalize`: bounded counts (`WorkbookLimits.maxObjects`, per kind and sheet, four times the kind's `limit`, so concurrent adds always parse; limits: 256 tables, 128 pivots, 128 charts, 1,024 sparkline groups) and text lengths, own properties, overlapping tables and duplicate names reported with paths, unknown fields dropped.

*Version.* One function, `requiredVersion(workbook)`: 2 when any sheet has an object of a new kind, else 1. Used by `getWorkbook()`, `parseWorkbook()` and `applyOperations()`, so a server's snapshot says the same as the grid's. `Workbook.version` becomes `1 | 2`; `WORKBOOK_VERSION`, the newest this release reads, 2. A 2.2 reader refuses a version 2 workbook with its existing
clear message instead of losing the tables; a workbook without new objects is byte for byte what 2.2 writes (fixtures from 2.2).

**Host data lifecycle.** Objects behave as conditional formats and column widths do today:

| Call | Objects |
|---|---|
| `data =`, `setData()`, `setSheetData()`, `replaceSheetData()`, `setSheetCells()` | Kept; column names read again from the new header cells; one that no longer fits the sheet's size is clipped, or dropped when its header is outside (`table-change`, source `api`) |
| `loadWorkbook()` | Replaced by the workbook's |
| Removing a sheet | Go with it; references to its tables are `#REF!`, as to the sheet |
| Local sheets | Stored in `getWorkbook()` as their other settings are, never emitted; remote operations on them are skipped |
| `HeadlessWorkbook.setSheetCells()` | Kept, names read again |

**Protection and read-only.** On a protected sheet object commands are refused and tables don't grow, as in Excel; `isCommandAllowed()` agrees. In a read-only grid charts can be explored, shown as tables and followed to their cells; dialogs show without saving, as the name manager does.

**Headless.** `HeadlessWorkbook` resolves tables and pivots with the same engine and gets `tables(sheetId)` and `charts(sheetId)` (definition, `ChartData`, description), so a server can put a chart's data or alt text in a report. `render()` is unchanged for workbooks without new objects.

**CSP.** SVG by presentation attributes, inline styles only through `inlineStyle`; the CSP page gets a table, a pivot, every chart type and a sparkline.

**Performance.** `cell()` finds a table by row interval; nothing is added per cell on sheets without objects. Benchmarks: a 100,000-row table column sum, `GROUPBY` over 100,000 rows, scrolling a sheet with ten charts.

**Bundle.** No new dependency. `<y11n-chart>` and the three dialogs are loaded with `import()` the first time they are needed and are **not** re-exported by `index.ts` (only their types are). Using the chart on its own page is a new subpath, `y11n-spreadsheet/chart` (`src/chart.ts`, its own Vite entry, types and `scripts/check-chart-dist.mjs`: it registers the element and
doesn't pull in the grid; the component module itself registers `y11n-chart` only if nobody has, so it can share a page with `standalone.js` in either order). A host that uses none pays only the pure modules and extensions (budget +25 kB gzip on `index.js` with its shared chunk; +20 kB for `engine.js`). `standalone.js` must stay one file, so it includes them: budget +50 kB gzip on 213 kB, stated in the changelog; `check-standalone-dist.mjs` and
`check-engine-dist.mjs` run in the gate. While a dialog loads, the focus stays in the grid and "Loading" is announced after half a second; if the file fails to load, the command says so and can be tried again.

**Existing APIs** keep their signatures. For existing workbooks the only change: `[` in a formula is no longer always an error. (A function's bare name, `=SUM`, still gives `#NAME?`.)

## 6. Order of work

Each step ends green (typecheck, unit, build) and is its own commit.

1. `objects/`, `sheet-objects.ts`, storage and version, operations, session, commands, undo batch, the command intent. Proven with two UI-less kinds: `charts` (last writer wins) **and** `tables` (sequenced) in the oracle, round-trip and convergence tests, including "edit while a table proposal waits", "co-editor resizes while growth waits" "undo of a refused command", "rule or sparkline edited while a growth waits", "that edit refused afterwards", "edit while waiting, then stale refusal, then confirmation", "both add a chart at the limit" and "undo of an edit older than a co-editor's column rename".
2. Structured references: parser, engine, locale, rewriting, headless.
3. Extension seams; table commands, menus, dialog, styles, announcements, toolbar.
4. `GROUPBY`, `PIVOTBY`, `PERCENTOF`, functions as values, layout, `GETPIVOTDATA`.
5. Pivot model, object, dialog, spoken text, details.
6. Chart data, scales, geometry, descriptions, navigation; `<y11n-chart>`; sparklines.
7. Chart layer, dialog, move and size.
8. README, CLAUDE.md, CHANGELOG, stories, guides; full e2e; independent code review; PR.

## 7. Tests

- *Conformance*: `structured-references.json`, `pivot.json` (`src` honest about what Excel itself confirmed).
- *Properties* (fast-check): structured reference print / parse; pivot model ↔ formula; `GROUPBY` totals equal the plain aggregate; geometry stays in its box; ticks cover the data; navigation reaches every point.
- *Oracle, round trip, convergence*: every new operation; table growth, header renames, chart edits and their undo in the random interleavings.
- *Compatibility*: 2.2 fixtures load and save unchanged; version rule in all three writers; limits; the lifecycle table row by row; `before-change` / `validateCell` / `data-change` for every automatic write.
- *Boundaries*: import order and cycles; the DOM-free guards; inline-style scan; turkish-casing guard.
- *Accessibility*: axe on every dialog, menu, chart state and story, light, dark and forced colours; focus order, traps and return; announcements; a table, a pivot and a chart each made and edited with the keyboard only; point focus under frozen panes; 400% zoom; target sizes; computed contrast.
- *E2E*: the above in Chromium (the configured browser), the strict CSP page, Storybook axe. Screen readers can't be run here: the README lists the NVDA / JAWS / VoiceOver checks to do by hand, and the PR says they were not done.

## 8. As built

What came out different from the text above:

- *Bundle*: over budget. gzip, before → after: `index.js` 109 → 146 kB with its shared chunk about unchanged (98 → 96 kB; messages, now in both languages for three more features, moved to a chunk of 42 kB), `standalone.js` 213 → 317 kB. The dialogs (1–6 kB each) and `<y11n-chart>` (7 kB) load when first used, as planned.
- *Group headers* of `GROUPBY` and `PIVOTBY` could not be compared with Excel: the cases in `conformance/pivot.json` say `expected`.
- *The grid* got about 1,050 lines more, not under 600. The features themselves are in extensions, but what every one of them needs (running, proposing and undoing commands, applying operations to the live sheets with the filter, the engine and the events, the dialog and menu host) uses so much of the grid's private state that it stayed there; `_applyTable()` and `_rewriteTableUses()` are the table logic left in it, around the pure `tables/operations.ts`. Taking that plumbing out behind an interface of its own is the next step for modularity.
- *Inserted table columns* get their header text with the insertion, in the grid and in `applyOperations()`: a name worked out from a position would pass to another column with the next insertion.
- *Undo of a new or renamed table* gives formulas that already used the name back as they were typed; only "Convert to range" turns them into plain references.
- *A new header row, `field_headers` 3* is what the dialog writes, so a pivot table always shows its headings.

## 9. Not in this release

Slicers and timelines; collapsing pivot groups; calculated fields (add a table column instead); pivots with only column fields; shifting only a table's cells when inserting rows; a filter per table; radar, surface, stock, map, treemap and 3-D charts; error bars; `.xlsx` import and export.

## 10. Review of this plan

An independent reviewer (a fresh agent that read the plan against the code) scored it four times; every must-fix was worked into the text above.

| Measure | Round 1 | Round 2 | Round 3 | Round 4 |
|---|---|---|---|---|
| Accessibility | 7 | 9 | 9 | 9 |
| Excel feature parity | 7 | 9 | 9 | 9 |
| Compatibility | 6 | 7 | 8 | 9 |
| Modularity | 8 | 8 | 9 | 9 |

What changed most: pivot formats left `CellFormat` for an object of their own; recorded operations became commands planned when proposed; table removal carries its geometry; renames reach the undo history; the import order got named file moves; the chart plot got an `application` role with focus proxies over the full data.
