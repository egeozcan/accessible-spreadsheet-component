# Excel parity: formats, sizes, validation, merged cells, `.xlsx`, comments, slicers, what-if

**Why.** The grid computes like Excel, but a real workbook can't be brought in or out. And what `.xlsx` files are full of (number
format codes, borders, row heights, hidden rows, validation, merged cells, comments) has no place in the model, so a converter alone
would lose it. This plan adds those parts first, then the converter, then slicers and what-if tools. One release, 2.4.0; a 2.3 host
and its stored workbooks keep working.

**Measures.** Reviewed for accessibility, Excel compatibility, UX and modularity until each is at least 9 of 10 (section 15).

## 1. Design in one page

| Feature | What is stored | Pure module | In the grid |
|---|---|---|---|
| Number format codes | `numberFormat: { type: 'custom', code }` | `src/formats/` | Format cells dialog |
| Borders, font, indent | `CellFormat.borders`, `.fontFamily`, `.indent` | `src/formats/borders.ts` | same dialog, toolbar menu |
| Row heights, hidden rows and columns | sheet fields beside `colWidths` | `src/grid/axis-layout.ts` | row borders, cell menu, size dialog |
| Validation | object kind `validations` | `src/validation/` | extension, dialog, list picker (exists) |
| Merged cells | object kind `merges` | `src/merges/` | extension + geometry |
| Comments | object kind `comments` | `src/comments/` | extension, card, list |
| Slicers | object kind `slicers` | `src/slicers/` | extension, `<y11n-slicer>` on the object layer |
| Scenarios | object kind `scenarios` | `src/whatif/` | extension, dialog |
| Goal Seek, data tables | nothing; a formula (`=TABLE(…)`) | `src/whatif/`, engine | dialogs |
| `.xlsx` | nothing | `src/xlsx/`, own entry `y11n-spreadsheet/xlsx` | none: works on `Workbook` JSON, also in Node |

1. **Everything new is stored through what exists**: a sheet object is an `ObjectKind` in `sheet-objects.ts`, changed by a `Command`,
   shown by a `GridExtension`. Storage, limits, operations, undo, structure changes, co-editing and headless are then plumbed once. The kinds
   learn one thing they can't do yet: following a sort (`permute`, section 11).
2. **Rules live in DOM-free modules**, used by the grid, `HeadlessWorkbook` and the converter alike.
3. **The main component ends smaller than it began**: at most 12,500 lines, from 13,952. Section 11 says what leaves it.
4. **Never colour or shape alone; never a pointer alone.** Each feature names its spoken text, its keyboard path, its visible cue and
   its forced-colours cue.
5. **Nothing is lost silently.** What a file has and the model doesn't is listed in a report, by sheet and cell.

## 2. Number formats

**Stored.** `NumberFormatOptions.type` gains `'custom'` with `code: string` (≤ 255 characters, Excel's own limit), always in Excel's
en-US form. The existing types stay as they are and keep their exact output; `formatCodeOf(options)` gives the code of any of them, and
`optionsForCode(code)` the simple type when one says the same, so imported `0.00%` is `percent` and the toolbar shows it as such.

**`src/formats/code.ts`**: `parseFormatCode(code)` → sections, cached by text; a code that can't be parsed is reported with its position
(dialog, `parseWorkbook`). **`render.ts`**: `renderNumber(value, parsed, locale?)` → `{ text, color?, fill?, negative? }`.

- Up to four sections (`positive;negative;zero;text`), conditions (`[>=1000]`), colours (`[Red]`, `[Color 10]`), `0 # ?`, grouping and
  scaling commas, `%`, `E+0`, fractions (`# ?/?`, `# ??/100`), literals (`"…"`, `\x`, and the characters Excel shows as they are), `_x`, `*x`, `@`.
- Dates: `d`–`dddd`, `m`–`mmmmm` (minutes next to `h` or `s`), `yy`, `yyyy`, `h`, `s`, `.0`–`.000`, `AM/PM`, `A/P`, elapsed `[h] [m] [s]`.
  A negative date or time shows `#` over the cell's width, as in Excel, and is spoken as "negative time, can't be shown".
- `[$€-407]`, `[$-41F]`: the symbol is kept; the language tag decides month and day names when it is one we have, else the reader's locale does.
- *Locale*: `displayValue` stays canonical (en-US names and separators). `_shownText()` passes the reader's locale: separators, names and
  AM/PM from `LocaleDefinition` (`names.months` …, filled for `en-US` and `tr-TR`, `Intl` for others, outside `src/engine/`).
- `TEXT()` uses the same renderer (its present codes are the regression gate), so `TEXT(1234.5,"#,##0.00;(#,##0.00)")` is right. In a
  Turkish `calcLocale` the codes are read as Turkish Excel writes them (`GG.AA.YYYY`, `#.##0,00`), closing the README's "not yet".
- Text cells go through the `@` section in display only.
- `[Red]` as text: the format dialog's sample says the colour's name.

**Negative by colour or brackets.** `0;[Red]0` differs only in colour and `(5)` is read as "5" by most screen readers. When the negative
section shows no minus sign, the renderer sets `negative: true`; the cell gets the locale's "minus 5" (i18n, a word, since a hyphen is often skipped) as sr-only text in place of the
shown text, and the announcement uses it. `*x` fill (accounting formats) lays the symbol at the left edge and the number at the right, one text for a screen reader.
A code's colour wins over the cell's own text colour, as in Excel (imported fonts nearly always have one, which would hide every `[Red]`), and a conditional format's
text colour wins over both (`expected`: not checked in Excel). The renderer returns the colour as written. The *grid* makes it readable: it moves the colour lighter or darker, whichever is nearer, until it has 4.5:1 against the
cell's resolved background (fill, conditional fill, or the theme's `--ls-cell-bg`, read once per theme change and cached by colour pair; property test). Forced colours ignore it; the minus is what carries the meaning.

**Narrow columns.** As in Excel. A number *without* a format (General) that doesn't fit is first rounded to the decimals that do, then written in scientific form, and only becomes `####` when not
even that fits. A number or date *with* a format becomes `####` rather than a cut-off number that could be misread. Text still ends in an ellipsis. This is a view of rendered cells
(`fitNumber(value, format, width, measure)`, pure; `measure` is `RowFitter`'s probe, which sees the reader's letter spacing, with widths cached per font and character): `displayValue`, screen readers, the formula bar, copy and the filter have the whole value; `title` and the cell
menu's "Fit column" help the rest. Property `overflowNumbers: 'fit' | 'clip'`, default `fit`; `clip` is 2.3's cut-off text (section 11, *Changes for 2.3 hosts*).

## 3. Borders, font, indent and the Format cells dialog

**Stored.** `CellFormat.borders?: { top?, right?, bottom?, left? }`, each `{ style: 'thin' | 'medium' | 'thick' | 'dashed' | 'dotted' |
'double' | 'hair', color? }`; `fontFamily?` (a list of family names; characters limited to letters, digits, spaces, `-`, `,` and quotes; no
`url`, no `;`); `indent?` 0–15; Excel's other alignments (fill, justify, centre across selection), rotation and shrink-to-fit are read as the nearest thing we have and reported. `mergeFormat()` merges `borders` side by side, so the toolbar's "bottom border" keeps the others; `null` for a side removes it.

**Drawn.** A shared edge belongs to two cells. `edgeBetween(a, b)` picks the heavier, then the darker, then the right/lower one (pure, tested), and
each cell draws its right and bottom edge, plus top or left in the first row or column. Its neighbour is the next *visible* row or column, and for a
merge the merge. Commands on a range set the outer edges on both sides of the line, as Excel's own dialog does, so "No border" really clears it.
Selection, focus ring and spill outline are above borders. Forced colours: borders are drawn in `CanvasText`, style kept; print keeps them.

**`<y11n-format-dialog>`** (Ctrl+1; also in the cell menu and the toolbar): a modal with a vertical tab list: Number, Alignment, Font, Border,
Fill, Protection. One Apply, one undo step, one `before-format-change`-vetted batch.
- *Number*: categories as a list, each with its options and a live sample of the active cell's own value (`role="status"`, debounced), the custom code
  field with the parse error linked by `aria-describedby`, and the codes the workbook uses.
- *Border*: presets (None, Outline, Inside, All) and the individual edges as toggle buttons with names ("Top border"), a style select showing name and
  drawing, a colour field; the preview is decorative. Mixed values are `aria-pressed="mixed"` and are left alone unless touched.
- Only what was touched is applied, so a mixed selection keeps the rest.
- *Clipboard*: `_sanitizeFormat` is a whitelist; borders, font family, indent and custom codes join it, in HTML too (`border-*`, `font-family`, `mso-number-format` both ways).
- *Borders are a field of their own when written*: `CellFormat.borders` in the stored cell and the public API, but `CellWrite.borders?: … | null` (part `b`) in an operation, whose `format` never has them. Emitting, `diffWorkbooks`, inverses and `_staleChecked()` split them. `format: null` leaves the borders; "clear formats" sends both parts; the parser accepts a write of borders alone. So "bold" and "border" by two people on one cell are both kept, and a sort can treat them apart:
- *Sort*: borders stay where they are, as in Excel, while the rest of the format moves with its cell. `sortedCell(moved, inPlace)` in `utils/cells.ts` is used by the grid's sort batch, `applySort` and the sort's undo; `transformOverSort` moves an in-flight `value` and `format` but leaves `borders` at its cell. Cases: oracle, and "border set while a co-editor sorts" in the convergence test.
Toolbar: `borders` (menu of presets, last used is the split button's face), `fontFamily`, and "More formats…" in the number select.

**Hearing the format.** Alt+Shift+H reads the headings; pressed again on the same cell it also reads the format ("bold, red text, bottom border thick,
format 0.00%"), the merge, the validation rule and the comment count. The cell menu has it as "Describe cell", for those without the key.

## 4. Row heights, hidden rows and columns

**Stored** on the sheet: `rowHeights?: Record<row, px>` (only heights set by hand), `hiddenRows?` and `hiddenCols?` as sorted, disjoint `[from, to]` pairs,
`defaultRowHeight?`, `defaultColWidth?` (px; else the CSS variables, as today). Operations, all last writer wins:
- `setRowHeights { sheet, rows: [{ row, height | null }] }`: a field per row, like widths; `null` lets the row fit its content again. With all rows selected a height sets the default instead; one action writes at most 10,000 rows, else it is refused with that reason.
- `setHidden { sheet, axis, ranges }`: the whole list of one axis is one field, like a sheet's conditional formats, so hiding a million rows is one pair. Of two people hiding at the same moment the later one wins; both see the same. Undo takes one's own ranges out of (or back into) the list as it is then, so a co-editor's hiding doesn't block it.
- `setDefaultSizes { sheet, rowHeight?, colWidth? }`.
Undo batches gain `heights`, stale-checked as `widths` are, and `hiddenLines`, undone as said above.

**Geometry.** `AxisLayout` (pure): a default size, sparse custom sizes, hidden ranges; `start(i)`, `size(i)`, `at(px)`, `visibleIndex(i)`, `next(i, dir)`, `total`, all O(log exceptions) on prefix sums of the *exceptions* only, so a
million rows cost nothing. Rows and columns both use it; `_rowTop()`, `_colLeft()`, `_colAt()` … become calls to it. Hidden rows are the union of the filters' and the manual ones. A property test compares it with a naive array.
- Cells and row headers get an inline `height` only when it isn't the default. Sticky offsets of frozen rows, the editor, menus, the object layer, page keys and `_ensureCellVisible` ask the layout.
- *Snapping*: rows snap only on a sheet where every row has the default height, decided from the cells (no set height, wrapped cell or large font), never while scrolling; else the grid scrolls by pixels, since a snap point can't suit rows taller than the view.
- `HostViewport.rowHeight` stays for the default height; `height(row)` is new, and the chart layer moves by it. Charts leave out manually hidden rows and columns as they do filtered ones (`_hiddenRowsOf`), as Excel does by default.

**Fitting to content.** Wrapped text that is cut off is a barrier, above all when the *reader* sets their own font or spacing (WCAG 1.4.12). So, as in Excel, **a row without a height set by hand is as tall as its tallest cell needs**: the default, unless it holds a wrapped cell or a font too large for it. Nothing about this is stored or sent; it follows from the cells, so a sort, paste, undo,
API call or co-editor's write that brings a wrapped cell into a row fits it too, and two people typing in one row can't cut each other's text off.
- `RowFitter` (`controllers/row-fitter.ts`) measures those cells of rendered rows through one off-screen probe with the cell's real width, font and the reader's spacing, batched before paint. It measures again when a cell's text, format or width changes, from whatever source, and on a locale or font change (`document.fonts`, a `ResizeObserver` on the probe, which
  also catches user style sheets). Rows not rendered yet count as the default; when a row above the view gets its real height, the scroll position moves by the difference, so nothing jumps, and after a move of the active cell `_ensureCellVisible` runs again once the rows in view are fitted, so the focus is never pushed out (2.4.11).
- A wrapped merge within one row is fitted at the merge's width (Excel ignores it; cutting it off is worse); one over several rows isn't.
- *In files*: `.xlsx` rows with `customHeight` become heights; the others are left out both ways, and Excel and LibreOffice fit them on opening. Headless marks such rows `fit: true`.
- `autoFitRows` (default true) turns it off, which is 2.3's look.

**Line breaks.** `Alt+Enter` while editing starts a new line, and turns wrap on for the cell. The inline editor *and the formula bar* (an `<input>` today, which silently deletes line breaks) become `<textarea>`s that look like the present inputs, one line high,
grow with their text up to half the grid, and keep every key they have: Enter still commits, Up and Down move the caret only between lines and otherwise do what they do today.

**Using it.** Drag a row header's lower edge (hit area 24 px on coarse pointers); double-click takes a set height away. Keyboard and single pointer (2.5.7): the cell menu, which with whole rows or columns selected starts with "Row height…" / "Column width…", "Fit to content", "Hide", "Unhide"; the size
dialog has a number field in px. `Ctrl+9` hides rows and `Ctrl+Shift+9` unhides, as in Excel (`Cmd+9` stays the browser's). `Ctrl+0` is **not** taken: it resets the browser's zoom, which low-vision readers need, and hiding columns is in the menu. `Ctrl+1` and `Ctrl+9` do cover the browser's tab
switching while the grid has the focus; the property `disabledShortcuts` (a list of ids from the README's table) gives any of the new ones back.
- *Hidden is announced*: moving across a gap says "rows 5 to 8 hidden" once; the headers beside it have a double line and an sr-only "rows 5 to 8 hidden above". Clicking the double line (24 px target) or "Unhide" with the neighbours selected brings them back; "Unhide all" is always in the menu of the
  corner header. The active cell never rests on a hidden row *or column*: `SelectionManager` gets `stepCols` beside `stepRows`. The last visible row or column can't be hidden; if co-editors do it between them, the first one is shown regardless (`AxisLayout` rule, same on every client).
- Keyboard moves and typing skip hidden lines. Excel's difference is kept: a filter's hidden rows are skipped by copy, fill, clear and paste; manually hidden rows and columns are *included* by them, and a sort leaves manually hidden rows where they are. When a clear or fill wrote into manually hidden cells the
  announcement and status bar say so ("3 of them hidden").
- `SUBTOTAL` 101–111 and `AGGREGATE` options 1, 3, 5, 7 leave manually hidden rows out, 1–11 count them; the engine's `filteredRows` option gets a sibling `hiddenRows`.
- API: `setRowHeight(s)`, `getRowHeight`, `fitRowsToContent`, `hideRows`, `unhideRows`, `hideColumns`, `unhideColumns`, `isColumnHidden`; events `row-resize`, `visibility-change` and their cancelable `before-` forms. Refused on a protected sheet, as the structure commands.

## 5. Validation stored in the workbook

**Object.** `{ id, ranges, type: 'any' | 'list' | 'whole' | 'decimal' | 'date' | 'time' | 'textLength' | 'custom', operator?, formula1?, formula2?, values?, ignoreBlank?,
dropdown?, prompt?: { title?, text }, error?: { style: 'stop' | 'warning' | 'information', title?, text? } }`. Formulas are relative to the first cell of the first range,
as conditional formats are, and move with structure changes, renames and tables through the kind's `adjust` / `mapFormulas`. A list is `values` or a formula giving a range
(`=Regions!A2:A9`, `Sales[Region]`, `=INDIRECT(A2)` for dependent lists).

- **Two sources, one check.** `validationRules` (the host's, not stored) stays exactly as it is and is asked first, then the stored rule, then `validateCell`. `rulesAt(cell)` in
  `src/validation/` gives one resolved `CellRule` that picker, hint, vetting and `HeadlessWorkbook.validate()` share.
- **Checked** is the value that would be shown: a typed formula is computed in place (`evaluate` as if entered there) and its result checked, as in Excel.
- **Error styles.** *Stop*: as today, the editor stays open with the message beside it. *Warning*: a modal asks "Keep / Edit / Cancel", focus on Edit. *Information*:
  the value is kept, the message is shown under the cell until the next move and announced. In a paste or fill, Stop values are skipped and counted, as today (Excel lets them in
  unchecked; ours is stricter and the README says so); Warning and Information ones are kept and counted.
- **Prompt.** Shown beside the cell while it is active (not over it; dismissed by Escape without leaving the cell, 1.4.13), part of the announcement, never on hover only.
- **Existing values** that break a rule: `aria-invalid="true"` with sr-only "not valid: …" on the cell, a corner mark with a shape of its own; "Next invalid cell" in the cell menu and
  Data menu goes through them and says how many there are (Excel's "Circle invalid data").
- **`<y11n-validation-dialog>`** (cell menu, toolbar `validation`): fields follow the type; the source accepts a picked range; "Apply to all cells with this rule". A rule put on part of
  another rule's range takes that part out of it (`carve()`, pure). If co-editing leaves two rules on a cell, the one with the lowest id counts, as for merges. Rules stay in place on a sort, as in Excel. Copying cells within the grid takes their rules along for `all`; Paste Special gets "Validation".

## 6. Merged cells

**Object.** `{ id, range }`, last writer wins per object. Two people may merge overlapping ranges at once, so what counts is `effectiveMerges(list)`: in order of id, one that overlaps an
earlier one is not in effect. Every client computes the same set with no server round trip; the next edit there removes the losing one. The covered cells' content is cleared by the same command.

**Two anchors.** The *anchor* is the top-left cell: it has the value, the format and the comment, and every read and write goes there (`anchorOf(cell)`). The *display anchor* is the first visible cell of the merge: it is what is rendered, focused and active, since a hidden row or column isn't in the DOM (`displayOf(cell)`). They are the
same cell unless the anchor's row or column is hidden. `mergeAt(cell)` gives `{ range, anchor, display, rows, cols }` with the *visible* spans. The active cell is the display anchor, `_getActiveCellKey()` (what is edited, announced, validated, locked) the anchor.

**Geometry.** The display anchor stays where it is in the DOM order and in its own row, so row, column and focus logic hold; it is drawn larger than its track (explicit width and height from `AxisLayout`, negative margins so the tracks keep their size). Covered cells are plain spacers without a role. A display anchor
outside the rendered window whose merge reaches into it is rendered as an extra, as the active cell is. A merge that crosses the frozen line is drawn as its frozen part plus the part of the rest still scrolled into view, recomputed on every scroll as the window is; its text stays in the frozen part, clipped to it once the rest has
gone, so it never lies over other cells.

**A merge is one cell to its user.** `selectionSpan(range)`: a selection that equals one merge counts as a single cell for speech ("n rows selected" is not said), the status bar and the Name Box ("A1"), and the fill handle sits on the merge's corner. `selection-change` reports the whole range, as Excel's `Selection` does,
with the anchor as the active cell. Clear, format, validation and comments act on the anchor; borders on the merge's outline, stored on the cells along it, so unmerging keeps them.

**For screen readers.** `aria-colspan` / `aria-rowspan` (visible lines only) on the display anchor, `aria-colindex` / row of its place; covered cells don't exist in the tree. Entering says "Title, merged A1 to C1". Headings (Alt+Shift+H) of a merged heading cell apply to every column it covers. When a covered cell has content after all (written
by the API, a co-editor or a co-editor's sort), the cell says "hides 2 values", shows a small mark, and the menu offers "Unmerge to show".

**Moving.** `src/merges/navigate.ts` (pure): an arrow leaves a merge from its far edge and remembers the row or column it came in on, so going down through a merged title comes out in the same
column; selections grow until they cut no merge (`growRange`, to a fixed point); Tab, Home, End, Ctrl+Arrow, Page keys, Name Box, find and pointer all go through `SelectionManager`, which gets a
`displayOf(cell)` and `grow(range)` from the extension. Property test, with random hidden rows and columns: any walk ends on a visible display anchor or a visible unmerged cell, never on a hidden line, and every visible cell can be reached from the first with the arrows.

**What Excel does, so do we.**

| Action | Behaviour |
|---|---|
| Merge & center, Merge, Merge across, Unmerge | Commands, one undo step that brings the content back. If more than one cell has content, a dialog says how many will be cleared, first |
| Insert / delete rows or columns | A merge grows, shrinks or moves; one cell left is no merge |
| Sort over merges | Refused, unless every row has the same merges within the row, which then stay as they are. A *co-editor's* sort can't be refused: merges stay in place, cells move, and content that ends up covered is announced as above |
| Fill, paste onto part of a merge | Refused with the merge's address. A source copied with merges brings them (HTML `rowspan` / `colspan` both ways), one undo step |
| Spill into a merge, array in a merge | `#SPILL!`, announced as "blocked by merged cells"; the engine gets merges as it gets tables |
| Table over a merge | Refused both ways, naming the other |
| Filter | A merge over hidden rows shrinks |
| Column fit | Merged cells don't count |

API `mergeCells(range, { center?, across? })`, `unmergeCells(range)`, `getMergedRanges(sheet?)`, `mergeAt(cell)`; events `before-merge-change`, `merge-change`; toolbar item `merge`.

## 7. `.xlsx`: `y11n-spreadsheet/xlsx`

```ts
const { workbook, activeSheet, report } = await readXlsx(bytes);   // ArrayBuffer | Uint8Array | Blob
sheet.loadWorkbook(workbook);
sheet.activeSheet = activeSheet;
const saved = await writeXlsx(sheet.getWorkbook());                 // { bytes, report }
```

**Parts**, each DOM-free with tests of its own: `zip.ts` (central directory, stored and deflate through `CompressionStream` / `DecompressionStream`, no dependency. Where a runtime can't stream `deflate-raw`, such as Node 18, a small built-in inflate reads and entries are written stored; both paths are tested), `xml.ts` (a small
pull tokenizer and an escaping writer: no DTD, no entities but the five and character references), `package.ts` (relationships and content types), then one file per part with `read` and `write` side by side
so they can't drift: `strings`, `styles`, `sheet`, `names`, `tables`, `conditional`, `validation`, `comments`, `drawings` (charts, slicers), `sparklines`, `protection`; `formulas.ts`; `units.ts`; `report.ts`.

**What is carried.**

`readXlsx` also returns `activeSheet` (the model doesn't store one; `writeXlsx` takes it as an option).

| Part | Read | Write |
|---|---|---|
| Values, shared and inline strings, errors, booleans, 1904 dates | all; rich text as plain text (reported) | all; computed values cached, so viewers that don't calculate show them |
| Formulas | shared, array, dynamic arrays (`cm` metadata), data tables, `_xlfn.` / `_xlws.` / `_xlpm.` prefixes, `[#This Row]` | the same back, with prefixes and metadata, so Excel doesn't put `@` in front |
| Formats | number formats, fonts, fills (solid; others by nearest colour), borders, alignment, protection, theme colours with tint, named styles resolved | deduplicated style table |
| Sheet | widths, heights, hidden, default sizes, frozen panes, filter, merges, tab order | same |
| Names, tables (with totals and style bands), validation, conditional formats incl. bars, scales, icons (`x14`), sparklines, comments (threaded, and old notes) | yes | yes; threaded comments with the note Excel wants beside them |
| Charts | the eight types with series, titles, axes, legend, colours | yes |
| Pivot tables | an Excel pivot's cells as values, reported; ours are formulas | as their `GROUPBY` / `PIVOTBY` formula (Excel 365) |
| Slicers on tables, scenarios | yes | yes; slicers on our pivot tables, which are formulas to Excel, are reported |
| Filters | the sheet's and every table's | same |
| Macros, external links (cached values kept), images, shapes, hyperlinks (text kept), hidden sheets (`hiddenSheets: 'include' \| 'skip'`), sheet passwords, print setup, workbook iteration | reported | reported where the model has them |

- **Report**: `{ code, severity: 'lost' | 'changed' | 'info', sheet?, cells?, count, message }[]`, messages from the i18n files in the caller's locale, grouped (one entry per kind and sheet), so a host can
  show a readable list; the story shows it as a real list in a labelled region that gets the focus.
- **Functions we don't have** are found by asking the engine's registry: the formula is kept and shows `#NAME?` (reported with cells), or with `unknownFunctions: 'values'` its cached value is used.
- **Untrusted files**: bounds on entries, unpacked size (256 MB) and ratio, checked while inflating, not from the header; sizes and counts from `WorkbookLimits`; the result goes through `parseWorkbook()`, so nothing reaches a
  grid that a stored workbook couldn't. Text from a file is only ever text. Errors are `XlsxError` with a code (`not-a-zip`, `encrypted`, `too-large`, `xls`, …).
- **Off the main thread**: `readXlsx` / `writeXlsx` yield every 20 ms, take an `AbortSignal` and `onProgress`; they also run in a worker, as they touch no DOM. `xlsx/` has its own `tsconfig.xlsx.json`: no DOM library, a small declaration file for the streams, `Blob` and `AbortSignal` that browsers, workers and Node share.
- **Budget**: ≤ 45 kB gzip beyond the shared engine chunk; not in `index.js` (`scripts/check-xlsx-dist.mjs`).

**How it is checked.** Files made by openpyxl, XlsxWriter and LibreOffice are read; ours are opened by LibreOffice (recalculated, values compared) and openpyxl (styles, merges, validation compared); `write → read` is the identity
on the round-trip fixture and on random workbooks (fast-check); XML of every written part is checked against the element order of the ECMA-376 schemas, which is what Excel rejects files over. Excel itself can't be run here; the PR says so.

## 8. Comments

**Object.** One per comment, so two replies written at once are both kept: `{ id, cell, author: { id?, name }, text, at, edited?, parent?, resolved? }`. A reply names its `parent`; `resolved` is on the first.
A reply stores the same `cell` as its first comment and moves with it, so deleting a row takes the whole thread out and undo brings all of it back. Deleting the first removes its replies in one command. A reply whose first comment a co-editor deleted at that moment is shown as a thread of its own ("reply to a deleted comment"), never dropped behind
someone's back. Text is plain, ≤ 32,767 characters.

- **They follow their cell**: structure changes, sorts (a co-editor's too: `permute`, section 11), and cut and paste, which moves the thread. Copy and paste (`all`) copies it as new comments; Paste Special gets "Comments". Clearing contents keeps it; the cell menu has "Delete comments". Pasting is one undo step with the cells.

- **Who writes**: property `currentUser = { id, name }`. One's own comments can be edited or deleted; a host decides otherwise in the cancelable `before-comment-change`. Without a `currentUser` the author is "Author" of the locale.
- **Read-only and protected** grids show comments; `SheetProtection.allowComments` and the property `commentsInReadOnly` let reviewers write in them.
- **In the cell**: a corner mark, filled for open, outlined for resolved; the mark sits in the corner opposite the validation mark. sr-only "comment by Ann, 2 replies". The announcement says "has 3 comments, Shift+F2 opens them".
- **Card** `<y11n-comment-card>` (Shift+F2, the mark, the cell menu, Insert menu): a labelled modal beside the cell, by the repo's modal rules. The thread is a list; each item has author, a `<time>`, text and its buttons (named "Edit comment by
  Ann"); then the reply field (Ctrl+Enter sends; the button too). An unsent text is kept when the card closes, for that cell, and said so. Focus after sending stays in the field; after deleting goes to the next item, else to the cell.
- **Pointer preview** after 400 ms on the mark: can be hovered, closes with Escape, doesn't cover the cell (1.4.13).
- **All comments** (Insert menu, toolbar item `comments`): a dialog listing threads of the workbook by sheet, filter open / resolved, Enter goes to the cell.
  "Next comment" / "Previous comment" in the cell menu.
- API `addComment(cell, text)`, `replyToComment(id, text)`, `updateComment`, `removeComment`, `resolveComment`, `getComments(sheet?)`, `openComments(cell?)`; event `comment-change`. A co-editor's new comment on the active cell is announced once, politely.

## 9. Slicers

**A filter per table comes first.** Two tables with slicers on one sheet are the normal dashboard, and `.xlsx` files filter each table on its own. So a sheet holds a small immutable list of `FilterState`s: at most one free range (as today) and one per table (`table?: id`). `filterAt(cell)` finds the one a cell belongs to; hidden rows are the union. Every present path
(menu, headers, sort, reapply, undo, `SUBTOTAL`, structure changes) asks `filterAt` or the union.
- *One rule for the API*: `setColumnFilter`, `openFilterMenu`, `removeFilter`, `reapplyFilter(AsUser)`, `toggleFilter` and `getFilter` take an optional last `{ table }`. Without it they mean the filter at the active cell, else the only one on the sheet, else none: getters give `null`, programmatic setters throw a `RangeError` that names the tables, user-level ones announce it.
  With one filter that is exactly 2.3. `setFilter(range)` on a table's range sets that table's; `getFilters()` lists all. `filter-change` gains `table?` (its `hiddenRows` are that filter's own). Ctrl+Shift+L, the toolbar and `toggleFilter()` are one and the same: in a table they mean that table, elsewhere the fallback above; Ctrl+Alt+L reapplies them all.
- *Stored*: a workbook whose sheet has one filter stores it in `filter`, as 2.3 did; only a second one goes to `tableFilters` (version 3).
- `host.setCriteria(sheet, target, column, values)` works on any sheet, shown or not, so a slicer can stand on a dashboard sheet away from its table; it is a view step in the undo history and never sent to co-editors. Its batch names the slicer's sheet as the one to show (`shows`), so Ctrl+Z on a dashboard doesn't throw the user onto the data sheet.

**Object.** `{ id, source, field, title?, anchor, columns, sort }`. `source` is `{ table: id }` or `{ pivot: id, sheet }`. `field` is a *formula*, so the present rewriting renames and moves it: `=Sales[Region]`, or for a pivot over a plain range its header cell, `=Data!$B$1`.

- When its table, pivot table or column is deleted, by whomever, the slicer stays, says "Sales was deleted" and offers "Remove slicer"; undoing the deletion brings it back to life.
- On a **table** it sets that column's criteria in the table's filter.
- On a **pivot table** it sets the model's `filters` through `updatePivot`, so the formula changes, for everyone, as in Excel.
- `<y11n-slicer>`: a labelled group with a heading, "Select all", "Several" (toggle) and the values as a multi-select `listbox` (arrows, Home, End, typing, Ctrl+A). One rule for pointer and keys: with "Several" off, a click or Space selects just that value (again: all of them); with it on, both add or remove. Ctrl+click and Ctrl+Space always add or remove. Selected values have a check mark
  as well as a fill. Values that other filters leave without rows come last and say "no rows". After a change: "2 of 5 regions, 40 rows shown", debounced. Long lists are searched and drawn in part (`aria-setsize` / `posinset`).
- It lies on the same layer as charts. What the chart layer does for any floating thing (place, clip, move, size, keys, scroll through, never hide the focused cell) moves out of `extensions/charts.ts` into `controllers/floating-layer.ts`, which knows only a list of boxes and the viewport interface it declares itself (`HostViewport` satisfies it); charts are its first user and their tests its gate.
- Alt+Shift+J goes to the next chart *or slicer*. Insert menu and toolbar item `slicer`; the table and pivot menus have "Insert slicer…", a dialog with a checkbox per column.

## 10. What-if

**Goal Seek** (`whatif/goal-seek.ts`): set cell, value, changing cell. The solver only knows `f(x)`: bracketing from the present value, then Brent; 100 steps, tolerance 1e-9 relative (Excel's default is a rough 0.001). `f` is `engine.evaluateWith(overrides, cell)`: a pure pass that reads
the given cells' values instead of the stored ones, so nothing on the sheet changes while it searches. The dialog shows the result ("B4 = 1,250.00 gives C9 = 0") in a status, *then* "Keep" writes it as one normal, vetted edit. No solution: it says how close it got. Works off the clock budget and can be cancelled.

**Data tables**: `=TABLE(row_input, col_input)`, Excel's own notation, in the top-left result cell, and spills:
- *Two inputs*, `=TABLE(B2, B3)`: the row above holds values for B2, the column to the left values for B3, the corner the formula. *One input*: `=TABLE(, B3)` has values down the left and one or more formulas in the row above; `=TABLE(B2, )` the reverse.
- *How far*: each axis is the run of non-blank cells from the first one next to the anchor to the first blank; no run is `#REF!`. The blank cell that ends a run is a dependency too, so typing there lengthens the table. Optional third and fourth arguments give the size where a file's `ref` differs from the run (import sets them; export writes the `ref` and leaves them out).
- Inputs must be on the table's own sheet, as in Excel; the values it writes are arrays of results, errors stay in their cell.
It is a special form in the engine on the same `evaluateWith`: dependencies
of the inner evaluation are recorded for the outer cell, a `TABLE` inside a `TABLE` is `#CALC!`, and cells × reach is bounded by the time budget. The dialog writes the formula.

**Scenarios**: `{ id, name, comment?, cells: [{ cell, value }] }` (≤ 32 cells, as in Excel). Manager dialog: add from the selection, show (a normal vetted edit), edit, delete, and "Summary" → a new sheet with inputs and chosen results per scenario, computed with `evaluateWith`.

All three: menu and toolbar item `whatIf`; API `goalSeek(options)` (returns the result, writes with `apply: true`), `addScenario`, `showScenario`, …

## 11. Shared plumbing

**Finding commands.** The cell menu (right click, Shift+F10, Menu key) now opens on every cell, grouped: Cut / Copy / Paste…; the extension entries of what the cell is in; Insert, Delete, Hide, sizes for whole rows or columns; Merge; Comment; Validation; Format cells…; Describe cell. Shift + right click still gives the
browser's, a `contextmenu` a host has already `defaultPrevented` opens nothing, and `cell-menu="objects"` keeps 2.3's behaviour. Entries that don't apply are disabled with the reason, not missing: `MenuEntry` and `y11n-menu` get `description`, shown small under the label and tied by `aria-describedby`; disabled items stay reachable with the arrows. Submenus: none; groups with separators. The Insert menu gets comment, slicer; a **Data menu** (Alt+Shift+D) has validation, what-if, merged and invalid cells.

**Changes for 2.3 hosts**, in the changelog under *Changed*, each with the property that undoes it: the cell menu on every cell (`cell-menu="objects"`), numbers that don't fit (`overflow-numbers="clip"`), rows as tall as their wrapped text or large font (`auto-fit-rows="false"`), Ctrl+1 and Ctrl+9 (`disabledShortcuts`). The inline editor and the formula bar's input are `<textarea>`s; `part` names and key behaviour stay. Everything else is additive.

**Following a sort.** `ObjectKind.permute?(object, sort: { range, targets, order })` returns the object where its cell went. Comments have it; the other kinds stay in place, as in Excel. The grid's sort batch, its undo (`objects` before and after, as structure batches have), `applySort`, `transformOverSort` (which now moves in-flight `setObject`s) and the history transforms call it
through `permuteSheetObjects()` in `sheet-objects.ts`; cases in the oracle and the convergence test ("comment added while a co-editor sorts").

**Layers.** `module-boundaries.test.ts` gets:

| Layer | New modules |
|---|---|
| 1 | `formats/` (imports only types from `types.ts`, whose `formatNumber()` calls it; the date-serial helpers both need move to `utils/date-serial.ts` and stay re-exported) |
| 2, kept apart from each other and from tables, pivots, charts | `merges/`, `validation/`, `comments/`, `slicers/`, `whatif/` |
| 4 | `engine/`: `evaluateWith`, `TABLE` |
| 5 | `controllers/{row-fitter,floating-layer}.ts`, dialogs, card, slicer |
| 6 | `grid/`: layout, window, parts, extensions |
| 4, imported by nothing but its entry | `xlsx/`; entry `src/xlsx.ts` in 7 |

`slicers/` knows neither tables nor pivots: it works on `SlicerSource { fields, values(field), selected(field), select(field, values) }`, which `grid/extensions/slicers.ts` gets from the host (`host.slicerSource(source)`, answered by the tables and pivots extensions through a hook). `types.ts` keeps the data types only.

**Extension seam.** `GridExtension` gains `anchorOf?(cell)`, `displayOf?(cell)`, `grow?(range)`, `span?(cell)` (merges), `slicerSource?(source)` (answered by tables and pivots), `block?(change)` (why a sort, fill, paste or table is refused), `describe?(cell)` (for "Describe cell") and `checkInput?()` (validation). Nothing in the grid names a feature. New: `extensions/{merges,validation,comments,slicers,whatif,format}.ts`.

**Out of the main component** (moves without a change of behaviour, first, each with the present tests green): `grid/styles.ts` (the 830 lines of CSS), `grid/axis-layout.ts`, `grid/window.ts` (visible range, frozen offsets, ensure visible), `grid/parts/` (find bar, filter menu, choice picker, values card, Paste Special as render functions with a
narrow interface). The boundaries test holds the file to a line count, set after step 1 and only ever lowered; the goal at the end is 12,500.

**Storage.** `WORKBOOK_VERSION` 3; `requiredVersion()` says 3 only when a sheet uses something new, so other workbooks stay byte for byte what 2.3 writes (fixtures). Whether any cell does is found in the pass that already writes a changed sheet's cells, and remembered per cells object (`WeakMap`), so unchanged sheets are never scanned again. `OPERATIONS_VERSION` 3. A 2.3 client refuses a version 3 workbook with its present message. What a user may add per sheet: 10,000 merges, 1,000 validations, 10,000 comments, 64 slicers, 251 scenarios; reading accepts four times each, so `objectsPerSheet` becomes 40,000 and stays a ceiling a host can lower. Lists are changed in bulk (`withObjects()`, one sort), and merges are looked up through a sorted interval index, so a merged whole column is one entry.

**Co-editing.** New kinds are `setObject` / `removeObject`; heights, hidden lines and default sizes have operations of their own, borders a part of `setCells` of their own. Each gets its case in the oracle, the remote round trip, the objects fuzz and the convergence test. Two merges over each other, a table removed and brought back under its slicer, two replies at once, a rule carved while its range moves, are named cases.

**i18n.** Every string in English and Turkish, `ns/{format,sizes,validation,merges,comments,slicers,whatif,xlsx,menu}.ts`; plurals; whole sentences.

**Headless.** `HeadlessWorkbook.render()` returns borders, spans (`rowSpan`, `colSpan`; covered cells left out), heights and hidden lines; formats go through the same renderer (parity test); `validate()`.

**CSP, forced colours, reduced motion, zoom.** Inline styles only through `inlineStyle`; the CSP page gets each feature; at 400% zoom dialogs are one column and scroll.

**Bundle.** Dialogs, card and slicer load on first use. Budget on `index.js` + shared: +35 kB gzip; `engine.js` +15 kB.

## 12. Order of work

Each step ends green (typecheck, unit, build, its e2e) and is its own commits.

1. *In parallel*: (a) moves out of the main component; (b) `formats/` with `TEXT`; (c) `xlsx/` zip, XML and what the 2.3 model already holds; (d) `evaluateWith`, goal seek solver, `TABLE`.
2. Storage version, layers, operations, `permute`, kinds without UI (`merges`, `validations`, `comments`, `slicers`, `scenarios`), heights, hidden lines, default sizes and a filter per table in storage and operations; oracle, round trip, convergence.
3. Axis layout in the grid, heights, hiding, borders, format dialog, cell menu everywhere.
4. Merged cells. 5. Validation. 6. Comments. 7. Floating layer, slicers. 8. What-if dialogs.
9. `.xlsx` for the new parts; interoperability tests.
10. README, stories, CLAUDE.md, changelog; `future-work.md` replaced; full e2e; PR; review rounds until no P0 or P1 is left.

## 13. Tests

- *Conformance*: `number-formats.json` (≥ 150 cases, `src` honest), `data-tables.json`.
- *Properties*: format render never throws and rounds as `toFixed` does in exact cases; axis layout = naive; merges navigation and growth with hidden lines; colour repair reaches 4.5:1 on any fill; `carve` keeps coverage; goal seek on monotone functions; `.xlsx` round trip; zip and XML on random bytes give an `XlsxError`, never a hang.
- *Accessibility*: axe on every dialog, menu, card and slicer in light, dark and forced colours; the accessibility tree of merged rows; every feature done once with the keyboard only; focus return; announcements in both languages; targets ≥ 24 px.
- *Compatibility*: 2.3 fixtures byte for byte; limits; mixed versions refused.
- *E2E* in Chromium incl. the CSP page and Storybook axe. NVDA, JAWS, VoiceOver and Excel can't be run here: listed in the README as checks by hand, and the PR says they weren't done.

## 14. Not in this release

Outline groups; timelines; Solver; iterative calculation; images and hyperlinks; rich text in a cell; hidden sheets as a state; pivot caches; print layout; Find and Replace; worker recalculation; password hashes.

## 15. Review of this plan

An independent reviewer (a fresh agent that read the plan against the code) scored each round.

| Measure | Round 1 | Round 2 | Round 3 |
|---|---|---|---|
| Accessibility | 7.5 | 8.5 | 9 |
| Excel compatibility | 6.5 | 9 | 9 |
| UX | 7 | 8.5 | 9 |
| Modularity | 7 | 8.5 | 9 |

*After round 1*: rows are fitted by each reader, never sent; merges got a display anchor and count as one cell; format colours win and are made readable against the real background; General numbers are rounded before `####`; `TABLE` has an extent; borders stay in place on a sort; a filter per table came into the release; comments follow sorts, cuts and copies; `permute`; the layer table.

*After round 2*: borders are written as a field of their own; a row's fitting follows from its cells and isn't stored; one rule for the API of several filters; undo on a dashboard stays there.
