# 2.0.0: localisation, co-editing, headless engine

**Why.** The Özcan Kimya ERP embeds `<y11n-spreadsheet>` for saved, shared, real-time co-edited
spreadsheets (decisions: that repo's `docs/adr/0088`–`0090` and the «Spreadsheets» section of its
`CONTEXT.md`). Its users are Turkish, its server must compute workbooks headlessly in Node for an AI
assistant, and some sheets ("Data Sheets") hold rows the host fetches per viewer and must never be
replicated or saved. This release gives the component what that needs, as general features: nothing
here is ERP-specific.

**Version.** 2.0.0. The work below is mostly additive, but `[Unreleased]` already holds breaking
changes (the toolbar rename, new toolbar defaults, changed formula results; `CHANGELOG.md:70-85`), so
all three workstreams ship together as one major release.

**Method.** Every task is test-first. Line references are `ys:N` for `src/y11n-spreadsheet.ts`,
otherwise file:line, as read on 2026-11-30 at `267aa8f`.

**Order.** W0 (shared foundations) → W1 (headless + workbook JSON + protection) → W2 (co-editing) and
W3 (localisation) in parallel → release. W2 needs W1's workbook type and stable ids; W3 needs W1's
single display path.

---

## W0. Shared foundations

1. **CI** (S). `.github/workflows/ci.yml`: `npm ci`, typecheck (both tsconfigs), `npm test`,
   `npm run build`, `node scripts/check-engine-dist.mjs`. Today the only workflow deploys Storybook.
2. **Hostile-input fixes** (S), each with a red test first:
   - `formatNumber` passes `decimals` unchecked to `toFixed`/`toExponential` (`types.ts:700-727`):
     `decimals: 1000` throws `RangeError` during recalculation. Clamp to an integer 0..20.
   - `parseConcat`/`parseAdditive`/`parseTerm`/`parsePower` (`parser.ts:407-438`) build left-deep
     trees in loops without counting depth (only `parseComparison` counts, :393). `'=' + '1+'×50 000 + '1'`
     parses 50k deep and `_eval` recursion overflows. Count loop iterations as depth; add a formula
     length cap in `parseFormula`.
3. **Stable ids** (S). Sheet ids are a per-instance counter (`_nextSheetId`, ys:647, :2053) and
   conditional-format rule ids are `cf-${n}` (ys:3225); both collide across co-editors and sessions.
   Add `SheetState.uid: string` (random UUID, generated in the component, never in the engine entry),
   `addSheet(name, { id })`, `getSheetId(name)`, `getSheetInfo()`; rule ids get random suffixes.
4. **Strict CSP** (S). A host serving `style-src 'self'` (no `'unsafe-inline'`, as the ERP's Caddy
   does) refuses `style="…"` attributes, and Lit sets bound style attributes with `setAttribute`: the
   grid's own `--cols`/`grid-template-columns` (ys:9136), the virtual-scroll spacers (ys:9337, :9401),
   the CF meter (ys:3393), the tab drop indicator (`y11n-sheet-tabs.ts:1268`), toolbar colour
   indicators (`y11n-toolbar.ts:1296`, :1311), CF icons (`conditional-icons.ts:101`) and the CF
   dialog swatch (`y11n-conditional-format-dialog.ts:738`). Move them all to `styleMap` (CSSOM, which
   CSP allows). Test: a Playwright page served with that CSP header records no
   `securitypolicyviolation` and the grid has width. Vite dev sends no CSP, so nothing else would
   catch it.
5. **`keepsEmptyCell(cell)`** (S). The engine's `_releaseGhostCell` (`formula-engine.ts:1395-1407`)
   keeps an emptied cell only for `format || readOnly`; any new flag on an empty cell (W1 `unlocked`)
   is deleted by a spill passing over it. One helper, used there and in `storedCell` (ys:123-130),
   `_applyRawValueByString` (ys:3618-3629), `_applyCellFormat` (ys:3895), `_setCellRaw` (ys:3614).
   Test: a spill over an empty unlocked cell keeps the flag.

## W1. Headless engine, workbook JSON, sheet protection

### W1.1 `y11n-spreadsheet/engine` entry (M)

The engine closure is already DOM-free (read, not run): `src/engine/*`, `src/types.ts` and
`src/utils/{references,conditional-format,sort,list,input-parse,delimited,series,sheet-names}.ts`
import only each other; the only lit import outside the component is type-only
(`controllers/selection-manager.ts:1`). The problem is packaging: `exports` has only `"."`, which
registers custom elements at import.

- `src/engine.ts` re-exports the DOM-free modules plus W1.2/W1.3; `src/index.ts` becomes
  `export * from './engine.js'` plus components (no public name changes).
- `vite.config.ts`: `lib.entry: { index, engine }`, `fileName: (_, n) => \`${n}.js\``, keep
  `external: /^lit/`, `chunkFileNames: 'chunks/[name]-[hash].js'`. `package.json` exports gain
  `"./engine"` and `"./package.json"`. Add the alias to `tsconfig.json` paths and `.storybook/main.ts`.
- Three guards: `tsconfig.engine.json` (`lib: ["ES2021"]`, `types: []`, `files: ["src/engine.ts"]`)
  so a DOM global fails to compile; `src/__tests__/engine-entry.test.ts` in the `node` environment
  that renders a fixture and walks the import graph refusing lit/components/controllers;
  `scripts/check-engine-dist.mjs` that imports `y11n-spreadsheet/engine` from `dist` in plain node.

### W1.2 One display path, and headless rendering (M + M)

Number formats are applied by the component in five places with two code shapes (`_prepareSheetData`
ys:1902-1905, `_formatOtherSheets` ys:3514-3529, `_applyNumberFormatToCell`/`_plainNumber`
ys:3564-3575, `_setCellRaw` ys:3602-3606, `_applyCellFormat` ys:3901-3909); the engine writes raw text.

- **Parity test first** (`headless-parity.test.ts`, jsdom, red): a fixture with currency/percent/date/
  scientific formats, formatted empty cells under a spill, blocked and off-sheet `#SPILL!`, errors,
  lists, cross-sheet formulas on a non-active sheet, names, volatile functions under an injected
  clock. Mount, `loadWorkbook`, compare every sheet's `displayValue`/`type` with `renderWorkbook`.
- `src/engine/display.ts`: `plainNumber`, `displayText(engine, key, cell, sheet, opts?: { locale })`,
  `applyDisplay`. All five sites call it. W3 adds the locale in this one place.
- Engine: `new FormulaEngine({ now?: () => serial })` — NOW/TODAY read the host's local time
  (`functions.ts:1381-1397`), so the server would use its own timezone; `engine.cellValue(key, sheet)`
  (typed committed value; `Number(displayValue)` loses digits, `values.ts:159`);
  `engine.replaceSheets(sheets, names)` keeping registered functions.
- `HeadlessWorkbook.load(wb, { functions, now, sheetCells, limits })` with `setSheetCells` (one
  recalc), `cell`, `cells(sheetId, range?)` (paging for the assistant), `render()`;
  `RenderedCell = { key, ref, raw, value, type, display, error?, spilledFrom?, spill? }`.
  `load` must call `setSheetSize` per sheet (off-sheet `#SPILL!` depends on it). Computed
  conditional-format labels: phase 2.
- `literalCell(value, format?)` in a pure `src/utils/literal.ts` (moved from `literalFor`,
  `clipboard-manager.ts:56-66`): host data must read back exactly — today `literalValue`
  (`values.ts:180-188`) turns `00123`, `TRUE`, `#N/A` into numbers/booleans/errors and runs `=…` as a
  formula. Dates become a serial plus a date format.

### W1.3 Whole-workbook JSON (M + L)

No single save/load exists; per-sheet state is reachable only for the active sheet.

```ts
interface Workbook {
  format: 'y11n-workbook'; version: 1;
  sheets: WorkbookSheet[];                                   // tab order
  names?: { name: string; refersTo: string; sheet: string | null }[];   // sheet = id
  protection?: { structure?: boolean };
  meta?: Record<string, unknown>;                            // opaque host data, ≤ 64 KB
}
interface WorkbookSheet {
  id: string; name: string; rows: number; cols: number; local?: true;
  cells: Record<string /* row:col */, { rawValue: string; format?: CellFormat; readOnly?: true; unlocked?: true }>;
  frozenRows?: number; frozenCols?: number; colWidths?: Record<string, number>;
  filter?: { range: SelectionRange; columns: FilterColumn[] };   // hidden rows recomputed on load
  conditionalFormats?: ConditionalFormatRule[];
  protection?: SheetProtection | null;
  meta?: Record<string, unknown>;                            // e.g. the host's Data Sheet binding
}
```

- Never stored: `displayValue`, `type`, `spill`, `spilledFrom`, `array`, ghost cells, selection,
  scroll, active sheet. `storedCell`/`cloneCell` move from ys:101-130 to a pure util.
- `parseWorkbook(json: unknown, limits?)` → `Workbook` or `WorkbookError` with `{ path, message }[]`.
  Walk known fields only; build `Map`s; cell keys `/^\d+:\d+$/` (also rejects `__proto__`); sheet
  names through `validateSheetName`, unique ignoring case; ids `[A-Za-z0-9_-]{1,64}`. Default limits
  (overridable): ≤ 64 sheets, sizes ≤ `MAX_ROWS`/`MAX_COLS`, ≤ 250k stored cells per sheet and 1M per
  workbook, `rawValue` ≤ 32 767 chars, formulas ≤ 8 192, ≤ 10k names. `CellFormat`: `decimals` 0..20,
  `currencySymbol` ≤ 8, `datePattern` ≤ 64, `fontSize` 6..96, colours validated (they reach
  `styleMap` for other users). CF rules through `normalizeConditionalRule` (`conditional-format.ts:310`).
- **Compute is not bounded by validation** (`SEQUENCE(1000000,10)` is legal: `MAX_ARRAY_CELLS`
  10M, `functions.ts:409`). Document that a server runs `HeadlessWorkbook` in a `worker_threads`
  Worker with a timeout and `resourceLimits`; optional engine `deadline`.
- Versioning: `migrateWorkbook` chain `v → v+1`; newer versions rejected. W3 bumps it if the canonical
  encoding of anything stored changes.
- Component: `getWorkbook({ omitCells?: sheetId[] })` (local sheets' cells are always omitted);
  `loadWorkbook(wb, { sheetCells?, preserveView?, preserveHistory? })` — validate, cancel edits and
  dialogs, refuse during a paste, rebuild the engine once, one recalc, reapply filters, fire
  `workbook-load`; `setSheetsData(Record<name, GridData>)` with one recalc. Round trip
  `getWorkbook(loadWorkbook(x)) ≡ x`.

### W1.4 Sheet protection (S + M + M + M)

Today: whole-component `readOnly` (~50 checks) or per-cell `readOnly` (empty cells stay editable);
`_isCellLocked` (ys:3953) is the single choke point.

- Excel's model: `SheetState.protection: { allowFilter?: boolean } | null` and per-cell
  `CellData.unlocked?: true`; `readOnly` beats `unlocked`. Workbook `structureProtected` covers sheet
  add/remove/rename/move and names.
- `_isCellLocked` = `readOnly || (protection && !unlocked)`, which covers `_vetUserBatch`, editing,
  the formula bar, formatting, sort (only if every moved cell is unlocked), `aria-readonly`.
- Refused on protected sheets: user structure changes, CF changes (manager opens read-only), undo of a
  batch that touches a now-locked cell, the fill handle into locked cells. Allowed: filter (unless
  `allowFilter: false`), freeze, widths, autofit — as in read-only mode today.
- Announcements say "protected sheet" when that is the cause; tabs show a lock icon and hidden
  ", protected". Toolbar: grid `isCommandAllowed(cmd)` read by `_sync`; `protection-change` and
  `workbook-load` join `SYNC_EVENTS`.
- API: `setSheetProtection`, `getSheetProtection`, `structureProtected`, `setCellsUnlocked`; not
  undoable; fire `protection-change`; programmatic APIs and remote applies ignore protection. No
  passwords: protection is UX, the host's server enforces.

### W1.5 Performance (M)

Workload: 10 Data Sheets × 10 000 rows × 10 columns (~1M literal cells) plus ~3k authored formulas.
Estimated (to be measured) 2–4 s and 300–500 MB cold. Hot spots read in the code:
`recalculateAffected` resets `used` on every sheet per call (`formula-engine.ts:810`) and `_usedRange`
rescans every key; `pass.ranges.clear()` on each spill write (:1289, :1331); `_eachDependent`
(:1465-1477) scans all range nodes per visited cell; `setData` → `_reset()` (:494-501) makes each
Data Sheet refresh a full recalc. A non-gating vitest bench (build, load, recalc, render, one edit,
one refresh, heap) with targets ≤ 3 s / ≤ 500 MB cold, ≤ 50 ms per edit, ≤ 600 ms per refresh, and a
gating scaling test (20k rows / 10k rows < 2.6×) that catches quadratic regressions on any machine.

---

## W2. Co-editing: operations out, remote operations in, presence

Server design (ERP ADR-0089): the server orders operations, persists a log, broadcasts; cell edits are
last-writer-wins; a stale structural operation is rejected and its client replays; undo covers only
one's own changes.

### Why the existing events are not enough

`cell-change` has no sheet and no format, though typing `15%` sets a format (`types.ts:186`,
`_interpretInput` ys:6006), and a user edit suppresses `data-change` (ys:3798). `data-change`
(`types.ts:225`) has no sheet or formats, yet paste, sort and structure undo move formats.
`format-change` on undo reports only the first delta's format (ys:5894-5911). `sort-change` carries a
spec whose replay depends on the locale collator (`utils/sort.ts:26`) and the viewer's filter
(ys:4420). `column-resize` reports a reset width as pixels (ys:5669). `sheets-change` uses names only.
Nothing distinguishes a remote apply, so hosts would echo. The legacy events stay as notifications;
a new stream carries replication.

### W2.1 Operations (M)

`operation` event with `{ transaction, inverse? }`; `Transaction = { id: clientId:n, ops, sequenced,
source: 'user'|'undo'|'redo'|'programmatic', applied }`. Sheets by stable id, cells by `"row:col"`,
values as canonical `rawValue`, formats as whole `CellFormat`.

| Last-writer-wins (coordinates, not sequenced) | Sequenced |
|---|---|
| `setCells { sheet, cells: { key, value?, format? }[] }` (value and format are separate fields) | `structure { sheet, axis, kind, index, count }` (replayed as intent) |
| `setColumnWidths { sheet, columns: { col, width \| null }[] }` | `sort { sheet, range, keys, hasHeader, targets, order }` — the permutation, not the spec |
| `setFrozen { sheet, rows, cols }` | `addSheet`, `removeSheet`, `renameSheet`, `moveSheet` |
| `setConditionalFormats { sheet, rules }` | `setName`, `removeName`, `renameName` |

Not emitted: filters (per viewer), selection, scroll, `readOnly`, property assignments, loads, and
anything on a `local` sheet. Emission at the choke points: `_finalizeBatch` (ys:3791, covers
progressive paste), `_applyStructureBatch` (:4241), `_applySortBatch` (:4490), `_applyWidthBatch`
(:5672), `_applyConditionalBatch` (:3288), `_setFrozen` (:5434), the four sheet methods (:2050-2177),
`_namesChanged` (:2206), `_renameNameEverywhere`. `'remote'` joins every `source` union.
`src/collab/operations.ts` (DOM-free): types, `transformOperation`, `invertOperation`; move
`renameSheetInFormula` (`formula-engine.ts:2855`) to `utils/references.ts` and export `shiftIndex`.

### W2.2 Applying remote operations (L + L + M)

- Prerequisite refactor (L): structure, sort, width and CF application work only on the shown sheet
  (ys:4241-4345). Make them take a `SheetState`. A silent view swap is not an option: `_loadSheet`
  bumps `_structureRevision`/`_mutationCount` (ys:1947), which aborts the user's async paste.
- `applyRemote(tx, { author })`: no history, no `_restoreSelection` (it focuses the grid,
  ys:3643-3659), bypasses protection, locks and validation, works under `read-only`. Remote cell ops do
  not bump `_dataGeneration`; remote structural ops do (an in-flight paste aborts with the existing
  message, ys:7341-7350). Queue remote transactions during a progressive paste and flush after it.
- The user's selection, edit and scroll follow the content through a remote structural op; refocus
  only if the grid had focus (`_gridHasFocus`, ys:4804). An open edit survives a remote write to its
  cell (the user's commit comes later and wins); it is cancelled with an assertive announcement if its
  row, column or sheet is deleted. Formula text being typed is not rewritten.
- A third, polite live region for remote changes; by default only what concerns the user ("B3
  changed by Ana", "Ana inserted 2 rows above row 5"), coalesced per second.

### W2.3 Undo with others editing (M)

- Cell and width batches: undo reverts a delta only if the current value still equals its `after`
  (the rule structure undo already applies to other sheets' formulas, ys:4296-4313); the redo batch
  holds only what was reverted; "Nothing undone: Ana changed those cells since" when nothing was.
- A remote structural op on sheet S: transform S's batches newer than the newest local structure or
  sort batch on S (shift keys, drop deltas on deleted cells, rewrite formulas with
  `adjustFormulaForStructureChange`, `references.ts:262`; CF with `adjustRulesForStructureChange`,
  `conditional-format.ts:474`), drop that batch and everything older on S, clear S's redo.
- Undoing a structure change sends the inverse `structure` plus stale-checked residual `setCells`,
  or an undone delete would leave `#REF!` behind.

### W2.4 Rejection and replay (M + L)

- Server, without the engine: `submit { txId, base, sequenced, ops }` is rejected if
  `base < lastStructuralSeq`, or if `sequenced && base < head`, or if unauthorised (viewer,
  protected sheet, local/Data Sheet); otherwise `seq = ++head`. Per connection, messages arrive in
  sequence order and a rejection after every lower-numbered broadcast.
- **ADR-0089 was amended to match:** a *cell* op whose base precedes an accepted structural op is also
  rejected (its coordinates are stale); the client transforms it over that op and resends. The server
  never transforms.
- In `collaborative` mode, sequenced user actions are proposals (`applied: false`), applied on
  `confirmTransaction(id)` and re-proposed or discarded with an announcement on
  `rejectTransaction(id)`. So the component never rolls back a structural op; rollback (via `inverse`)
  exists only for authorisation-rejected cell ops.
- `CollabSession` (in the package, transport-agnostic): one transaction in flight, local ops merged
  meanwhile; shadowing of remote writes to fields a pending op also writes; transform of pending ops,
  inverses and shadows over incoming structural ops; resync through
  `loadWorkbook(snapshot, { preserveView: true })` on gaps or reconnects beyond the log. Plus
  `createMemorySequencer` for tests and hosts.
- Headless `applyOperations(workbook, txs)` (M) — for server compaction every 500 ops and as the test
  oracle.

### W2.5 Local (Data) sheets (M)

Today `setSheetData` drops only that sheet's history (ys:1492-1513) and `setData` bumps a global
`_dataGeneration` (ys:3454), which can abort a paste elsewhere. Add `addSheet(name, { local: true })`
/ `setSheetLocal`: content, structure, sort, widths and CF of a local sheet are never emitted and
remote ops aimed at it are ignored (its add/rename/move/remove are shared). `replaceSheetData(name,
data)` diffs incrementally, emits nothing, keeps every other sheet's history and the selection.
`_dataGeneration` becomes per sheet.

### W2.6 Presence (M)

`collaborators: { id, name, color, sheet, activeCell, range?, editing? }[]`; local `presence-change`
event (host throttles). Drawn in `_renderCell` (ys:9407), so virtual rendering and frozen panes come
free: an outline plus a visible name tag ("Ana", "Ana +1"), never colour alone; a `forced-colors`
dashed outline; sr-only ", Ana is here / editing" read when landing on the cell; Alt+Shift+P announces
everyone's position; `goToCollaborator(id)`; joins and leaves silent by default.

### W2 tests

Table-driven round trip (every action on A, apply the transaction on B, `getWorkbook()` equal);
undo policy; `applyRemote` side effects; `CollabSession` against the memory sequencer. A convergence
property test (fast-check, new dev dependency): three jsdom clients, seeded random interleavings of
edits, undo/redo, deliveries and forced rejections; at quiescence every client's stored workbook is
identical and equals `applyOperations(initial, log)`. Playwright `e2e/collab.spec.ts`: two grids on a
dev page — typing in A shows in B without moving B's focus, B's open edit survives, inserted rows move
B's selection, presence in frozen panes, Alt+Shift+P, axe, forced colours.

---

## W3. Localisation

### The boundary

**Stored stays canonical (en-US), without exception:** `rawValue`, `refersTo`, CF formulas and
operands, filter criteria, every event detail, `validateCell`'s argument, `getData`/`setData`, undo
snapshots, `toCSV`/`fromCSV`, and **`CellData.displayValue`**. About 40 internal paths read
`displayValue` back as data (sort `utils/sort.ts:38-46`, filter criteria ys:4631/:4894, clipboard
`clipboard-manager.ts:62-82`, `changeDecimals` ys:2656, `_editTextFor` ys:6046, `toCSV` ys:914, find
ys:2454, auto-fit ys:5779, CF `_cfValue` ys:763), and filter criteria are public API a host may
persist; localising it would break all of them and make co-editors and the server disagree.

**Localised text exists only at the edges:** a new `_shownText(key, cell)` used by `_renderCell`,
announcements, the formula bar's display, status bar, filter labels, auto-fit and Find; and the edit
boundary — out through `_editTextFor` (ys:6037), back in through `_interpretInput` (ys:6006), the name
manager's `normalizeRefersTo`, the CF dialog, and external paste. Public `getShownText(cellId)`.

The engine is canonical today: comparisons use locale-free `toLowerCase`, TEXT hard-codes
`toLocaleString('en-US')` (`functions.ts:1300`). Only `utils/sort.ts:26`
(`new Intl.Collator(undefined, …)`) follows the browser, and CF text rules use it
(`conditional-format.ts:885-891`), so co-editors can already see different highlights: CF gets a
fixed collator, user sort and the filter menu the display locale's.

### W3.1 Number and date text (S + M)

- `formatNumber(value, opts, locale?)`: canonical text, then mapped separators; tr percent is a prefix
  (`%15`); symbols that are signs go first (`₺1.234,56`), alphabetic ones after with a no-break space
  (`1.234,56 TL`). General numbers display as canonical text with `,` for `.`, ungrouped.
- `parseLocalInput(text, loc)` (en path byte-identical to `parseInput`): tr accepts `1.234,56`,
  `1234,56`, `%15`/`15%`, `₺1.200`, `1.200 TL`, `30.11.2026`, `30/11/2026`, `30.11.26`, with optional
  time, plus ISO. Text that would read back as a canonical number in tr (`1.5`) is stored as `="1.5"`
  and edited as `1.5` — the escape `literalFor` already uses.
- Series fill (`utils/series.ts:11`) gains tr day and month names, user locale first (`Mar`, `May`
  collide with English), matched with `toLocale*Case('tr')` so `SALI` matches `Salı`.
- Clipboard out: localised `text/plain` and `<td>` text so Turkish Excel reads the numbers, with
  canonical `data-raw` whenever the shown text differs (y11n → y11n stays exact across locales).
  Clipboard in from outside, non-en: localised plain and grouped numbers and formulas canonicalised;
  percent, currency and dates stay text, as in en today. Excel's `x:num` used when present.
- `todayText`/`currentTimeText` (ys:470-487), status bar (ys:6861-6935), CF dialog operands and labels
  (`describeCondition`, `conditional-format.ts:393-434`, which are announced), lists (`; ` between
  items in tr), filter menu labels (criteria stay canonical) all follow the locale.

### W3.2 Formula text (M–L)

`src/utils/formula-locale.ts`: `localizeFormula(canonical, loc)` and
`canonicalizeFormula(text, loc) → { text, problems }` — a lenient scanner that never throws (half-typed
and invalid formulas are stored too), copying string literals, quoted sheet names, identifiers
(`T.TEST`, `NORM.S.DIST`) and error literals untouched, tracking a `(`/`{` stack.

- tr syntax: decimal `,`, argument `;`, array columns `\`, rows `;` (array separators held as locale
  data; **to confirm on real Turkish Excel**, the Microsoft TR docs did not settle it).
- No `1,5`-versus-argument ambiguity in tr: `,` is never a separator. The risk is pasted en formulas:
  `=IF(A1>0,1,2)` would read `0,1` as 0.1, so a stray comma keeps the editor open with
  "Bağımsız değişkenleri ; ile ayırın". `_isRefPositionInFormula` (ys:6065-6074) treats `,` as a
  reference position, which is wrong in tr; it takes the locale's list.
- Unchanged-edit rule: committing exactly the localised text the edit started from stores the original
  raw value, so a no-op edit never "translates" an odd canonical formula.
- Function names, TRUE/FALSE and error codes stay English.

### W3.3 Turkish casing (S–M, independent, can land first)

A bug today, in every locale: `"İ".toLowerCase()` is `i̇` (two code units), so
`MATCH("istanbul", {"İSTANBUL"}, 0)` fails, wildcard compilation goes out of step
(`functions.ts:209, 216`), and sheet lookup misses `İstanbul`. Add a locale-free
`foldCase(s) = s.toLowerCase().replace(/i̇/g, 'i')` in `engine/values.ts` and use it at every
comparison-time `toLowerCase` (engine, `references.ts`, `sheet-names.ts`, `conditional-format.ts`, the
component, the name manager). UI-only matching (filter search, Find, series names) uses
`toLocale*Case(tag)`. A unit test greps `src/engine/` for `toLocale|Intl\.|localeCompare` outside
`calcLocale`-gated code.

### W3.4 Workbook calculation locale (S, then L)

String literals are data and cannot be translated at the edit boundary, yet they carry numbers and
dates: `COUNTIF(A:A; ">1,5")`, `VALUE("1,5")`, `="Toplam: "&A1` (Turkish Excel shows `1,5`, the engine
`1.5`), `TEXT(A1; "#.##0,00")`, `UPPER("istanbul")` (Turkish Excel: `İSTANBUL`). Following the
viewer's locale would make the server and co-editors compute different values. The deterministic
answer is a **workbook-level `calcLocale`**, stored with the workbook and passed identically to every
client and the server (`new FormulaEngine({ calcLocale })`), as Google Sheets does.
- Phase A (this release, S): UPPER/LOWER/PROPER with `toLocale*Case('tr')`.
- Phase B (L): number↔text coercion (`toNumber`, criteria, VALUE, `parseNumberText`), `&`/TEXT/FIXED/
  DOLLAR output and Turkish format codes, DATEVALUE with Turkish month names, SORT collation — through
  a module-level "current conventions" set at pass entry, because many functions call `toNumber`
  without a context. **Both phases ship in this release** (decision 14): the users are Turkish and
  joining text with numbers is everyday freeform use.

### W3.5 UI strings (M + L + M)

About 450–550 user-visible strings: `y11n-spreadsheet.ts` ~165 (announcements, `_getAnnouncement`
ys:9524-9575, status bar, find bar, filter menu, Paste Special, validation and skip messages),
toolbar ~110, CF dialog ~90, `conditional-format.ts` ~60 (rule and icon-set names, announced labels),
sheet tabs ~28, name manager ~27, formula bar ~6, `sheet-names.ts` 4 (refactored to codes).
Developer-facing `RangeError`/`TypeError` texts stay English.

- `src/i18n/strings-en.ts` (extracted verbatim, so en output is byte-identical) and `strings-tr.ts`,
  both typed `SpreadsheetStrings` so a missing tr key fails to compile. Messages are a string or
  `{ zero?, one?, other }` chosen by `Intl.PluralRules`, with `{name}` interpolation; one `t()` helper.
- The grid passes a resolved `l10n` object to its sub-components; the toolbar has its own `locale`
  and `strings`, inheriting its target's, re-synced on a new `locale-change` event. The grid sets
  `lang` on its wrapper and dialogs so screen readers pronounce Turkish.
- Toolbar presets and Ctrl+Shift+3/4 take locale defaults (`₺`, `DD.MM.YYYY`).

### W3.6 API, compatibility, tests

- Grid: `locale` (BCP-47; **unset = exactly today's behaviour**, the browser collator included;
  built-in `en-US` and `tr-TR`), `strings: Partial<SpreadsheetStrings>`, `calcLocale` (workbook data),
  `locale-change`, `getShownText`, `toLocalFormula`/`toCanonicalFormula`. Exports: `enStrings`,
  `trStrings`, `defineLocale` (checks the decimal separator differs from the argument and array
  separators), `localizeFormula`, `canonicalizeFormula`, `parseLocalInput`, `foldCase`. No new stored
  fields. Gate: with `locale` unset, every existing unit and e2e test passes unchanged.
- Unit: formula-locale tables; a round-trip property over the conformance corpus
  (`src/engine/__tests__/conformance/*.json`) plus ~5k generated ASTs — `canonicalize(localize(f)) ===
  f` and equal parse trees, never throwing on random strings; the tr editor invariant
  `_interpretInput(_editTextFor(cell)) === cell.rawValue`; `formatNumber` tr; `foldCase` in MATCH,
  COUNTIF, wildcards, sheet and name lookup; determinism — one workbook in a tr grid, an en grid and a
  bare engine gives identical `rawValue`, `displayValue`, CF results and names.
- E2E `e2e/locale-tr.spec.ts`: typing `1.234,56`, `%15`, `30.11.2026`, `1.200 TL`,
  `=SUM(A1;B1*1,5)`; reference picking after `;`; the stray-comma message; F2+Enter leaves raw
  unchanged; name manager and CF dialog; clipboard both ways; `Pazartesi` → `Salı`; Turkish live
  regions with axe under `lang="tr"`. A **pseudo-locale sweep**: every message wrapped `⟦…⟧`, every
  dialog, menu and control opened, and every text node, `aria-label`, `title` and live-region message
  must be wrapped or be data — it finds hard-coded strings that were missed.
- Native-speaker review of `trStrings`, with an NVDA and VoiceOver pass in Turkish.

Known, out of scope: letter shortcuts match `e.key.toLowerCase()` (ys:6462), and on a Turkish Q
keyboard Ctrl+I can arrive as `ı`; falling back to `e.code` would fix it.

---

## Additions requested by the host's plan

Found while planning the ERP side (its web and assistant plans), each small:

- **Sheet meta replicates.** `addSheet` carries `{ id, name, index, local, meta }`, and a new
  last-writer-wins `setSheetMeta { sheet, meta }`, or a Data Sheet's binding (kept in
  `WorkbookSheet.meta`) never reaches co-editors.
- **`replaceSheetData` takes a sheet id**, not a name: a co-editor's rename during a fetch would
  misroute the rows.
- **Typed reads on the component:** `getCellValue(sheetId, key)` and `resolveName(name)` (the host
  resolves filter cells and names), and an event after a recalculation so filter cells that are
  formulas can be re-read.
- **`parseOperations(json, limits)`** in the engine entry, the counterpart of `parseWorkbook`: the
  host's server validates submitted transactions without duplicating the op shapes. And
  `applyOperations` cheap enough for compaction (200k cells + 500 ops well under 250 ms; no deep
  clone per op).
- **`getViewport()`**: the visible range, so the host can tell its AI assistant what is on screen.
- Confirm in tests: no `operation` is emitted for `source: 'remote'`, nor for `setSheetProtection`
  and `setCellsUnlocked`.
- The engine entry's `exports` condition must resolve under `import.meta.resolve` (the host loads it
  in a `worker_threads` Worker from an eval'd source).

## Decisions taken in this plan (recommendations; reversible before implementation)

| # | Decision |
|---|---|
| 1 | Cell keys `"row:col"` everywhere, including JSON and ops; rendered cells also carry `ref`. |
| 2 | Protection: per-cell `unlocked` (Excel model), no passwords; filter allowed by default. |
| 3 | Hidden rows, active sheet and selection are not stored. |
| 4 | Unknown optional JSON fields ignored, `meta` round-tripped, newer versions rejected. |
| 5 | Filters are per viewer and never replicated; remote structure still moves them. |
| 6 | Format conflicts: last writer wins on the whole format object per cell. |
| 7 | Sequencing is workbook-wide (`base == head`), because of cross-sheet rewrites. |
| 8 | Sequenced actions are pessimistic proposals in collaborative mode, optimistic otherwise. |
| 9 | Stale cell ops are rejected and resent by the client (ERP ADR-0089, amended). |
| 10 | `operation` fires always, not only in collaborative mode. |
| 11 | Server compaction uses the package's headless `applyOperations`. |
| 12 | Server timezone via injected `now`. |
| 13 | `displayValue` stays canonical; localisation happens at render (`_shownText`). |
| 14 | `calcLocale` is workbook data, never the viewer's locale. Phases A (casing) and B (coercion, TEXT, criteria, DATEVALUE) both in this release. |
| 15 | tr array separators `\` (columns) and `;` (rows), as locale data, confirmed on Turkish Excel before release. |
| 16 | TRUE/FALSE and error codes stay English, like function names. |
| 17 | Typed `1.5` in tr is text (stored `="1.5"`); only full `D.M.YYYY`/`D.M.YY` is a date. |
| 18 | `raw-input` in tr still canonicalises formulas and plain numbers; it only turns off format inference. |
| 19 | CSV stays canonical; a localised option later on request. |
| 20 | Unicode defined names (`\p{L}` in `IDENT_RE` `parser.ts:96` and `isValidName`), folded with `foldCase`, in this release — or Turkish users cannot name `KDV_Oranı`. |
| 21 | Both string tables ship in the main entry; a `./locales/*` subpath later if size matters. |

## Risks

- The per-sheet refactor (W2.2) is the largest change and touches the code most bound to the shown
  sheet. If structure/sort undo under concurrency slips, fall back to "undo blocked after a remote
  change to that sheet".
- Two implementations of replay (component, headless applier) can drift; the oracle test guards it.
- Display drift between browser and server once the locale lands; the single display path and the
  parity test guard it.
- Compute-based denial of service on the server; only a Worker with a timeout bounds it.
- Custom functions must be registered identically on client and server.
