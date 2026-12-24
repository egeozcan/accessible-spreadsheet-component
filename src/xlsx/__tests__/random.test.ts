/** Random workbooks: reading what was written gives the same workbook. */
import fc from 'fast-check';
import { describe, expect, it } from 'vitest';
import { type Workbook, type WorkbookSheet, parseWorkbook } from '../../engine/workbook.js';
import { formatStruct } from '../../engine/parser.js';
import { sheetFilters } from '../../engine/sheet-filters.js';
import { commentThreads } from '../../comments/comment.js';
import { effectiveMerges } from '../../merges/merge.js';
import type { ChartAnchor } from '../../types.js';
import { hasLine } from '../../utils/line-ranges.js';
import { columnNames } from '../../tables/columns.js';
import { formulaAt, ruleAt } from '../../validation/rule.js';
import { readXlsx, writeXlsx } from '../../xlsx.js';
import { withoutMemo } from './files.js';

const NUM_RUNS = 120;
const hex = fc.integer({ min: 0, max: 0xffffff }).map((n) => `#${n.toString(16).padStart(6, '0')}`);
const maybe = <T>(arb: fc.Arbitrary<T>) => fc.option(arb, { nil: undefined, freq: 3 });
const defined = <T extends object>(value: T): T => Object.fromEntries(Object.entries(value).filter(([, v]) => v !== undefined)) as T;

const numberFormat = fc.oneof(
  fc.record({ type: fc.constant('number'), decimals: maybe(fc.constantFrom(0, 1, 3, 7)), thousandsSep: maybe(fc.constant(false)) }),
  fc.record({ type: fc.constant('currency'), decimals: maybe(fc.constantFrom(0, 1, 3)), currencySymbol: maybe(fc.constantFrom('€', '£', 'CHF', '₺')) }),
  fc.record({ type: fc.constantFrom('percent', 'scientific'), decimals: maybe(fc.constantFrom(0, 1, 4)) }),
  fc.record({ type: fc.constant('custom'), code: fc.constantFrom('#,##0.00;[Red]-#,##0.00', '# ?/?', '[h]:mm:ss', '@', '0.0 "kg"', '[>=1000]0,"k";0', 'd mmm yyyy', '[$-41F]d mmmm yyyy', '##0.0E+0') }),
  fc.record({ type: fc.constant('date'), datePattern: fc.constantFrom('YYYY-MM-DD', 'DD/MM/YYYY', 'M/D/YY', 'HH:mm', 'YYYY-MM-DD HH:mm:ss') })
).map(defined);

const edge = fc.record({ style: fc.constantFrom('hair', 'dotted', 'dashed', 'thin', 'medium', 'double', 'thick'), color: maybe(hex) }).map(defined);
const borders = fc.record({ top: maybe(edge), right: maybe(edge), bottom: maybe(edge), left: maybe(edge) }).map(defined).filter((b) => Object.keys(b).length > 0);

const on = maybe(fc.constant(true));
const format = fc
  .record({
    bold: on, italic: on, underline: on, strikethrough: on, wrap: on,
    textColor: maybe(hex), backgroundColor: maybe(hex),
    textAlign: maybe(fc.constantFrom('left', 'center', 'right')), verticalAlign: maybe(fc.constantFrom('top', 'middle', 'bottom')),
    fontSize: maybe(fc.constantFrom(8, 12, 13.33, 20, 96)), numberFormat: maybe(numberFormat),
    fontFamily: maybe(fc.constantFrom('Arial', '"Times New Roman", serif', 'Consolas, monospace', '"游ゴシック"')), indent: maybe(fc.integer({ min: 1, max: 15 })), borders: maybe(borders),
  })
  .map(defined);

const text = fc.oneof(fc.string({ maxLength: 12 }), fc.string({ unit: 'binary', maxLength: 6 }), fc.constantFrom(' a ', 'a\nb', '\ttab', '_x000D_', '<&>"\'', '​', '😀', '+1', '@x', '#N/A!'));
/** Text as cells store it: nothing that reads as something else, and no formula by accident */
const literal = text.map((t) => (/^[=\s]*$|^[=+@-]|^\s*[-+]?[\d.]/.test(t) || /^(true|false)$/i.test(t.trim()) || t.startsWith('#') ? `t${t.replace(/^=/, '')}` : t));
const number = fc.oneof(fc.integer(), fc.double({ noNaN: true, noDefaultInfinity: true })).map((n) => String(Object.is(n, -0) ? 0 : n));
const formula = fc.constantFrom(
  '=1+2', '=SUM(A1:B5)', '=A1&"x"', '=$B$2*2', "='Sheet 2'!A1", '=IF(A1>1,"a","b")', '=SEQUENCE(2)', '=1/0', '=-A1^2', '=A1:A3', '=COUNTA(A:A)', '=LET(a,1,a+1)', '=IFERROR(A1,"")', '=A1%', '={1;2}', '="0012"', '=NOPE(1)'
);

const cell = fc
  .record({ rawValue: fc.oneof({ weight: 4, arbitrary: literal }, { weight: 3, arbitrary: number }, { weight: 2, arbitrary: formula }, fc.constantFrom('TRUE', 'FALSE', '#N/A', '#REF!', '')), format: maybe(format), unlocked: on })
  .map(({ rawValue, format: f, unlocked }) => defined({ rawValue, format: f && Object.keys(f).length > 0 ? f : undefined, unlocked }))
  .filter((c) => c.rawValue !== '' || 'format' in c || 'unlocked' in c);

const ROWS = 12;
const COLS = 8;
const at = (rows = ROWS, cols = COLS) => fc.record({ row: fc.nat(rows - 1), col: fc.nat(cols - 1) });
const range = fc.tuple(at(), at()).map(([a, b]) => ({
  start: { row: Math.min(a.row, b.row), col: Math.min(a.col, b.col) },
  end: { row: Math.max(a.row, b.row), col: Math.max(a.col, b.col) },
}));

const threshold = fc.oneof(
  fc.constantFrom({ type: 'min' }, { type: 'max' }),
  fc.record({ type: fc.constant('number'), value: fc.integer({ min: -50, max: 50 }) }),
  fc.record({ type: fc.constantFrom('percent', 'percentile'), value: fc.nat(100) })
);
const stop = fc.tuple(threshold, hex).map(([t, color]) => ({ ...t, color }));
const operand = fc.oneof(fc.integer(), fc.constantFrom('text', 'say "hi"', '=$A$1', '=B2+1', "='Sheet 2'!$A$1"));
const condition = fc.oneof(
  fc.record({ type: fc.constant('cellValue'), operator: fc.constantFrom('greaterThan', 'greaterThanOrEqual', 'lessThan', 'lessThanOrEqual', 'equal', 'notEqual'), value: operand }),
  fc.record({ type: fc.constant('cellValue'), operator: fc.constantFrom('between', 'notBetween'), value: operand, value2: operand }),
  fc.record({ type: fc.constant('text'), operator: fc.constantFrom('contains', 'notContains', 'beginsWith', 'endsWith'), text: fc.constantFrom('a', 'x"y', '50*', '?') }),
  fc.record({ type: fc.constant('date'), period: fc.constantFrom('yesterday', 'today', 'tomorrow', 'last7Days', 'lastWeek', 'thisWeek', 'nextWeek', 'lastMonth', 'thisMonth', 'nextMonth') }),
  fc.record({ type: fc.constantFrom('blanks', 'notBlanks', 'errors', 'notErrors', 'duplicates', 'unique') }),
  fc.record({ type: fc.constantFrom('top', 'bottom'), rank: fc.integer({ min: 1, max: 100 }), percent: on }).map(defined),
  fc.record({ type: fc.constantFrom('aboveAverage', 'belowAverage'), orEqual: on }).map(defined),
  fc.record({ type: fc.constant('formula'), formula: fc.constantFrom('=A1>1', "=$B2='Sheet 2'!A1", '=ISTEXT(A1)', '=AND(A1<>"",B1="")') }),
  fc.record({ type: fc.constant('colorScale'), min: stop, mid: maybe(stop), max: stop }).map(defined),
  fc.record({ type: fc.constant('dataBar'), color: maybe(hex), negativeColor: maybe(hex), min: maybe(threshold), max: maybe(threshold), showValue: maybe(fc.constant(false)) }).map(defined),
  fc.record({ type: fc.constant('iconSet'), icons: fc.constantFrom('arrows3', 'arrows5', 'shapes3', 'symbols3', 'bars5'), reverse: on, showValue: maybe(fc.constant(false)) }).map(defined)
);
const DRAWN = new Set(['colorScale', 'dataBar', 'iconSet']);
const rule = fc
  .record({ range, condition, stopIfTrue: on, format: fc.record({ bold: on, italic: on, underline: on, strikethrough: on, textColor: maybe(hex), backgroundColor: maybe(hex) }).map(defined) })
  .map(({ format: f, ...rest }) => defined({ ...rest, format: DRAWN.has(rest.condition.type as string) || Object.keys(f).length === 0 ? undefined : f }));

const anchor = fc.record({ row: fc.nat(ROWS - 1), col: fc.nat(COLS - 1), dx: fc.nat(20), dy: fc.nat(20), width: fc.integer({ min: 120, max: 900 }), height: fc.integer({ min: 120, max: 900 }) });
const chart = fc
  .record({
    type: fc.constantFrom('column', 'bar', 'line', 'area', 'pie', 'doughnut', 'scatter', 'combo'),
    stacking: maybe(fc.constantFrom('stacked', 'percent')),
    source: fc.constantFrom('=$A$1:$C$6', "='Sheet 2'!$A$1:$D$4", '=SEQUENCE(3,2)', '=NOPE'),
    seriesIn: fc.constantFrom('auto', 'columns', 'rows'), headers: fc.oneof(fc.constant('auto'), fc.record({ row: fc.boolean(), col: fc.boolean() })),
    title: maybe(fc.constantFrom('Title', 'a < b & c')), alt: maybe(fc.constant('In words')), legend: fc.constantFrom('auto', 'none', 'top', 'right', 'bottom'), dataLabels: fc.boolean(), anchor,
  })
  .map(defined);
const sparkline = fc
  .record({ range, source: fc.constantFrom('=A1:C1', '=$A$1:$A$5', "='Sheet 2'!A1:B1"), type: fc.constantFrom('line', 'column', 'winLoss'), markers: fc.boolean(), axis: fc.constantFrom('own', 'group'), color: maybe(hex) })
  .map(defined);

/** Texts of messages, comments and names: never blank */
const words = text.filter((t) => t.trim() !== '');
const some = <T>(arb: fc.Arbitrary<T>, maxLength: number) => fc.array(arb, { maxLength }).map((items) => (items.length > 0 ? items : undefined));
const lines = some(fc.tuple(fc.nat(COLS - 1), fc.nat(2)).map(([from, more]) => [from, Math.min(COLS - 1, from + more)] as const), 3);
const sizes = (count: number, usual: number) =>
  some(fc.tuple(fc.nat(count - 1), fc.integer({ min: 1, max: 400 }).filter((size) => size !== usual)), 4).map((list) => list && Object.fromEntries(list.map(([i, size]) => [String(i), size])));
const merge = range.filter(({ start, end }) => start.row !== end.row || start.col !== end.col).map((r) => ({ range: r }));

const message = fc.record({ title: maybe(fc.string({ minLength: 1, maxLength: 32 }).filter((t) => t.trim() !== '')), text: maybe(words) }).map(defined);
const limit = fc.constantFrom('=1', '=2.5', '=A1', '=$A1+B$1', '=$C$3', "='Sheet 2'!B2", '=LEN(A1)');
const validation = fc
  .record({
    ranges: fc.array(range, { minLength: 1, maxLength: 3 }),
    rule: fc.oneof(
      fc.record({ type: fc.constantFrom('whole', 'decimal', 'date', 'time', 'textLength'), operator: fc.constantFrom('equal', 'notEqual', 'greaterThan', 'lessThan', 'greaterThanOrEqual', 'lessThanOrEqual'), formula1: limit }),
      fc.record({ type: fc.constantFrom('whole', 'decimal', 'date'), operator: maybe(fc.constant('notBetween')), formula1: limit, formula2: limit }).map(defined),
      fc.record({ type: fc.constant('list'), formula1: fc.constantFrom('=$A$1:$A$9', "='Sheet 2'!A1:A5", '=INDIRECT(A1)'), dropdown: maybe(fc.constant(false)) }).map(defined),
      fc.record({ type: fc.constant('list'), values: fc.array(words.map((t) => t.trim()).filter((t) => t !== ''), { minLength: 1, maxLength: 5 }) }),
      fc.record({ type: fc.constant('custom'), formula1: fc.constantFrom('=A1>1', '=AND(B2<>"",$A1=1)', "=A1='Sheet 2'!A1") }),
      fc.record({ type: fc.constant('any'), prompt: fc.constant({ text: 'Hint' }) })
    ),
    ignoreBlank: maybe(fc.constant(false)),
    prompt: maybe(message.filter((m) => m.text !== undefined)),
    error: maybe(fc.record({ style: fc.constantFrom('stop', 'warning', 'information'), message }).map(({ style, message: m }) => ({ style, ...m }))),
  })
  .map(({ ranges, rule: r, ignoreBlank, prompt, error }) => (r.type === 'any' ? { ranges, ...r } : defined({ ranges, ...r, ignoreBlank, prompt, error })));

const time = fc.integer({ min: 0, max: 4_000_000_000 }).map((s) => new Date(s * 1000).toISOString().replace('.000Z', 'Z'));
const thread = fc.record({
  cell: at(),
  resolved: on,
  comments: fc.array(fc.record({ author: fc.record({ id: maybe(words), name: words }).map(defined), text: words, at: time, edited: maybe(time) }).map(defined), { minLength: 1, maxLength: 3 }),
});
const comments = some(thread, 3).map((threads) =>
  threads?.flatMap(({ cell: c, resolved, comments: list }, t) => list.map((one, i) => defined({ id: `t${t}-${i}`, cell: c, ...one, parent: i > 0 ? `t${t}-0` : undefined, resolved: i === 0 ? resolved : undefined })))
);
const scenario = fc
  .record({ name: words, comment: maybe(words), cells: fc.uniqueArray(fc.record({ cell: at(), value: fc.oneof(text, fc.constantFrom('5', '=1+1', 'TRUE')) }), { minLength: 1, maxLength: 4, selector: ({ cell: { row, col } }) => `${row}:${col}` }) })
  .map(defined);

/** A table below the other cells, its filter and slicers on it. */
const TABLE_ROW = 14;
const tabular = fc
  .record({
    header: fc.array(fc.oneof(literal.filter((t) => t.trim() !== ''), fc.constantFrom('A', 'a', "it's [odd]#")), { minLength: 1, maxLength: 4 }),
    filter: maybe(fc.array(fc.subarray(['Red', 'Blue', ''], { minLength: 1 }), { maxLength: 4 })),
    slicers: fc.array(fc.record({ col: fc.nat(3), title: maybe(words), columns: fc.integer({ min: 1, max: 20 }), sort: fc.constantFrom('ascending', 'descending'), anchor }), { maxLength: 2 }),
  });

const withIds = <T extends object>(items: T[], prefix: string) => items.map((item, i) => ({ id: `${prefix}-${i}`, ...item }));
const list = <T extends object>(arb: fc.Arbitrary<T>, prefix: string) => fc.array(arb, { maxLength: 3 }).map((items) => (items.length > 0 ? withIds(items, prefix) : undefined));

const sheet = (id: string, name: string) =>
  fc
    .record({
      cells: fc.array(fc.tuple(at(), cell), { maxLength: 30 }),
      frozenRows: maybe(fc.integer({ min: 1, max: 5 })), frozenCols: maybe(fc.integer({ min: 1, max: 4 })),
      widths: fc.array(fc.tuple(fc.nat(COLS - 1), fc.integer({ min: 1, max: 400 }).filter((w) => w !== 100)), { maxLength: 4 }),
      conditionalFormats: list(rule, 'rule'), charts: list(chart, 'chart'), sparklines: list(sparkline, 'spark'),
      protection: maybe(fc.constantFrom({}, { allowFilter: true }, { allowComments: true })),
      rowHeights: sizes(ROWS, 32), defaultRowHeight: maybe(fc.integer({ min: 1, max: 300 })), defaultColWidth: maybe(fc.integer({ min: 1, max: 300 }).filter((w) => w !== 100)), hiddenRows: lines, hiddenCols: lines,
      merges: list(merge, 'merge'), validations: list(validation, 'validation'), comments, scenarios: list(scenario, 'scenario'), tabular,
    })
    .map(({ cells, widths, tabular: { header, filter, slicers }, ...rest }) => {
      const table = `table-${id}`;
      const stored: Record<string, object> = Object.fromEntries(cells.map(([{ row, col }, c]) => [`${row}:${col}`, c]));
      const names = columnNames(header.map((title) => ({ rawValue: title.startsWith('=') || /^\W*$/.test(title) ? 'Header' : title })));
      names.forEach((title, col) => (stored[`${TABLE_ROW}:${col}`] = { rawValue: title }));
      return defined({
        id, name, rows: 30, cols: 15, ...rest, cells: stored,
        tables: [{ id: table, name: `Table_${id}`, range: { start: { row: TABLE_ROW, col: 0 }, end: { row: TABLE_ROW + 4, col: header.length - 1 } }, totalsRow: false, style: { name: 'blue', bandedRows: true, bandedColumns: false, firstColumn: false, lastColumn: false } }],
        tableFilters: filter && [{ table, columns: filter.slice(0, header.length).map((values, col) => ({ col, values })) }],
        slicers: slicers.length > 0 ? withIds(slicers.map(({ col, ...slicer }) => {
          const field = names[Math.min(col, names.length - 1)];
          return defined({ source: { table }, field: `=Table_${id}${formatStruct({ items: [], from: field, to: field })}`, ...slicer });
        }), 'slicer') : undefined,
        colWidths: widths.length > 0 ? Object.fromEntries(widths.map(([col, w]) => [String(col), w])) : undefined,
      });
    });

const workbook = fc
  .record({ first: sheet('one', 'Sheet1'), second: sheet('two', 'Sheet 2'), structure: on, calcLocale: maybe(fc.constant('tr-TR')) })
  .map(({ first, second, structure, calcLocale }) => parseWorkbook(defined({ format: 'y11n-workbook', version: 3, sheets: [first, second], protection: structure ? { structure: true } : undefined, calcLocale })));

/** Only we write numbers as `1.23e+3`; a file says `1.23E+03`. */
const generic = (cells: Workbook['sheets'][0]['cells']) =>
  Object.fromEntries(
    Object.entries(cells).map(([key, c]) => {
      const { type, decimals = 2 } = c.format?.numberFormat ?? {};
      return [key, type === 'scientific' ? { ...c, format: { ...c.format, numberFormat: { type: 'custom', code: `0${decimals > 0 ? '.' : ''}${'0'.repeat(decimals)}E+00` } } } : c];
    })
  );

/** What a sheet says at each of its cells and lines, however it is stored. */
function meaning(sheet: WorkbookSheet) {
  const places = Array.from({ length: ROWS * COLS }, (_, i) => ({ row: Math.floor(i / COLS), col: i % COLS }));
  return {
    sizes: [sheet.colWidths, sheet.rowHeights, sheet.defaultColWidth, sheet.defaultRowHeight, sheet.hiddenCols],
    merges: effectiveMerges(sheet.merges ?? []).map((m) => m.range),
    validations: places.map((cell) => {
      const rule = ruleAt(sheet.validations ?? [], cell);
      if (!rule) return null;
      const { id: _, ranges, formula1, formula2, error, ...rest } = rule;
      const at = (formula: string | undefined) => formula && formulaAt({ ...rule, ranges }, formula, cell);
      const formulas = [at(formula1), at(formula2)].map((f) => f?.replace(`'${sheet.name}'!`, ''));
      return { ...rest, error: error ?? { style: 'stop' }, formulas: formulas.some((f) => f?.includes('#REF!')) ? '#REF!' : formulas };
    }),
  };
}

/** Where something lies, from the corner of the sheet: a cell too small for its offset is passed over. */
function place(sheet: WorkbookSheet, { row, col, dx, dy, width, height }: ChartAnchor) {
  let [x, y] = [dx, dy];
  for (let c = 0; c < col; c++) if (!hasLine(sheet.hiddenCols ?? [], c)) x += sheet.colWidths?.[c] ?? sheet.defaultColWidth ?? 100;
  for (let r = 0; r < row; r++) if (!hasLine(sheet.hiddenRows ?? [], r)) y += sheet.rowHeights?.[r] ?? sheet.defaultRowHeight ?? 32;
  // Hidden rows of a filter may be among those by hand
  return { x, y: sheetFilters(sheet).some((f) => f.columns.length > 0) ? 0 : y, width, height };
}

const run = { numRuns: Number(process_env('FC_RUNS')) || NUM_RUNS, ...(process_env('FC_SEED') ? { seed: Number(process_env('FC_SEED')) } : {}) };
function process_env(name: string): string | undefined {
  return (globalThis as { process?: { env: Record<string, string | undefined> } }).process?.env[name];
}

describe('random workbooks', () => {
  it('are the same after writing and reading', async () => {
    await fc.assert(
      fc.asyncProperty(workbook, async (book) => {
        const { bytes } = await writeXlsx(book, { keepDetails: true });
        const { workbook: read } = await readXlsx(bytes);
        expect(read).toEqual(book);
      }),
      run
    );
  }, 120_000);

  it('are what every program reads and their ids, unless the host wants more', async () => {
    await fc.assert(
      fc.asyncProperty(workbook, async (book) => {
        const { bytes, report } = await writeXlsx(book);
        const { workbook: read, report: said } = await readXlsx(bytes);
        const { workbook: plain, report: plainSaid } = await readXlsx(await withoutMemo(bytes));
        expect(read.calcLocale).toBe(book.calcLocale);
        expect(said).toEqual(plainSaid);
        read.sheets.forEach((s, i) => {
          const wanted = book.sheets[i];
          const other = plain.sheets[i];
          // All but the lists below, whose ids differ
          const size = (of: WorkbookSheet) => [of.rows, of.cols, of.cells, of.hiddenRows, of.hiddenCols, of.colWidths, of.rowHeights, of.protection, of.frozenRows, of.frozenCols, of.filter, of.tableFilters?.map((f) => f.columns)];
          expect([s.id, ...size(s)]).toEqual([wanted.id, ...size(other)]);
          expect(meaning(s)).toEqual(meaning(wanted));
          for (const key of ['tables', 'charts', 'sparklines', 'conditionalFormats', 'merges', 'validations', 'slicers', 'scenarios'] as const) {
            // Where something lies goes by the size of the sheet; lists are in the order of the ids
            const without = (list: ReadonlyArray<object> = []) => list.map((o) => JSON.stringify({ ...o, id: 0, ...(key === 'slicers' || key === 'charts' ? { anchor: 0 } : {}) }).replace(/"table[-\w]*"/g, '"table"')).sort();
            expect(without(s[key])).toEqual(without(other[key]));
            // Where all of a list is in the file, it is known which is which: one rule may be left out and another become two
            if (s[key]?.length === wanted[key]?.length && !(key === 'validations' && report.some((e) => e.code === key))) expect(s[key]?.map((o) => o.id)).toEqual(wanted[key]?.map((o) => o.id));
          }
          expect(s.comments?.map((c) => c.id)).toEqual(wanted.comments?.map((c) => c.id));
          const saying = (of: WorkbookSheet['comments'] = []) => of.map(({ id: _, parent, ...c }) => JSON.stringify([c, parent !== undefined])).sort();
          expect(saying(s.comments)).toEqual(saying(other.comments));
        });
      }),
      { ...run, numRuns: Math.ceil(run.numRuns / 3) }
    );
  }, 120_000);

  it('have the same cells and rules for a program that knows only the file format', async () => {
    await fc.assert(
      fc.asyncProperty(workbook, async (book) => {
        const { workbook: read } = await readXlsx(await withoutMemo((await writeXlsx(book)).bytes));
        expect(read.sheets.map((s) => s.cells)).toEqual(book.sheets.map((s) => generic(s.cells)));
        read.sheets.forEach((s, i) => {
          const wanted = book.sheets[i].conditionalFormats?.map((r, n) => ({ ...r, id: `cf${n + 1}` }));
          // References of a rule to its own sheet come back without its name
          const plain = i === 1 ? JSON.parse(JSON.stringify(wanted ?? null).replace(/'Sheet 2'!/g, '')) ?? undefined : wanted;
          expect(s.conditionalFormats).toEqual(plain);
          expect(meaning(s)).toEqual(meaning(book.sheets[i]));
          expect(s.protection).toEqual(book.sheets[i].protection);
          const wantedNames = columnNames(Array.from({ length: 5 }, (_, col) => book.sheets[i].cells[`${TABLE_ROW}:${col}`]));
          expect(columnNames(Array.from({ length: 5 }, (_, col) => s.cells[`${TABLE_ROW}:${col}`]))).toEqual(wantedNames);
          const { tables: [table], slicers = [], comments: said = [], hiddenRows } = book.sheets[i] as Required<WorkbookSheet>;
          // A slicer wants a filter in the file, and shows all when there was none
          const filters = sheetFilters(book.sheets[i]).map((f) => f.columns);
          expect(sheetFilters(s).map((f) => f.columns)).toEqual(slicers.length > 0 && filters.length === 0 ? [[]] : filters);
          if (filters.length === 0) expect(s.hiddenRows).toEqual(hiddenRows);
          expect(s.slicers?.map(({ field, anchor: box, columns }) => [field, place(s, box), columns]) ?? []).toEqual(slicers.map(({ field, anchor: box, columns }) => [field.replace(table.name, s.tables![0].name), place(book.sheets[i], box), columns]));
          const texts = (of: WorkbookSheet['comments'] = []) => commentThreads(of).map((t) => [t.cell, [t.first, ...t.replies].map((c) => [c.text, c.author.name, Date.parse(c.at)])] as const);
          const threads = new Map<string, unknown[]>();
          for (const [cell, list] of texts(said)) threads.set(JSON.stringify(cell), [...(threads.get(JSON.stringify(cell)) ?? []), ...list]);
          // The first comment stays first; replies of several threads are in the order of time
          const inOrder = ([first, ...rest]: readonly unknown[]) => [first, rest.map((r) => JSON.stringify(r)).sort()];
          expect(texts(s.comments).map(([cell, list]) => [JSON.stringify(cell), inOrder(list)])).toEqual([...threads].map(([cell, list]) => [cell, inOrder(list)]));
          expect(s.scenarios?.map((one) => one.cells.map((c) => c.cell))).toEqual(book.sheets[i].scenarios?.map((one) => one.cells.map((c) => c.cell)));
        });
      }),
      run
    );
  }, 120_000);
});
