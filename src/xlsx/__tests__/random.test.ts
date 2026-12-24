/** Random workbooks: reading what was written gives the same workbook. */
import fc from 'fast-check';
import { describe, expect, it } from 'vitest';
import { type Workbook, parseWorkbook } from '../../engine/workbook.js';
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
const literal = text.map((t) => (/^[=\s]*$|^[=+@-]|^\s*[\d.]/.test(t) || /^(true|false)$/i.test(t.trim()) || t.startsWith('#') ? `t${t.replace(/^=/, '')}` : t));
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

const withIds = <T extends object>(items: T[], prefix: string) => items.map((item, i) => ({ id: `${prefix}-${i}`, ...item }));
const list = <T extends object>(arb: fc.Arbitrary<T>, prefix: string) => fc.array(arb, { maxLength: 3 }).map((items) => (items.length > 0 ? withIds(items, prefix) : undefined));

const sheet = (id: string, name: string) =>
  fc
    .record({
      cells: fc.array(fc.tuple(at(), cell), { maxLength: 30 }),
      frozenRows: maybe(fc.integer({ min: 1, max: 5 })), frozenCols: maybe(fc.integer({ min: 1, max: 4 })),
      widths: fc.array(fc.tuple(fc.nat(COLS - 1), fc.integer({ min: 1, max: 400 }).filter((w) => w !== 100)), { maxLength: 4 }),
      conditionalFormats: list(rule, 'rule'), charts: list(chart, 'chart'), sparklines: list(sparkline, 'spark'),
      protection: maybe(fc.constantFrom({}, { allowFilter: true })),
    })
    .map(({ cells, widths, ...rest }) =>
      defined({
        id, name, rows: 30, cols: 15, ...rest,
        cells: Object.fromEntries(cells.map(([{ row, col }, c]) => [`${row}:${col}`, c])),
        colWidths: widths.length > 0 ? Object.fromEntries(widths.map(([col, w]) => [String(col), w])) : undefined,
      })
    );

const workbook = fc
  .record({ first: sheet('one', 'Sheet1'), second: sheet('two', 'Sheet 2'), structure: on, calcLocale: maybe(fc.constant('tr-TR')) })
  .map(({ first, second, structure, calcLocale }) => parseWorkbook(defined({ format: 'y11n-workbook', version: 2, sheets: [first, second], protection: structure ? { structure: true } : undefined, calcLocale })));

/** Only we write numbers as `1.23e+3`; a file says `1.23E+03`. */
const generic = (cells: Workbook['sheets'][0]['cells']) =>
  Object.fromEntries(
    Object.entries(cells).map(([key, c]) => {
      const { type, decimals = 2 } = c.format?.numberFormat ?? {};
      return [key, type === 'scientific' ? { ...c, format: { ...c.format, numberFormat: { type: 'custom', code: `0${decimals > 0 ? '.' : ''}${'0'.repeat(decimals)}E+00` } } } : c];
    })
  );

const run = { numRuns: Number(process_env('FC_RUNS')) || NUM_RUNS, ...(process_env('FC_SEED') ? { seed: Number(process_env('FC_SEED')) } : {}) };
function process_env(name: string): string | undefined {
  return (globalThis as { process?: { env: Record<string, string | undefined> } }).process?.env[name];
}

describe('random workbooks', () => {
  it('are the same after writing and reading', async () => {
    await fc.assert(
      fc.asyncProperty(workbook, async (book) => {
        const { bytes } = await writeXlsx(book);
        const { workbook: read } = await readXlsx(bytes);
        expect(read).toEqual(book);
      }),
      run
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
          expect(s.colWidths).toEqual(book.sheets[i].colWidths);
        });
      }),
      run
    );
  }, 120_000);
});
