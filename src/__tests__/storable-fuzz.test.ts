// @vitest-environment jsdom
/**
 * Nothing the grid accepts may be refused later: random and extreme values
 * go through the setters, the dialogs, the editor and pastes, each taken or
 * refused with a RangeError or TypeError. The workbook that comes of it must
 * be one `parseWorkbook()` takes, and every transaction that was sent one
 * `parseOperations()` takes. `FC_SEED` and `FC_RUNS` as for the convergence
 * test: run it with other seeds and more runs after a change to what is stored.
 */
import fc from 'fast-check';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import type { LitElement } from 'lit';
import { parseOperations } from '../collab/operations.js';
import type { Transaction } from '../collab/operation-types.js';
import { parseWorkbook } from '../engine/workbook.js';
import type { SelectionRange } from '../types.js';
import type { Y11nSpreadsheet } from '../y11n-spreadsheet.js';
import { go, gridData, mount, press, range, type } from './object-helpers.js';

const env = (globalThis as { process?: { env: Record<string, string | undefined> } }).process?.env ?? {};
vi.setConfig({ testTimeout: env.FC_RUNS ? 900_000 : 120_000 });

const LONG = 'x'.repeat(40_000);
const LONG_FORMULA = `=${'1+'.repeat(4096)}1`;
// Within the limit, but not once a reference in it has a digit more
const FULL_FORMULA = `=${'A9+'.repeat(2730)}1`;

const text = fc.oneof(
  { weight: 3, arbitrary: fc.constantFrom('', '5', 'Amount', 'Region', '=A1*2', '=SUM(Sales[Amount])', "'5", '15%', '2026-01-05', 'Ann, Bob', '__proto__', 'a:b', '\u0000', '\ud800', '=', '=)', '{', '#REF!') },
  { weight: 2, arbitrary: fc.constantFrom(LONG, LONG_FORMULA, FULL_FORMULA, 'x'.repeat(300), `${'a,'.repeat(5000)}b`, `"${'"'.repeat(5000)}`, '"'.repeat(9000), '\n'.repeat(9000), 'İ'.repeat(200)) },
  { weight: 1, arbitrary: fc.string({ maxLength: 12, unit: 'binary' }) }
);
/** Mostly one that is fine, so that not every step is refused. */
const mostly = <T,>(good: fc.Arbitrary<T>, any: fc.Arbitrary<T>) => fc.oneof({ weight: 5, arbitrary: good }, { weight: 1, arbitrary: any });
const number = fc.constantFrom(0, 1, 2, 3, 5, -1, 0.5, 19, 20, 21, 99, 1000, 1e6, 1e9, NaN, Infinity, -0, 1_048_570);
const color = mostly(fc.constantFrom('red', '#fff', 'rgb(1,2,3)'), fc.constantFrom('#12', '#1234567890', 'var(--x)', 'oklch(0.5 0.1 20)', 'lab(50 20 20 / 0.5)', 'color-mix(in srgb, red, blue)', 'url(x)', '', 'color(display-p3 1 0 0)', ` red${' '.repeat(70)}`));
const count = mostly(fc.integer({ min: 1, max: 15 }), number);
const some = <T,>(arbitrary: fc.Arbitrary<T>) => fc.option(arbitrary, { nil: undefined, freq: 1 });
const small = fc.integer({ min: 0, max: 5 });
const cell = fc.record({ row: small, col: small });
const area = fc.oneof(
  { weight: 4, arbitrary: fc.tuple(small, small, small, small).map(([a, b, c, d]) => range(Math.min(a, c), Math.min(b, d), Math.max(a, c), Math.max(b, d))) },
  { weight: 1, arbitrary: fc.tuple(number, number, number, number).map(([a, b, c, d]) => range(a, b, c, d)) }
);
const edge = fc.record({ style: mostly(fc.constantFrom('thin', 'double'), fc.constantFrom('wavy', '')), color: some(color) }, { requiredKeys: ['style'] });
const code = mostly(fc.constantFrom('0.00', 'h:mm', '[Red]0;[Blue]-0', '#,##0.00 "x"', '[>5]0'), fc.constantFrom('[Nope', '"', '0'.repeat(300), ''));
const label = mostly(fc.constantFrom('$', 'YYYY', 'Total', 'x'), text);
const format = fc.record(
  {
    bold: some(mostly(fc.boolean(), fc.constant('yes' as never))),
    textColor: some(color),
    backgroundColor: some(color),
    textAlign: some(mostly(fc.constantFrom('left', 'center'), fc.constant('justify'))),
    verticalAlign: some(mostly(fc.constantFrom('top', 'middle'), fc.constant('baseline'))),
    fontSize: some(count),
    fontFamily: some(mostly(fc.constantFrom('Arial', '"A B", serif'), fc.constantFrom('a;b', 'x'.repeat(200), ''))),
    indent: some(count),
    borders: some(fc.record({ top: some(edge), left: some(edge) }, { requiredKeys: [] })),
    numberFormat: some(fc.record({ type: mostly(fc.constantFrom('number', 'currency', 'date', 'custom'), fc.constant('other')), decimals: some(count), currencySymbol: some(label), datePattern: some(label), code }, { requiredKeys: ['type', 'code'] })),
    extra: some(text),
  },
  { requiredKeys: [] }
);
const condition = fc.oneof(
  fc.record({ type: fc.constant('cellValue'), operator: fc.constantFrom('greaterThan', 'between', 'odd'), value: fc.oneof(number, text), value2: some(fc.oneof(number, text)) }),
  fc.record({ type: fc.constantFrom('text'), operator: fc.constantFrom('contains', 'beginsWith'), text }),
  fc.record({ type: fc.constant('formula'), formula: text }),
  fc.record({ type: fc.constantFrom('duplicates', 'unique') }),
  fc.record({ type: fc.constant('dataBar'), color: some(color), negativeColor: some(color) }),
  fc.record({ type: fc.constant('colorScale'), min: fc.record({ type: fc.constantFrom('min', 'number'), value: some(number), color }), max: fc.record({ type: fc.constant('max'), color }) }),
  fc.record({ type: fc.constantFrom('top', 'bottom'), rank: count, count, percent: some(fc.boolean()) })
);
const cells = fc.array(fc.tuple(mostly(fc.constantFrom('0:0', '1:1', '2:2', '30:0', '0:30'), fc.constantFrom('A1', '-1:0', '2000000:0', '__proto__')), label, some(format)), { maxLength: 3 }).map((list) =>
  gridData(Object.fromEntries(list.map(([key, rawValue, f]) => [key, { rawValue, ...(f ? { format: f as never } : {}) }])))
);
const meta = mostly<Record<string, unknown> | null>(fc.constantFrom({}, { a: 1 }), fc.constantFrom({ a: LONG + LONG }, [] as never, null, { f: () => 1 } as never, { big: BigInt(1) } as never));
const id = some(mostly(fc.constantFrom('a', 'ok-1'), fc.constantFrom('a b', '', 'x'.repeat(65), 'x'.repeat(200))));

type Grid = Y11nSpreadsheet;
/** One step; what it does with values of these kinds is decided by the grid. */
interface Step { name: string; value: unknown; run(el: Grid): unknown }
const step = <T,>(name: string, given: fc.Arbitrary<T>, run: (el: Grid, value: T) => unknown): [string, fc.Arbitrary<Step>] => [
  name,
  given.map((value) => ({ name, value, run: (el) => run(el, value) })),
];

const API = [
  step('setData', cells, (el, data) => el.setData(data)),
  step('data', cells, (el, data) => void (el.data = data)),
  step('setSheetData', cells, (el, data) => el.setSheetData('Two', data)),
  step('setSheetsData', cells, (el, data) => el.setSheetsData({ Sheet1: data, Two: data })),
  step('fromCSV', fc.record({ text, literal: fc.boolean() }), (el, { text: csv, literal }) => el.fromCSV(csv, { literal })),
  step('addSheet', fc.record({ name: some(text), id, rows: some(mostly(fc.constant(50), number)), cols: some(mostly(fc.constant(50), number)), index: some(number), data: some(cells), meta: some(meta), local: some(fc.boolean()) }, { requiredKeys: [] }), (el, { name, ...options }) => el.addSheet(name, options as never)),
  step('renameSheet', text, (el, name) => el.renameSheet('Two', name)),
  step('setSheetMeta', meta, (el, value) => el.setSheetMeta('Sheet1', value)),
  step('setSheetLocal', fc.boolean(), (el, local) => el.setSheetLocal('Two', local)),
  step('replaceSheetData', cells, (el, data) => (el.setSheetLocal('Two', true), el.replaceSheetData(el.getSheetId('Two'), data))),
  step('size', fc.record({ rows: number, cols: number }), (el, { rows, cols }) => void Object.assign(el, { rows, cols })),
  step('frozen', fc.record({ rows: number, cols: number }), (el, { rows, cols }) => void Object.assign(el, { frozenRows: rows, frozenCols: cols })),
  step('freezePanes', fc.record({ rows: number, cols: number }), (el, { rows, cols }) => el.freezePanes(rows, cols)),
  step('calcLocale', fc.constantFrom('tr-TR', 'not a tag', '', 'x'.repeat(60)), (el, tag) => void (el.calcLocale = tag)),
  step('insertRows', fc.tuple(number, number), (el, [index, count]) => el.insertRows(index, count)),
  step('insertColumns', fc.tuple(number, number), (el, [index, count]) => el.insertColumns(index, count)),
  step('deleteRows', fc.tuple(number, number), (el, [index, count]) => el.deleteRows(index, count)),
  step('deleteColumns', fc.tuple(small, small), (el, [index, count]) => el.deleteColumns(index, count)),
  step('sort', fc.tuple(area, small), (el, [on, col]) => el.sort(on, { col, direction: 'descending' })),
  step('setCellFormat', fc.tuple(mostly(fc.constantFrom('0:0', '9:3'), fc.constantFrom('900:0', 'x')), format), (el, [key, f]) => el.setCellFormat(key, f as never)),
  step('setRangeFormat', fc.tuple(area, format), (el, [on, f]) => el.setRangeFormat(on, f as never)),
  step('formatSelection', format, (el, f) => el.formatSelection(f as never)),
  step('setSelectionBorders', edge, (el, line) => el.setSelectionBorders('all', line as never)),
  step('changeDecimals', number, (el, by) => el.changeDecimals(by)),
  step('addConditionalFormat', fc.record({ id, range: area, condition, format: some(format), label: some(text) }), (el, rule) => el.addConditionalFormat(rule as never)),
  step('setConditionalFormats', fc.array(fc.record({ id, range: area, condition, format: some(format) }), { maxLength: 3 }), (el, rules) => el.setConditionalFormats(rules as never)),
  step('setColumnWidths', fc.tuple(number, number), (el, [col, width]) => el.setColumnWidths({ [col]: width })),
  step('setRowHeights', fc.tuple(number, number), (el, [row, height]) => el.setRowHeights({ [row]: height })),
  step('setDefaultSizes', fc.record({ rowHeight: some(number), colWidth: some(number) }, { requiredKeys: [] }), (el, sizes) => el.setDefaultSizes(sizes)),
  step('hide', fc.tuple(number, number), (el, [index, count]) => (el.hideRows(index, count), el.hideColumns(index, count))),
  step('setFilter', fc.tuple(area, small, fc.array(text, { maxLength: 2 })), (el, [on, col, values]) => el.setFilter(on, [{ col, values }])),
  step('setColumnFilter', fc.tuple(small, fc.array(text, { maxLength: 2 })), (el, [col, values]) => el.setColumnFilter(col, values)),
  step('setSheetProtection', fc.constantFrom({}, { allowFilter: true }, { allowComments: 1 as never, more: 'x' }, null), (el, protection) => el.setSheetProtection('Sheet1', protection)),
  step('defineName', fc.tuple(mostly(fc.constant('rate'), text), text), (el, [name, refersTo]) => el.defineName(name, refersTo)),
  step('setNames', fc.array(fc.record({ name: fc.constantFrom('a', 'A', 'rate', 'Sales', 'n'.repeat(300)), refersTo: text, sheet: some(fc.constantFrom('Two', 'Gone')) }), { maxLength: 3 }), (el, names) => el.setNames(names as never)),
  step('addTable', fc.tuple(area, some(fc.oneof(text, fc.constantFrom('Sales', 'Costs')))), (el, [on, name]) => el.addTable(on, { name })),
  step('updateTable', fc.record({ name: some(label), range: some(area), totalsRow: some(fc.boolean()) }, { requiredKeys: [] }), (el, changes) => el.getTables()[0] && el.updateTable(el.getTables()[0].id, changes)),
  step('addChart', fc.record({ source: mostly(fc.constantFrom('A1:B3', 'Sales'), text), title: some(label), cell: some(cell), width: some(mostly(fc.constant(300), number)), height: some(mostly(fc.constant(300), number)), description: some(label), type: some(mostly(fc.constantFrom('line', 'pie'), fc.constant('cloud'))) }, { requiredKeys: ['source'] }), (el, chart) => el.addChart(chart as never)),
  step('addSparklines', fc.record({ range: area, source: mostly(fc.constantFrom('A2:B2', 'A1:A3'), text), color: some(color), type: some(fc.constantFrom('line', 'column', 'x')) }, { requiredKeys: ['range', 'source'] }), (el, line) => el.addSparklines(line as never)),
  step('addSlicer', fc.record({ table: fc.constant('Sales'), field: mostly(fc.constant('Region'), fc.constant('Gone')), title: some(label), cell: some(cell), width: some(mostly(fc.constant(200), number)), columns: some(count) }, { requiredKeys: ['table', 'field'] }), (el, slicer) => el.addSlicer(slicer as never)),
  step('mergeCells', area, (el, on) => el.mergeCells(on)),
  step('addComment', fc.tuple(cell, text, some(text)), (el, [at, said, name]) => el.addComment(at, said, name === undefined ? {} : { author: { id: name, name } })),
  step('replyToComment', text, (el, said) => el.getComments()[0] && el.replyToComment(el.getComments()[0].id, said)),
  step('addValidation', fc.record({ ranges: fc.array(area, { minLength: 1, maxLength: 2 }), type: mostly(fc.constantFrom('list', 'custom', 'whole', 'date'), fc.constant('other')), operator: some(mostly(fc.constant('equal'), fc.constant('x'))), formula1: mostly(fc.constantFrom('=1', '=A1>2'), text), formula2: some(mostly(fc.constant('=5'), text)), values: some(fc.array(label, { maxLength: 2 })), prompt: some(fc.record({ title: label, text: label })), error: some(fc.record({ style: mostly(fc.constantFrom('stop', 'warning'), fc.constant('loud')), title: label, text: label })) }, { requiredKeys: ['ranges', 'type'] }), (el, rule) => el.addValidation(rule as never)),
  step('addScenario', fc.record({ name: label, comment: some(label), cells: fc.array(fc.record({ cell: mostly(cell, fc.constant({ row: 99, col: 0 })), value: label }), { minLength: 1, maxLength: 2 }) }), (el, scenario) => el.addScenario(scenario as never)),
  step('showScenario', fc.constant(null), (el) => el.getScenarios()[0] && el.showScenario(el.getScenarios()[0].id)),
  step('insertDataTable', fc.tuple(area, some(cell), some(cell)), (el, [on, rowInput, colInput]) => el.insertDataTable(on, { row: rowInput, col: colInput })),
  step('insertPivotTable', fc.record({ source: fc.constantFrom('Sales', 'A1:B4', 'Gone'), label: some(label) }), (el, { source, label }) => el.insertPivotTable({ source, rows: [{ field: 'Region' }], values: [{ field: 'Amount', summary: 'sum', label }] } as never, { cell: { row: 5, col: 5 } })),
  step('convertToList', area, (el, on) => el.convertToList(on)),
  step('convertListToText', area, (el, on) => el.convertListToText(on)),
];
const USER = [
  step('type', fc.tuple(cell, text), (el, [{ row, col }, typed]) => typeIn(el, row, col, typed)),
  step('paste', fc.tuple(cell, text, text), async (el, [{ row, col }, a, b]) => {
    await go(el, row, col);
    await paste(el, `${a}\t${b}`, null);
  }),
  step('paste with formats', fc.tuple(cell, color, color, code, text), async (el, [{ row, col }, a, b, c, shown]) => {
    await go(el, row, col);
    const attribute = (value: string) => value.replace(/&/g, '&amp;').replace(/"/g, '&quot;').replace(/</g, '&lt;');
    await paste(el, 'x', `<table><tr><td data-value="${attribute(shown)}" style="color:${attribute(a)};background:${attribute(b)};border:1px solid ${attribute(b)};font-size:9999px;mso-number-format:'${attribute(c)}'">x</td><td data-format="${attribute(JSON.stringify({ textColor: a, fontSize: 9e9, indent: 77, numberFormat: { type: 'custom', code: c }, borders: { top: { style: 'thin', color: b } } }))}">y</td></tr></table>`);
  }),
  step('fill down', area, async (el, { start, end }) => {
    if (!(end.row < el.rows && end.col < el.cols && start.row >= 0 && start.col >= 0 && end.row < 50)) return;
    await go(el, start.row, start.col, end.row, end.col);
    await press(el, 'd', { ctrlKey: true, code: 'KeyD' });
  }),
  step('copy and paste', fc.tuple(cell, cell), async (el, [from, to]) => {
    await go(el, from.row, from.col, from.row + 1, from.col + 1);
    await el.copy();
    await go(el, to.row, to.col);
    await el.paste();
  }),
  step('undo', fc.constant(null), (el) => el.undo()),
];

/** What to type into the fields of a dialog, what to choose in its lists, and which box to check */
interface Edits {
  texts: Array<[number, string]>;
  choices: Array<[number, number]>;
  check: number;
}

/** Each with what is selected, how it is opened, and the button that shows its form. */
const DIALOGS: Array<[string, SelectionRange, (el: Grid) => unknown, string?]> = [
  ['y11n-format-dialog', range(1, 1, 2, 1), (el) => el.openFormatDialog('number')],
  ['y11n-size-dialog', range(1, 1, 2, 1), (el) => el.openSizeDialog('row')],
  ['y11n-table-dialog', range(6, 0, 8, 1), (el) => el.openTableDialog()],
  ['y11n-chart-dialog', range(1, 1, 2, 1), (el) => el.openChartDialog()],
  ['y11n-sparkline-dialog', range(1, 3, 2, 3), (el) => el.openSparklineDialog()],
  ['y11n-slicer-dialog', range(1, 1, 1, 1), (el) => el.openSlicerDialog()],
  ['y11n-pivot-dialog', range(1, 1, 1, 1), (el) => el.openPivotDialog()],
  ['y11n-validation-dialog', range(6, 0, 8, 1), (el) => el.openValidationDialog()],
  ['y11n-data-table-dialog', range(5, 3, 7, 5), (el) => el.openDataTableDialog()],
  ['y11n-scenario-dialog', range(3, 3, 3, 3), (el) => el.openScenarioManager()],
  ['y11n-name-manager', range(1, 1, 2, 1), (el) => el.openNameManager(), '#name-new'],
  ['y11n-conditional-format-dialog', range(1, 1, 2, 1), (el) => el.openConditionalFormatManager(), '#cf-new'],
  ['y11n-comment-card', range(1, 1, 1, 1), (el) => el.openComments()],
];

let el: Grid;
let sent: Transaction[];
let clipboard: { text: string; html: string | null };
beforeEach(async () => {
  document.body.innerHTML = '';
  vi.spyOn(console, 'error').mockImplementation(() => undefined);
  clipboard = { text: '', html: null };
  Object.defineProperty(navigator, 'clipboard', {
    configurable: true,
    value: {
      readText: async () => clipboard.text,
      writeText: async (value: string) => void (clipboard = { text: value, html: null }),
      read: async () => {
        if (clipboard.html === null) throw new Error('no read()');
        return [{ types: ['text/html'], getType: async () => ({ text: async () => clipboard.html }) }];
      },
    },
  });
});
afterEach(() => {
  Reflect.deleteProperty(navigator, 'clipboard');
  vi.restoreAllMocks();
});

async function paste(grid: Grid, given: string, html: string | null): Promise<void> {
  clipboard = { text: given, html };
  await grid.paste();
}

async function typeIn(grid: Grid, row: number, col: number, typed: string): Promise<void> {
  if (row >= grid.rows || col >= grid.cols) return;
  await go(grid, row, col);
  await press(grid, 'F2');
  if (!grid.shadowRoot!.querySelector('#editor')) return;
  await type(grid, row, col, typed);
  if (grid.shadowRoot!.querySelector('#editor')) await press(grid, 'Escape');
}

async function start(): Promise<void> {
  el?.remove();
  // Its timers hold a grid that is gone, and with it all of its memory
  await new Promise((resolve) => setTimeout(resolve));
  el = await mount({ '0:0': 'Region', '0:1': 'Amount', '1:0': 'North', '1:1': '10', '2:0': 'South', '2:1': '20', '4:0': FULL_FORMULA, '5:3': '=H1*H2', '5:4': '1', '6:3': '2' });
  el.addSheet('Two');
  el.addTable(range(0, 0, 2, 1), { name: 'Sales' });
  el.addComment({ row: 3, col: 0 }, 'What is this?');
  el.addScenario({ name: 'High', cells: [{ cell: { row: 3, col: 3 }, value: '9' }] });
  sent = [];
  el.addEventListener('operation', (e) => sent.push((e as CustomEvent).detail.transaction));
  el.currentUser = { id: 'me', name: 'Me' };
}

/** Refused is fine when it is said as such; anything else is a mistake of the grid. */
async function attempt(run: () => unknown): Promise<void> {
  try {
    await run();
  } catch (e) {
    // A TypeError of the engine's own (`Cannot read properties of …`) is not a refusal
    if (!(e instanceof RangeError) && !(e instanceof TypeError && !/^Cannot (read|set|convert|destructure|mix)|is not (a function|iterable|a constructor)/.test(e.message))) throw e;
  }
}

function check(): void {
  const saved = JSON.parse(JSON.stringify(el.getWorkbook()));
  parseWorkbook(saved);
  for (const tx of sent.splice(0)) parseOperations(JSON.parse(JSON.stringify(tx)));
}

const settings = (runs: number) => ({ numRuns: Number(env.FC_RUNS ?? runs), seed: Number(env.FC_SEED ?? 20261224) });
const story = (steps: ReadonlyArray<{ name: string; value: unknown }>) => steps.map(({ name, value }) => `${name} ${fc.stringify(value).slice(0, 300)}`).join('\n');

describe('what the grid accepts can be loaded and sent', () => {
  it.each([...API, ...USER])('%s', async (_name, one) => {
    await fc.assert(
      fc.asyncProperty(one, async (s) => {
        await start();
        await attempt(() => s.run(el));
        await el.updateComplete;
        check();
      }),
      settings(4)
    );
  });

  it('in random histories', async () => {
    const any = fc.oneof(...[...API, ...USER].map(([, one]) => one));
    await fc.assert(
      fc.asyncProperty(fc.array(any, { minLength: 2, maxLength: 8 }), async (steps) => {
        await start();
        for (const s of steps) {
          await attempt(() => s.run(el));
          await el.updateComplete;
          try {
            check();
          } catch (e) {
            throw new Error(`${(e as Error).message}\nafter ${story(steps.slice(0, steps.indexOf(s) + 1))}`);
          }
        }
      }),
      settings(20)
    );
  });

  it.each(DIALOGS)('%s, with anything in its fields', async (tag, on, open, first) => {
    let taken = 0;
    const edits: fc.Arbitrary<Edits> = fc.record({
      texts: fc.array(fc.tuple(fc.nat(12), fc.oneof(text, label, color, code, count.map(String), fc.constantFrom('A8:B9', '=A1>1', 'Sales', '=A2:A3', 'rate', '30', 'H2'))), { maxLength: 3 }),
      choices: fc.array(fc.tuple(fc.nat(6), fc.nat(9)), { minLength: 1, maxLength: 3 }),
      check: fc.nat(3),
    });
    await fc.assert(
      fc.asyncProperty(edits, async ({ texts, choices, check: at }) => {
        await start();
        await go(el, on.start.row, on.start.col, on.end.row, on.end.col);
        await open(el);
        for (let i = 0; i < 100 && !el.shadowRoot!.querySelector(tag); i++) await new Promise((r) => setTimeout(r, 5));
        const dialog = el.shadowRoot!.querySelector(tag) as LitElement;
        await dialog.updateComplete;
        const root = dialog.shadowRoot!;
        if (first) root.querySelector<HTMLButtonElement>(first)!.click();
        await dialog.updateComplete;
        const said = (field: Element, ...types: string[]) => types.forEach((name) => field.dispatchEvent(new Event(name, { bubbles: true, composed: true })));
        const choose = async (select: HTMLSelectElement | undefined, option: number) => {
          if (!select?.options.length) return;
          select.selectedIndex = option % select.options.length;
          said(select, 'input', 'change');
          await dialog.updateComplete;
        };
        // The fields of a pivot table: rows and values
        for (const [id, option] of [['#use-0', 1], ['#use-1', 3]] as const) await choose(root.querySelector<HTMLSelectElement>(id) ?? undefined, option);
        for (const [i, option] of choices) {
          const selects = root.querySelectorAll('select');
          await choose(selects[i % selects.length], option);
        }
        const boxes = root.querySelectorAll<HTMLInputElement>('input[type=checkbox]');
        boxes[at % boxes.length]?.click();
        await dialog.updateComplete;
        // All that need something have it, some of them something odd
        for (const field of fields(root)) {
          if (field.value !== '') continue;
          field.value = field.id.includes('name') ? 'rate' : field.id === 'data-table-row' ? 'H1' : field.id === 'data-table-col' ? 'H2' : '=1';
          said(field, 'input', 'change');
        }
        for (const [i, value] of texts) {
          const all = fields(root);
          const field = all[i % all.length];
          if (!field) continue;
          field.value = value;
          said(field, 'input', 'change');
        }
        await dialog.updateComplete;
        await attempt(() => (root.querySelector<HTMLButtonElement>('button[type=submit]') ?? root.querySelector<HTMLButtonElement>('button.primary'))?.click());
        await el.updateComplete;
        taken += sent.length;
        check();
      }),
      // The form as it opens and each choice alone first: some of them are complete
      { ...settings(10), examples: Array.from({ length: 8 }, (_, i): [Edits] => [{ texts: [], choices: i === 0 ? [] : [0, 1, 2].map((select) => [select, i]), check: i }]) }
    );
    expect(taken).toBeGreaterThan(0);
  });
});

const fields = (root: ParentNode) => [...root.querySelectorAll<HTMLInputElement | HTMLTextAreaElement>('input:not([type=radio]):not([type=checkbox]), textarea')];
