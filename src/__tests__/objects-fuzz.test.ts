// @vitest-environment jsdom
/**
 * Random histories of tables, formulas, rules, charts, slicers, merged cells, rows and columns with
 * their heights, hidden lines, borders and sorts:
 * undoing all of one gives the workbook it began with, redoing all of it the
 * one it ended with, and the active cell is always one that is shown. `FC_SEED` and `FC_RUNS` as for the convergence test.
 */
import fc from 'fast-check';
import { afterEach, describe, expect, it, vi } from 'vitest';
import type { Y11nSpreadsheet } from '../y11n-spreadsheet.js';
import { focusProblems } from '../collab/__tests__/harness.js';
import { go, mount, range, type } from './object-helpers.js';

const env = (globalThis as { process?: { env: Record<string, string | undefined> } }).process?.env ?? {};

vi.setConfig({ testTimeout: env.FC_RUNS ? 900_000 : 60_000 });

const CELLS = {
  '0:0': 'Region', '0:1': 'Amount', '1:0': 'North', '1:1': '10', '2:0': 'South', '2:1': '20', '3:0': 'North', '3:1': '30',
  '7:0': '=SUM(Sales[Amount])', '7:1': '=ROWS(Costs)',
};
const TEXTS = ['5', 'x', '', 'Amount', '=SUM(Sales[Amount])', '=sum(sales[amount])', '=SUM(Sales[[Amount]])+ROWS(Costs)', '=ROWS(Costs)', '=B2*2', '=[@Amount]*2', '=LET(Costs,2,Costs+ROWS(Sales))'];

const row = fc.integer({ min: 0, max: 6 });
const col = fc.integer({ min: 0, max: 3 });
const axis = fc.constantFrom('Rows' as const, 'Columns' as const);
const name = fc.constantFrom('Sales', 'Costs', 'Total');
const step = fc.oneof(
  { weight: 4, arbitrary: fc.record({ t: fc.constant('type' as const), row, col, text: fc.constantFrom(...TEXTS) }) },
  { weight: 2, arbitrary: fc.record({ t: fc.constant('add' as const), row: fc.constantFrom(0, 0, 3), name }) },
  { weight: 1, arbitrary: fc.record({ t: fc.constant('rename' as const), name }) },
  { weight: 1, arbitrary: fc.record({ t: fc.constant('totals' as const), on: fc.boolean() }) },
  { weight: 1, arbitrary: fc.record({ t: fc.constant('convert' as const) }) },
  { weight: 1, arbitrary: fc.record({ t: fc.constant('rule' as const) }) },
  { weight: 1, arbitrary: fc.record({ t: fc.constant('chart' as const) }) },
  { weight: 1, arbitrary: fc.record({ t: fc.constant('slicer' as const) }) },
  { weight: 2, arbitrary: fc.record({ t: fc.constant('choose' as const), at: fc.integer({ min: -1, max: 2 }) }) },
  { weight: 2, arbitrary: fc.record({ t: fc.constant('merge' as const), row, col, rows: fc.integer({ min: 0, max: 2 }), cols: fc.integer({ min: 0, max: 2 }), across: fc.boolean() }) },
  { weight: 1, arbitrary: fc.record({ t: fc.constant('unmerge' as const), row, col }) },
  { weight: 1, arbitrary: fc.record({ t: fc.constant('height' as const), row, height: fc.constantFrom(40, 60, null) }) },
  { weight: 1, arbitrary: fc.record({ t: fc.constant('hide' as const), axis, at: col, count: fc.integer({ min: 1, max: 3 }) }) },
  { weight: 1, arbitrary: fc.record({ t: fc.constant('unhide' as const), axis, at: col }) },
  { weight: 1, arbitrary: fc.record({ t: fc.constant('sizes' as const), size: fc.constantFrom(30, 44, null) }) },
  { weight: 1, arbitrary: fc.record({ t: fc.constant('borders' as const), row, col }) },
  { weight: 1, arbitrary: fc.record({ t: fc.constant('sort' as const), row, descending: fc.boolean() }) },
  { weight: 2, arbitrary: fc.record({ t: fc.constant('insert' as const), axis, at: col }) },
  { weight: 2, arbitrary: fc.record({ t: fc.constant('delete' as const), axis, at: col }) }
);
type Step = typeof step extends fc.Arbitrary<infer T> ? T : never;

async function make(el: Y11nSpreadsheet, s: Step): Promise<void> {
  const [table] = el.getTables();
  switch (s.t) {
    case 'type':
      return type(el, s.row, s.col, s.text);
    case 'insert':
    case 'delete':
      return void el[`${s.t}${s.axis}`](s.at, 1);
    case 'height':
      return void el.setRowHeight(s.row, s.height);
    case 'hide':
      return void el[`hide${s.axis}`](s.at, s.count);
    case 'unhide':
      return void el[`unhide${s.axis}`](s.at);
    case 'sizes':
      return void el.setDefaultSizes({ rowHeight: s.size, colWidth: s.size && s.size * 3 });
    case 'borders':
      await go(el, s.row, s.col, s.row + 1, s.col + 1);
      return void el.setSelectionBorders('outline');
    case 'sort':
      return void el.sort(range(s.row, 0, s.row + 4, 2), { col: 1, direction: s.descending ? 'descending' : 'ascending' });
    case 'rule':
      return void el.addConditionalFormat({ range: range(1, 1, 3, 1), condition: { type: 'formula', formula: '=B2>SUM(Sales[Amount])/3' }, format: { bold: true } });
    case 'unmerge':
      return void el.unmergeCells(range(s.row, s.col, s.row, s.col));
    case 'convert':
      return void (table && el.removeTable(table.id));
    case 'totals':
      return void (table && el.updateTable(table.id, { totalsRow: s.on }));
  }
  try {
    if (s.t === 'add') el.addTable(range(s.row, 0, s.row + 3, 1), { name: s.name });
    else if (s.t === 'rename') table && el.updateTable(table.id, { name: s.name });
    else if (s.t === 'slicer') table && el.addSlicer({ table: table.id, field: table.columns[0], cell: { row: 1, col: 4 } });
    else if (s.t === 'merge') el.mergeCells(range(s.row, s.col, s.row + s.rows, s.col + s.cols), s.across ? 'across' : 'center');
    else if (s.t === 'choose') el.getSlicers().slice(0, 1).forEach(({ id }) => el.setSlicerSelection(id, s.at < 0 ? null : [['North', 'South', ''][s.at]]));
    else el.addChart({ source: 'Sales[#All]' });
  } catch (error) {
    // The name is taken, there is no room, it is a single cell or a table, or no such value in the slicer
    if (!(error instanceof RangeError)) throw error;
  }
}

afterEach(() => {
  document.body.innerHTML = '';
});

describe('a random history', () => {
  it('is undone and redone as it was', async () => {
    await fc.assert(
      fc.asyncProperty(fc.array(step, { minLength: 1, maxLength: 12 }), async (steps) => {
        document.body.innerHTML = '';
        const el = await mount(CELLS);
        const book = el.getWorkbook();
        book.sheets[0].comments = [{ id: 'c', cell: { row: 2, col: 1 }, author: { name: 'Ann' }, text: 'Hi', at: '2026-01-05T14:30:00Z' }];
        el.loadWorkbook(book);
        const start = el.getWorkbook();
        for (const s of steps) {
          await make(el, s);
          await el.updateComplete;
          expect(focusProblems(el, false), `after ${s.t}`).toEqual([]);
        }
        const end = el.getWorkbook();
        while (el.canUndo) el.undo();
        expect(el.getWorkbook()).toEqual(start);
        // Fewer steps than were undone: one that left nothing behind is not redone
        while (el.canRedo) el.redo();
        expect(el.getWorkbook()).toEqual(end);
      }),
      { numRuns: Number(env.FC_RUNS ?? 25), seed: Number(env.FC_SEED ?? 20261223) }
    );
  });
});
