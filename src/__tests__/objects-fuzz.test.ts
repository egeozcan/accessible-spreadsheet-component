// @vitest-environment jsdom
/**
 * Random histories of tables, formulas, rules, charts and rows and columns:
 * undoing all of one gives the workbook it began with, redoing all of it the
 * one it ended with. `FC_SEED` and `FC_RUNS` as for the convergence test.
 */
import fc from 'fast-check';
import { afterEach, describe, expect, it, vi } from 'vitest';
import type { Y11nSpreadsheet } from '../y11n-spreadsheet.js';
import { mount, range, type } from './object-helpers.js';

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
    case 'rule':
      return void el.addConditionalFormat({ range: range(1, 1, 3, 1), condition: { type: 'formula', formula: '=B2>SUM(Sales[Amount])/3' }, format: { bold: true } });
    case 'convert':
      return void (table && el.removeTable(table.id));
    case 'totals':
      return void (table && el.updateTable(table.id, { totalsRow: s.on }));
  }
  try {
    if (s.t === 'add') el.addTable(range(s.row, 0, s.row + 3, 1), { name: s.name });
    else if (s.t === 'rename') table && el.updateTable(table.id, { name: s.name });
    else el.addChart({ source: 'Sales[#All]' });
  } catch (error) {
    // The name is taken, or there is no room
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
        const start = el.getWorkbook();
        for (const s of steps) await make(el, s);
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
