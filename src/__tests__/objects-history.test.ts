// @vitest-environment jsdom
/** Undo, redo and co-editing of tables together with formulas, rules and other sheets. */
import { afterEach, describe, expect, it } from 'vitest';
import type { ConditionalFormatRuleInput } from '../index.js';
import { shared, world } from '../collab/__tests__/harness.js';
import { applyOperations } from '../collab/apply.js';
import type { Transaction } from '../collab/operation-types.js';
import { parseWorkbook } from '../engine/workbook.js';
import { mount, range, raw, said, shown, thereAndBack, type } from './object-helpers.js';

const SALES = { '0:0': 'Region', '0:1': 'Amount', '1:0': 'North', '1:1': '10', '2:0': 'South', '2:1': '20', '3:0': 'North', '3:1': '30' };
const rule = (formula: string): ConditionalFormatRuleInput => ({
  range: range(1, 1, 3, 1),
  condition: { type: 'formula', formula },
  format: { bold: true },
});

/** The grid with a table `Sales`, and the workbook as it was before there was one. */
async function sales() {
  const el = await mount(SALES);
  const start = el.getWorkbook();
  return { el, start, id: el.addTable(range(0, 0, 3, 1), { name: 'Sales' }) };
}

afterEach(() => {
  document.body.innerHTML = '';
});

describe('history of tables', () => {
  it('undoes a rule after the table that grew it, or that its formula names, is undone', async () => {
    const { el, start } = await sales();
    el.addConditionalFormat(rule('=B2>5'));
    await type(el, 4, 1, '99');
    expect(el.getTables()[0].range.end.row).toBe(4);
    await thereAndBack(el, start);
    const other = await sales();
    other.el.addConditionalFormat(rule('=B2>SUM(Sales[Amount])/3'));
    other.el.removeTable(other.id);
    await thereAndBack(other.el, other.start);
  });

  it('gives formulas typed before a table of their name existed back as they were typed', async () => {
    const el = await mount(SALES);
    const start = el.getWorkbook();
    await type(el, 6, 0, '=ROWS(Sales)');
    el.defineName('Total', '=SUM(Sales[Amount])');
    el.addTable(range(0, 0, 3, 1), { name: 'Sales' });
    expect(shown(el, '6:0')).toBe('3');
    expect(el.undo()).toBe(true);
    expect(raw(el, '6:0')).toBe('=ROWS(Sales)');
    expect(el.getNames()[0].refersTo).toBe('=SUM(Sales[Amount])');
    expect(el.undo()).toBe(true);
    expect(el.getWorkbook().sheets).toEqual(start.sheets);
    expect(el.redo()).toBe(true);
    expect(el.redo()).toBe(true);
    expect(shown(el, '6:0')).toBe('3');
  });

  it('gives a formula that already had a new name of a table or column back as it was', async () => {
    const { el, id } = await sales();
    await type(el, 6, 0, '=SUM(Costs[Amount])');
    await type(el, 7, 0, '=SUM(Sales[Profit])');
    const start = el.getWorkbook();
    el.updateTable(id, { name: 'Costs' });
    el.undo();
    expect(el.getWorkbook()).toEqual(start);
    await type(el, 0, 1, 'Profit');
    expect(shown(el, '7:0')).toBe('60');
    el.undo();
    expect(el.getWorkbook()).toEqual(start);
  });

  it.each([
    ['=SUM(sales[amount])'],
    ['=rows(SALES)'],
    ['=SUM(Sales[[Amount]])'],
    ['=IFERROR(SUM(Costs[Amount]),0)+SUM(Sales[Amount])+SUM(Sales[Amount])'],
  ])('gives %s back as it was typed when a rename is undone', async (formula) => {
    for (const rename of ['table', 'column']) {
      const { el, id, start } = await sales();
      await type(el, 8, 0, formula);
      if (rename === 'table') el.updateTable(id, { name: 'Costs' });
      else await type(el, 0, 1, 'Net');
      el.undo();
      expect(raw(el, '8:0')).toBe(formula);
      el.redo();
      await thereAndBack(el, start);
    }
  });

  it('says what was undone and redone, and nothing of changes nobody made', async () => {
    const { el, id } = await sales();
    const steps = [
      () => type(el, 4, 0, 'West'),
      () => el.updateTable(id, { style: { name: 'green' } }),
      () => el.updateTable(id, { totalsRow: true }),
      () => el.updateTable(id, { name: 'Costs' }),
    ];
    for (const step of steps) {
      await step();
      const name = el.getTables()[0].name;
      el.undo();
      await el.updateComplete;
      expect(said(el)).toBe('Undone: Sales table');
      el.redo();
      await el.updateComplete;
      expect(said(el)).toBe(`Redone: ${name} table`);
    }
    el.addChart({ source: 'Costs[#All]', type: 'column' });
    el.undo();
    el.redo();
    await el.updateComplete;
    expect(said(el)).not.toMatch(/chart chart/);
  });

  it('gives back a deleted cell that equals the one that moved into its place', async () => {
    const el = await mount({ '0:0': 'a', '1:0': 'a', '2:0': 'b', '2:1': '=B1*2', '1:1': '=B1*2' });
    const start = el.getWorkbook();
    el.deleteRows(0, 1);
    el.undo();
    expect(el.getWorkbook()).toEqual(start);
    el.deleteRows(1, 1);
    el.deleteRows(0, 1);
    await thereAndBack(el, start);
  });

  it('gives back a formula with a column but no table once there is no table around it', async () => {
    const el = await mount(SALES);
    await type(el, 1, 0, '=[@Amount]*2');
    const start = el.getWorkbook();
    el.addTable(range(0, 0, 3, 1), { name: 'Sales' });
    expect(shown(el, '1:0')).toBe('20');
    el.undo();
    expect(el.getWorkbook()).toEqual(start);
  });

  it('redoes a formula as it was typed when another table has had the name', async () => {
    const { el, id, start } = await sales();
    el.updateTable(id, { name: 'Costs' });
    await type(el, 8, 3, 'X');
    await type(el, 9, 3, '1');
    el.addTable(range(8, 3, 9, 3), { name: 'Sales' });
    await type(el, 11, 5, '=SUM(Sales[X])');
    expect(shown(el, '11:5')).toBe('1');
    await thereAndBack(el, start);
    expect(raw(el, '11:5')).toBe('=SUM(Sales[X])');
    expect(shown(el, '11:5')).toBe('1');
  });

  it('keeps the steps of a local sheet when a transaction sent after them is refused', async () => {
    const el = await mount(SALES);
    const shared = el.activeSheet;
    el.addSheet('Mine', { local: true, activate: true });
    el.setSheetData('Mine', el.getData());
    let sent: Transaction | null = null;
    el.addEventListener('operation', (e) => (sent = (e as CustomEvent<{ transaction: Transaction }>).detail.transaction));
    await type(el, 0, 0, 'Name');
    await type(el, 1, 0, '5');
    el.addTable(range(0, 0, 1, 0), { name: 'Local' });
    el.activeSheet = shared;
    await el.updateComplete;
    await type(el, 9, 0, 'x');
    expect(el.rejectTransaction(sent!.id)).toBe(true);
    expect(raw(el, '9:0')).toBe('');
    expect(el.undo()).toBe(true);
    expect(el.getTables('Mine')).toEqual([]);
  });
});

describe('columns of tables', () => {
  it('writes a header for a column that is inserted, so formulas keep the column they name', async () => {
    const { el, start: plain } = await sales();
    const start = el.getWorkbook();
    let sent: Transaction | null = null;
    el.addEventListener('operation', (e) => (sent = (e as CustomEvent<{ transaction: Transaction }>).detail.transaction));
    el.insertColumns(1, 1);
    expect(applyOperations(start, sent!).sheets).toEqual(el.getWorkbook().sheets);
    expect(raw(el, '0:1')).toBe('Column2');
    await type(el, 1, 1, '5');
    await type(el, 8, 0, '=SUM(Sales[Column2])');
    expect(shown(el, '8:0')).toBe('5');
    el.insertColumns(1, 1);
    expect(shown(el, '8:0')).toBe('5');
    expect(raw(el, '0:1')).toBe('Column22');
    el.undo();
    el.deleteColumns(0, 1);
    el.undo();
    expect(shown(el, '8:0')).toBe('5');
    while (el.canUndo) el.undo();
    expect(el.getWorkbook()).toEqual(plain);
  });

  it('names thousands of equal headers without delay', async () => {
    const { columnNames } = await import('../tables/columns.js');
    const started = performance.now();
    const names = columnNames(Array.from({ length: 16_384 }, () => ({ rawValue: 'x' })));
    expect(performance.now() - started).toBeLessThan(1000);
    expect(new Set(names).size).toBe(16_384);
    expect([names[1], names[16_383]]).toEqual(['x2', 'x16384']);
  });
});

describe('two people at one table', () => {
  const together = async (edits: Array<[number, number, string]>, between?: (el: Awaited<ReturnType<typeof mount>>) => void) => {
    const source = await sales();
    const w = await world(source.el.getWorkbook(), ['Ana', 'Bo']);
    const [a, b] = w.clients.map((c) => c.grid);
    between?.(b);
    await type(a, ...edits[0]);
    await type(b, ...edits[1]);
    await w.settle();
    expect(shared(a.getWorkbook())).toEqual(shared(b.getWorkbook()));
    return { a, b };
  };

  it('grow it once when both fill the row below it, or the column beside it', async () => {
    const below = await together([[4, 0, 'West'], [4, 1, '5']]);
    expect(below.a.getTables()[0].range).toEqual(range(0, 0, 4, 1));
    expect(said(below.b)).not.toMatch(/no longer/);
    const beside = await together([[1, 2, '1'], [2, 2, '2']]);
    expect(beside.a.getTables()[0].range).toEqual(range(0, 0, 3, 2));
  });

  it('grow it over the row that was filled when rows are inserted above meanwhile', async () => {
    const { a } = await together([[4, 0, 'West'], [15, 0, 'x']], (b) => b.insertRows(0, 2));
    expect(a.getTables()[0].range).toEqual(range(2, 0, 6, 1));
    expect(raw(a, '6:0')).toBe('West');
  });
});

describe('a rename somebody else made since', () => {
  it.each(['table', 'column'])('stops only the undo of the %s’s own rename', async (what) => {
    const { el, id, start } = await sales();
    await type(el, 8, 0, '=SUM(Sales[Amount])');
    if (what === 'table') el.updateTable(id, { name: 'Costs' });
    else await type(el, 0, 1, 'Net');
    const [table] = el.getTables();
    const sheet = start.sheets[0].id;
    const op =
      what === 'table'
        ? { type: 'renameTable', sheet, table: id, from: 'Costs', to: 'Zed' }
        : { type: 'renameTableColumn', sheet, table: id, tableName: 'Sales', range: table.range, column: 1, from: 'Net', to: 'Zed' };
    el.applyRemote({ id: 'x:1', ops: [op], sequenced: true, source: 'remote', applied: true } as unknown as Transaction);
    expect(raw(el, '8:0')).toBe(what === 'table' ? '=SUM(Zed[Amount])' : '=SUM(Sales[Zed])');
    expect(el.undo()).toBe(false);
    expect(el.undo()).toBe(true);
    expect(raw(el, '8:0')).toBe('');
    expect(el.undo()).toBe(true);
    expect(el.getTables()).toEqual([]);
  });
});

describe('what the API refuses', () => {
  it('names, styles, ranges and totals a workbook could not be loaded with', async () => {
    const { el, id } = await sales();
    const start = el.getWorkbook();
    const part = { start: { row: 0, col: 0 }, end: { row: 3.5, col: 1 } };
    expect(() => el.updateTable(id, { range: part })).toThrow(/updateTable.range/);
    expect(() => el.updateTable(id, { style: { name: 'plaid' as never } })).toThrow(/style.name must be one of/);
    expect(() => el.updateTable(id, { totalsRow: true, totals: { Amount: 'most' as never } })).toThrow(/"most" is not one of/);
    expect(() => el.updateTable(id, { totalsRow: true, totals: { Nope: 'sum' } })).toThrow(/no column "Nope"/);
    expect(() => el.updateTable(id, { name: 'A1' })).toThrow(/not a valid name/);
    expect(() => el.addTable(range(6, 0, 8, 0), { style: { name: 'plaid' as never } })).toThrow(/style.name/);
    const model = { source: 'Sales', rows: [{ field: 'Region' }], values: [{ field: 'Amount', summary: 'sum' as const }] };
    expect(() => el.insertPivotTable(model, { style: 'plaid' as never })).toThrow(/style/);
    expect(() => el.insertPivotTable(model, { name: 'x'.repeat(300) })).toThrow(/name/);
    expect(() => el.insertPivotTable(model, { cell: { row: 5.5, col: 0 } })).toThrow(/cell/);
    expect(el.getWorkbook()).toEqual(start);
  });

  it('a name for a table that a formula using it has as a variable', async () => {
    const { el, id } = await sales();
    await type(el, 6, 0, '=LET(Total,1,ROWS(Sales)+Total)');
    expect(shown(el, '6:0')).toBe('4');
    expect(() => el.updateTable(id, { name: 'Total' })).toThrow(/has a variable "Total"/);
    expect(el.updateTable(id, { name: 'Costs' })).toBe(true);
    expect(shown(el, '6:0')).toBe('4');
  });

  it('an object with the id of one on another sheet, from a co-editor', async () => {
    const { el, id } = await sales();
    const chart = el.addChart({ source: 'Sales' });
    el.addSheet('Two', { id: 'two' });
    const start = el.getWorkbook();
    const table = { ...start.sheets[0].tables![0], name: 'Other' };
    const tx = (op: object) => ({ id: 'x:1', ops: [op], sequenced: true, source: 'remote', applied: true }) as unknown as Transaction;
    for (const op of [
      { type: 'setTable', sheet: 'two', table: { ...table, id } },
      { type: 'setObject', sheet: 'two', list: 'charts', object: { ...start.sheets[0].charts![0], id: chart } },
    ]) {
      el.applyRemote(tx(op));
      const headless = applyOperations(start, tx(op));
      expect(headless).toEqual(el.getWorkbook());
      expect(() => parseWorkbook(headless)).not.toThrow();
    }
  });
});
