// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from 'vitest';
import { HeadlessWorkbook, type Workbook } from '../engine.js';
import type { Y11nSpreadsheet } from '../y11n-spreadsheet.js';
import '../y11n-spreadsheet.js';

const range = { start: { row: 0, col: 0 }, end: { row: 3, col: 1 } };
const keep = [{ col: 0, values: ['keep'] }];

function workbook(): Workbook {
  return {
    format: 'y11n-workbook',
    version: 1,
    sheets: [
      {
        id: 'data', name: 'Data', rows: 20, cols: 6,
        cells: {
          '0:0': { rawValue: 'Group' }, '0:1': { rawValue: 'Amount' },
          '1:0': { rawValue: 'keep' }, '1:1': { rawValue: '10' },
          '2:0': { rawValue: 'drop' }, '2:1': { rawValue: '20' },
          '3:0': { rawValue: 'keep' }, '3:1': { rawValue: '30' },
          '4:1': { rawValue: '=SUBTOTAL(9,B2:B4)' },
          '5:1': { rawValue: '=SUBTOTAL(109,B2:B5)' },
          '6:1': { rawValue: '=SUM(B2:B4)' },
          '7:1': { rawValue: '=B5+B6' },
        },
      },
      {
        id: 'report', name: 'Report', rows: 10, cols: 3,
        cells: {
          '0:0': { rawValue: '=SUBTOTAL(9,Data!B2:B5)' },
          '0:1': { rawValue: '=Data!B8/100', format: { numberFormat: { type: 'percent', decimals: 0 } } },
        },
      },
    ],
  };
}

async function grid(wb = workbook()): Promise<Y11nSpreadsheet> {
  const el = document.createElement('y11n-spreadsheet') as Y11nSpreadsheet;
  document.body.appendChild(el);
  await el.updateComplete;
  el.loadWorkbook(wb);
  return el;
}

afterEach(() => {
  document.body.replaceChildren();
  vi.restoreAllMocks();
});

describe('SUBTOTAL and the viewer’s filter', () => {
  it('updates both totals and their dependents, without changing SUM or emitting operations', async () => {
    const el = await grid();
    const operation = vi.fn();
    el.addEventListener('operation', operation);
    const totals = () => ['B5', 'B6', 'B7', 'B8'].map((ref) => el.getCellValue('data', ref));
    expect(totals()).toEqual([60, 60, 60, 120]);
    el.setFilter(range, keep);
    expect(totals()).toEqual([40, 40, 60, 80]);
    expect(el.getSheetData('Report').get('0:1')?.displayValue).toBe('80%');
    el.undo();
    expect(totals()).toEqual([60, 60, 60, 120]);
    el.redo();
    expect(totals()).toEqual([40, 40, 60, 80]);
    el.removeFilter();
    expect(totals()).toEqual([60, 60, 60, 120]);
    expect(operation).not.toHaveBeenCalled();
  });

  it('keeps the row snapshot across edits until reapply, then restores it on undo', async () => {
    const el = await grid();
    el.setFilter(range, keep);
    el.fromCSV('keep,21', { start: { row: 2, col: 0 } });
    expect(el.getCellValue('data', 'B5')).toBe(40);
    el.reapplyFilter();
    expect(el.getCellValue('data', 'B5')).toBe(61);
    el.undo();
    expect(el.getCellValue('data', 'B5')).toBe(40);
    el.redo();
    expect(el.getCellValue('data', 'B5')).toBe(61);
    el.setColumnFilter(0, []);
    expect(el.getCellValue('data', 'B5')).toBe(0);
  });

  it('uses the referenced sheet’s filter for whole columns, named and dynamic references, including after remote writes', async () => {
    const wb = workbook();
    wb.names = [{ name: 'Amounts', sheet: 'data', refersTo: '=B2:B4' }];
    wb.sheets[1].cells['0:0'] = { rawValue: '=SUBTOTAL(9,Data!C:C)' };
    wb.sheets[1].cells['1:0'] = { rawValue: '=SUBTOTAL(9,Amounts)' };
    wb.sheets[1].cells['2:0'] = { rawValue: '=SUBTOTAL(9,OFFSET(Data!B2,1,0))' };
    wb.sheets[0].cells['1:2'] = { rawValue: '=SEQUENCE(3)' };
    const el = await grid(wb);
    const report = () => ['A1', 'A2', 'A3'].map((ref) => el.getCellValue('report', ref));
    el.setFilter(range, keep);
    expect(report()).toEqual([4, 40, 0]);
    el.activateSheet('Report');
    el.setFilter(range, [{ col: 0, values: [] }]);
    el.applyRemote({
      id: 'other:1', applied: true, source: 'user', sequenced: false,
      ops: [{ type: 'setCells', sheet: 'data', cells: [{ key: '1:1', value: '11' }] }],
    });
    expect(report()).toEqual([4, 41, 0]);
    el.activateSheet('Data');
    el.insertRows(1);
    expect(report()).toEqual([4, 41, 0]);
    el.removeFilter();
    expect(report()).toEqual([6, 61, 20]);
  });

  it('loads filters from formatted, computed, list and blank cells before reporting final grid and headless results', async () => {
    const wb = workbook();
    const data = wb.sheets[0];
    data.cells['1:0'] = { rawValue: '={{"other";"keep"}}' };
    data.cells['2:0'] = { rawValue: '="keep"' };
    delete data.cells['3:0'];
    data.cells['1:1'] = { rawValue: '=5*2', format: { numberFormat: { type: 'currency', decimals: 2 } } };
    data.filter = { range, columns: [{ col: 0, values: ['keep', ''] }, { col: 1, values: ['$10.00', '30'] }] };
    wb.sheets.reverse();
    const el = await grid();
    const seen: unknown[] = [];
    el.addEventListener('recalculate', () => seen.push(el.getCellValue('data', 'B5')));
    el.loadWorkbook(wb);
    expect(seen).toEqual([40]);
    expect(el.getCellValue('data', 'B6')).toBe(40);
    expect(el.getCellValue('report', 'B1')).toBe(0.8);
    const book = HeadlessWorkbook.load(el.getWorkbook());
    expect(book.cell('data', 'B6')?.value).toBe(40);
    expect(book.cell('report', 'B1')?.display).toBe('80%');
    expect(book.cell('data', 'B7')?.value).toBe(60);
    el.loadWorkbook(workbook());
    expect(el.getCellValue('data', 'B5')).toBe(60);
    expect(HeadlessWorkbook.load(workbook()).cell('data', 'B6')?.value).toBe(60);
  });

  it('keeps unrelated formulas cached and reports changed keys on every affected sheet', async () => {
    const el = await grid();
    const unrelated = vi.fn(() => 17);
    el.registerFunction('UNRELATED', unrelated);
    el.fromCSV('=UNRELATED()', { start: { row: 0, col: 4 } });
    unrelated.mockClear();
    const events: Record<string, string[]>[] = [];
    el.addEventListener('recalculate', (e) => events.push((e as CustomEvent).detail.changes));
    el.setFilter(range, keep);
    expect(unrelated).not.toHaveBeenCalled();
    expect(events).toHaveLength(1);
    expect(events[0].data).toEqual(expect.arrayContaining(['4:1', '5:1', '7:1']));
    expect(events[0].report).toContain('0:1');
  });

  it('repairs the active cell before reporting a filter recalculation, including on redo and load', async () => {
    const el = await grid();
    el.goTo('B3');
    const seen: boolean[] = [];
    el.addEventListener('recalculate', () => seen.push(el.isRowHidden(el.getSelection().activeCell.row)));
    el.setFilter(range, keep);
    const saved = el.getWorkbook();
    el.undo();
    el.redo();
    el.undo();
    el.loadWorkbook(saved, { preserveView: true });
    expect(seen).toEqual([false, false, false, false, false]);
  });

  it('announces a timeout alongside filter removal and retries when the next filter hides no rows', async () => {
    const el = await grid();
    el.setFilter(range, keep);
    el.calcBudget = 1;
    let now = Date.now();
    const clock = vi.spyOn(Date, 'now').mockImplementation(() => (now += 10));
    el.toggleFilter();
    clock.mockRestore();
    await el.updateComplete;
    const message = el.shadowRoot!.querySelector('[role="log"]')!.textContent;
    expect(message).toContain('Filter removed');
    expect(message).toContain('Calculation took too long and was stopped');
    expect(el.getCellValue('data', 'B5')).toEqual({ error: '#BUSY!' });
    el.calcBudget = null;
    el.setFilter(range);
    expect(el.getCellValue('data', 'B5')).toBe(60);
    expect(el.getCellValue('data', 'B8')).toBe(120);
  });

  it.each(['filter', 'edit'])('honours the calculation budget and retries unfinished totals on the next %s', async (change) => {
    const el = await grid();
    el.calcBudget = 1;
    let now = Date.now();
    const clock = vi.spyOn(Date, 'now').mockImplementation(() => (now += 10));
    el.setFilter(range, keep);
    clock.mockRestore();
    expect(el.getCellValue('data', 'B5')).toEqual({ error: '#BUSY!' });
    el.calcBudget = null;
    if (change === 'filter') el.setColumnFilter(0, ['drop']);
    else el.fromCSV('11', { start: { row: 1, col: 1 } });
    expect(el.getCellValue('data', 'B5')).toBe(change === 'filter' ? 20 : 41);
    expect(el.getCellValue('data', 'B8')).toBe(change === 'filter' ? 40 : 82);
  });
});
