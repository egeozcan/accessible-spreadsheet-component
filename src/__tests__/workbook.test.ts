// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from 'vitest';
import type { CellData, GridData, WorkbookLoadDetail } from '../types.js';
import type { Y11nSpreadsheet } from '../y11n-spreadsheet.js';
import '../y11n-spreadsheet.js';
import { WorkbookError, type Workbook } from '../engine/workbook.js';

const CURRENCY = { numberFormat: { type: 'currency' as const, decimals: 2 } };

/** A workbook that uses every stored field. */
const RICH: Workbook = {
  format: 'y11n-workbook',
  version: 1,
  calcLocale: 'tr-TR',
  sheets: [
    {
      id: 'orders-1',
      name: 'Orders',
      rows: 40,
      cols: 6,
      cells: {
        '0:0': { rawValue: 'Item', format: { bold: true } },
        '0:1': { rawValue: 'Amount', format: { bold: true, textAlign: 'right' } },
        '1:0': { rawValue: 'Pen' },
        '1:1': { rawValue: '12.5', format: CURRENCY },
        '2:0': { rawValue: 'Ink' },
        '2:1': { rawValue: '30', format: CURRENCY, readOnly: true },
        '3:0': { rawValue: 'Pad' },
        '3:1': { rawValue: '7' },
        '5:1': { rawValue: '=SUM(B2:B4)*Rate', format: CURRENCY },
        // A spill over a formatted empty cell: only the format is stored
        '0:3': { rawValue: '=SEQUENCE(3)' },
        '1:3': { rawValue: '', format: { numberFormat: { type: 'percent', decimals: 0 } } },
        '0:4': { rawValue: '={{"Ann";"Bob"}}' },
        '0:5': { rawValue: '="00123"' },
        '6:0': { rawValue: '=Lookup!A1&" rows"' },
      },
      frozenRows: 1,
      frozenCols: 1,
      colWidths: { '0': 140, '3': 60 },
      filter: {
        range: { start: { row: 0, col: 0 }, end: { row: 3, col: 1 } },
        columns: [{ col: 0, values: ['Pen', 'Pad'] }],
      },
      conditionalFormats: [
        {
          id: 'big',
          range: { start: { row: 1, col: 1 }, end: { row: 3, col: 1 } },
          condition: { type: 'cellValue', operator: 'greaterThan', value: 10 },
          format: { backgroundColor: '#ffc7ce', bold: true },
          label: 'large',
        },
        { id: 'empty', range: { start: { row: 1, col: 0 }, end: { row: 3, col: 0 } }, condition: { type: 'blanks' } },
      ],
      protection: { allowFilter: false },
      meta: { binding: { table: 'orders' } },
    },
    {
      id: 'lookup',
      name: 'Lookup',
      rows: 10,
      cols: 2,
      local: true,
      cells: {},
      meta: { source: 'per-viewer' },
    },
    {
      id: 'notes',
      name: 'Notes and more',
      rows: 5,
      cols: 3,
      cells: { '0:0': { rawValue: "='Orders'!B6" }, '4:2': { rawValue: 'end' } },
    },
  ],
  names: [
    { name: 'Rate', refersTo: '=1.2', sheet: 'orders-1' },
    { name: 'Items', refersTo: '=Orders!$A$2:$A$4', sheet: 'notes' },
    { name: 'Orphan', refersTo: '=A1', sheet: null },
  ],
  protection: { structure: true },
  meta: { title: 'Q4', tags: ['a', 'b'] },
};

const LOOKUP: GridData = new Map([['0:0', { rawValue: '3', displayValue: '', type: 'text' } as CellData]]);

async function mount(): Promise<Y11nSpreadsheet> {
  const el = document.createElement('y11n-spreadsheet') as Y11nSpreadsheet;
  document.body.appendChild(el);
  await el.updateComplete;
  return el;
}

const clone = <T>(x: T): T => JSON.parse(JSON.stringify(x)) as T;

describe('getWorkbook / loadWorkbook', () => {
  afterEach(() => {
    document.body.innerHTML = '';
  });

  it('round-trips a workbook exactly', async () => {
    const el = await mount();
    expect(el.loadWorkbook(clone(RICH), { sheetCells: { lookup: LOOKUP } })).toBe(true);
    expect(el.getWorkbook()).toEqual(RICH);
    // And again from what it saved
    const el2 = await mount();
    el2.loadWorkbook(JSON.parse(JSON.stringify(el.getWorkbook())), { sheetCells: { lookup: LOOKUP } });
    expect(el2.getWorkbook()).toEqual(RICH);
  });

  // RICH is as release 2.2 wrote it: nothing in it may change because tables and charts exist
  it('round-trips tables, pivot tables, charts and sparklines as version 2', async () => {
    const range = (r1: number, c1: number, r2: number, c2: number) => ({ start: { row: r1, col: c1 }, end: { row: r2, col: c2 } });
    const cell = (rawValue: string) => ({ rawValue });
    const book: Workbook = {
      format: 'y11n-workbook',
      version: 2,
      sheets: [
        {
          id: 'sales',
          name: 'Sales data',
          rows: 30,
          cols: 12,
          cells: {
            '0:0': cell('Region'), '0:1': cell('Q1'), '0:2': cell('Q2'),
            '1:0': cell('North'), '1:1': cell('1'), '1:2': cell('2'),
            '2:0': cell('South'), '2:1': cell('3'), '2:2': cell('4'),
            '3:0': cell('Total'), '3:1': cell('=SUBTOTAL(109,Sales[Q1])'),
            '0:4': cell('=GROUPBY(Sales[Region],Sales[Q1],SUM)'),
          },
          tables: [
            { id: 't1', name: 'Sales', range: range(0, 0, 3, 2), totalsRow: true,
              style: { name: 'green', bandedRows: true, bandedColumns: false, firstColumn: true, lastColumn: false } },
          ],
          pivots: [
            { id: 'p1', name: 'ByRegion', cell: { row: 0, col: 4 }, valueFormats: [{ type: 'currency', decimals: 0 }], labelFormats: [null], style: 'pivot' },
          ],
          charts: [
            { id: 'c1', type: 'combo', stacking: 'stacked', source: '=Sales', seriesIn: 'columns', headers: { row: true, col: true },
              title: 'Sales', alt: 'More every quarter', axes: { value: { title: 'EUR', min: 0 } }, legend: 'right', dataLabels: true,
              series: [null, { type: 'line', axis: 'secondary', color: '#123456', trendline: true, name: 'Second' }],
              anchor: { row: 5, col: 2, dx: 4, dy: 6, width: 400, height: 300 } },
          ],
          sparklines: [
            { id: 's1', range: range(1, 8, 2, 8), source: '=B2:C2', type: 'winLoss', markers: false, color: '#abcdef', axis: 'group' },
          ],
        },
        { id: 'empty', name: 'Empty', rows: 5, cols: 5, cells: {} },
      ],
    };
    const el = await mount();
    el.loadWorkbook(clone(book));
    expect(el.getWorkbook()).toEqual(book);
    expect(el.getData().get('3:1')?.displayValue).toBe('4');

    // Without them it is a version 1 workbook again, which 2.2 can read
    el.removeSparklines(range(1, 8, 2, 8));
    el.removeChart('c1');
    el.removeTable('t1');
    expect(el.getWorkbook().version).toBe(2);
    el.setData(new Map());
    el.loadWorkbook({ ...clone(book), version: 1, sheets: [clone(book).sheets[1]] });
    expect(el.getWorkbook()).toEqual({ ...book, version: 1, sheets: [book.sheets[1]] });
  });

  it('computes every sheet once loaded, local sheets from sheetCells', async () => {
    const el = await mount();
    el.loadWorkbook(clone(RICH), { sheetCells: { lookup: LOOKUP } });
    expect(el.activeSheet).toBe('Orders');
    expect(el.getData().get('5:1')?.displayValue).toBe('$59.40');
    expect(el.getData().get('6:0')?.displayValue).toBe('3 rows');
    expect(el.getData().get('1:3')).toMatchObject({ displayValue: '200%', spilledFrom: '0:3' });
    expect(el.getSheetData('Notes and more').get('0:0')?.displayValue).toBe('59.4');
    expect(el.getSheetData('Lookup').get('0:0')).toMatchObject({ displayValue: '3', type: 'number' });
    expect(el.getNames()).toEqual([
      { name: 'Rate', refersTo: '=1.2', sheet: 'Orders' },
      { name: 'Items', refersTo: '=Orders!$A$2:$A$4', sheet: 'Notes and more' },
      { name: 'Orphan', refersTo: '=A1', sheet: '' },
    ]);
  });

  it('stores no spilled values, and the names by sheet id', async () => {
    const el = await mount();
    el.loadWorkbook(clone(RICH));
    const saved = el.getWorkbook();
    expect(Object.keys(saved.sheets[0].cells).sort()).toEqual(Object.keys(RICH.sheets[0].cells).sort());
    expect(saved.sheets[0].cells['1:3']).toEqual({ rawValue: '', format: { numberFormat: { type: 'percent', decimals: 0 } } });
    el.renameSheet('Orders', 'Sales');
    expect(el.getWorkbook().names?.[0]).toEqual({ name: 'Rate', refersTo: '=1.2', sheet: 'orders-1' });
    expect(el.getWorkbook().sheets[2].cells['0:0'].rawValue).toBe('=Sales!B6');
  });

  it('leaves out the cells of local sheets and of the sheets asked for', async () => {
    const el = await mount();
    el.loadWorkbook(clone(RICH), { sheetCells: { lookup: LOOKUP } });
    const saved = el.getWorkbook({ omitCells: ['notes'] });
    expect(saved.sheets[1]).toMatchObject({ local: true, cells: {} });
    expect(saved.sheets[2].cells).toEqual({});
    expect(el.getSheetInfo()).toEqual([
      { id: 'orders-1', name: 'Orders' },
      { id: 'lookup', name: 'Lookup', local: true },
      { id: 'notes', name: 'Notes and more' },
    ]);
  });

  it('hides the rows the filter hides, keeping the active cell visible', async () => {
    const el = await mount();
    el.loadWorkbook(clone(RICH));
    expect(el.getFilter()?.hiddenRows).toEqual([2]);
    el.activeSheet = 'Notes and more';
    el.loadWorkbook(clone(RICH));
    expect(el.activeSheet).toBe('Orders');
  });

  it('fires workbook-load, starts a fresh history and shows the first sheet', async () => {
    const el = await mount();
    el.setColumnWidth(0, 99);
    expect(el.canUndo).toBe(true);
    const events: WorkbookLoadDetail[] = [];
    el.addEventListener('workbook-load', (e) => events.push((e as CustomEvent<WorkbookLoadDetail>).detail));
    el.loadWorkbook(clone(RICH));
    expect(events).toEqual([{ sheets: el.getSheetInfo(), activeSheet: 'Orders' }]);
    expect(el.canUndo).toBe(false);
  });

  it('keeps the view and the history when asked', async () => {
    const el = await mount();
    el.loadWorkbook(clone(RICH));
    el.activeSheet = 'Notes and more';
    el.setColumnWidth(0, 99);
    el.loadWorkbook(clone(RICH), { preserveView: true, preserveHistory: true });
    expect(el.activeSheet).toBe('Notes and more');
    expect(el.canUndo).toBe(true);
  });

  it('cancels an open edit and refuses while a paste is in progress', async () => {
    const el = await mount();
    el.loadWorkbook(clone(RICH));
    (el as unknown as { _isEditing: boolean })._isEditing = true;
    (el as unknown as { _editingCellKey: string })._editingCellKey = '1:0';
    el.loadWorkbook(clone(RICH));
    expect((el as unknown as { _isEditing: boolean })._isEditing).toBe(false);
    (el as unknown as { _pasteInProgress: boolean })._pasteInProgress = true;
    const before = el.getWorkbook();
    expect(el.loadWorkbook({ ...clone(RICH), names: [], sheets: [{ id: 'z', name: 'Z', rows: 2, cols: 2, cells: {} }] })).toBe(false);
    expect(el.getWorkbook()).toEqual(before);
  });

  it('changes nothing when the workbook is invalid', async () => {
    const el = await mount();
    el.loadWorkbook(clone(RICH));
    const before = el.getWorkbook();
    const bad = clone(RICH) as unknown as { sheets: Array<{ rows: number }> };
    bad.sheets[0].rows = -1;
    expect(() => el.loadWorkbook(bad)).toThrow(WorkbookError);
    expect(() => el.loadWorkbook(clone(RICH), { sheetCells: { nope: new Map() } })).toThrow(RangeError);
    expect(el.getWorkbook()).toEqual(before);
  });

  it('loads and saves sheet protection, unlocked cells and structure protection', async () => {
    const protectedBook: Workbook = {
      format: 'y11n-workbook',
      version: 1,
      sheets: [
        {
          id: 'form',
          name: 'Form',
          rows: 10,
          cols: 4,
          cells: { '0:0': { rawValue: 'Rate' }, '0:1': { rawValue: '0.2', unlocked: true }, '2:1': { rawValue: '', unlocked: true } },
          protection: { allowFilter: false },
        },
        { id: 'free', name: 'Free', rows: 10, cols: 4, cells: { '0:0': { rawValue: 'x' } } },
      ],
      protection: { structure: true },
    };
    const el = await mount();
    el.loadWorkbook(clone(protectedBook));
    expect(el.getSheetProtection('Form')).toEqual({ allowFilter: false });
    expect(el.getSheetProtection('Free')).toBeNull();
    expect(el.structureProtected).toBe(true);
    expect(el.getSheetData('Form').get('2:1')?.unlocked).toBe(true);
    expect(el.getWorkbook()).toEqual(protectedBook);

    // Loading an unprotected workbook clears all of it
    const plain: Workbook = { format: 'y11n-workbook', version: 1, sheets: [{ id: 's', name: 'S', rows: 5, cols: 5, cells: {} }] };
    el.loadWorkbook(clone(plain));
    expect(el.structureProtected).toBe(false);
    expect(el.getSheetProtection('S')).toBeNull();
    expect(el.getWorkbook()).toEqual(plain);
  });
});

describe('setSheetsData', () => {
  afterEach(() => {
    document.body.innerHTML = '';
  });

  it('replaces several sheets with one recalculation', async () => {
    const el = await mount();
    el.loadWorkbook(clone(RICH), { sheetCells: { lookup: LOOKUP } });
    const engine = (el as unknown as { _formulaEngine: { recalculate: () => unknown } })._formulaEngine;
    const recalc = vi.spyOn(engine, 'recalculate');
    el.setSheetsData({
      Lookup: new Map([['0:0', { rawValue: '9', displayValue: '', type: 'text' } as CellData]]),
      Orders: new Map([
        ['0:0', { rawValue: '=Lookup!A1*2', displayValue: '', type: 'text' } as CellData],
        ['1:0', { rawValue: '5', displayValue: '', type: 'text', format: CURRENCY } as CellData],
      ]),
    });
    expect(recalc).toHaveBeenCalledTimes(1);
    expect(el.getData().get('0:0')?.displayValue).toBe('18');
    expect(el.getData().get('1:0')?.displayValue).toBe('$5.00');
    expect(el.getSheetData('Notes and more').get('0:0')?.displayValue).toBe('0');
    expect(() => el.setSheetsData({ Nope: new Map() })).toThrow(RangeError);
  });
});

describe('addSheet with local and meta', () => {
  afterEach(() => {
    document.body.innerHTML = '';
  });

  it('keeps them on the sheet and saves them', async () => {
    const el = await mount();
    el.addSheet('Rows', { id: 'rows', local: true, meta: { binding: 1 } });
    expect(el.getSheetInfo()[1]).toEqual({ id: 'rows', name: 'Rows', local: true });
    const saved = el.getWorkbook().sheets[1];
    expect(saved).toMatchObject({ id: 'rows', local: true, meta: { binding: 1 }, cells: {} });
    expect(() => el.addSheet('Bad', { meta: [] as unknown as Record<string, unknown> })).toThrow(TypeError);
  });
});
