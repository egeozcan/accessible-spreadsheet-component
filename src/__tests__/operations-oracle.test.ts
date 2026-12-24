// @vitest-environment jsdom
/**
 * The oracle: the grid and the headless `applyOperations()` are two
 * implementations of the same changes, so each operation is done both ways
 * and the stored workbooks must be equal. The grid does it through its
 * public API (as a user or host would); `applyOperations()` gets the
 * operation that describes it.
 */
import { afterEach, describe, expect, it } from 'vitest';
import type { CellData, GridData, SheetChart } from '../types.js';
import type { Y11nSpreadsheet } from '../y11n-spreadsheet.js';
import '../y11n-spreadsheet.js';
import type { Workbook } from '../engine/workbook.js';
import { applyOperations } from '../collab/apply.js';
import { type Operation, isSequenced } from '../collab/operations.js';

import { range, withVersion3 } from './version-3.js';

const BOLD = { bold: true };

const TOWNS = { start: { row: 13, col: 0 }, end: { row: 16, col: 2 } };
const TABLE_STYLE = { name: 'blue' as const, bandedRows: true, bandedColumns: false, firstColumn: false, lastColumn: false };

const CHART_REST = { seriesIn: 'auto', headers: 'auto', legend: 'auto', dataLabels: false } as const;
const ANCHOR = { row: 3, col: 3, dx: 4, dy: 5, width: 480, height: 288 };
const QTY_CHART: SheetChart = { id: 'qty', type: 'column', source: '=$A$1:$B$5', title: 'Quantities', ...CHART_REST, anchor: ANCHOR };

/** A workbook where every structural change has something to rewrite. */
const INITIAL: Workbook = {
  format: 'y11n-workbook',
  version: 2,
  sheets: [
    {
      id: 'a',
      name: 'Main',
      rows: 20,
      cols: 6,
      cells: {
        '0:0': { rawValue: 'Item', format: BOLD },
        '0:1': { rawValue: 'Qty', format: BOLD },
        '0:2': { rawValue: 'Double', format: BOLD },
        '1:0': { rawValue: 'Pen' },
        '1:1': { rawValue: '12', format: { numberFormat: { type: 'number', decimals: 1 } } },
        '1:2': { rawValue: '=B2*2' },
        '2:0': { rawValue: 'Ink' },
        '2:1': { rawValue: '30' },
        '2:2': { rawValue: '=B3*2', readOnly: true },
        '3:0': { rawValue: 'Pad' },
        '3:1': { rawValue: '7' },
        '3:2': { rawValue: '=B4*2' },
        '4:0': { rawValue: 'Cap', format: { italic: true } },
        '4:1': { rawValue: '25' },
        '4:2': { rawValue: '=$B$5*2' },
        '6:1': { rawValue: '=SUM(B2:B5)' },
        '7:1': { rawValue: "='Other sheet'!A1*2" },
        '8:0': { rawValue: '=Total+Rate' },
        '9:3': { rawValue: '=D1:D3' },
        '10:4': { rawValue: '', format: { backgroundColor: '#ffeeaa' } },
        '13:0': { rawValue: 'City' },
        '13:1': { rawValue: 'Sold' },
        '13:2': { rawValue: 'Sold twice' },
        '14:0': { rawValue: 'Ankara' },
        '14:1': { rawValue: '4' },
        '14:2': { rawValue: '=Towns[@Sold]*2' },
        '15:0': { rawValue: 'Bursa' },
        '15:1': { rawValue: '6' },
        '15:2': { rawValue: '=Towns[@Sold]*2' },
        '16:0': { rawValue: 'Total' },
        '16:1': { rawValue: '=SUBTOTAL(109,Towns[Sold])' },
        '18:0': { rawValue: '=SUM(Towns[Sold])' },
      },
      tables: [
        { id: 't', name: 'Towns', range: TOWNS, totalsRow: true, style: TABLE_STYLE },
      ],
      charts: [
        { id: 'far', type: 'line', source: "='Other sheet'!$A$1:$A$3", ...CHART_REST, anchor: { ...ANCHOR, row: 19, col: 5 } },
        QTY_CHART,
        { id: 'sold', type: 'pie', source: '=Towns', ...CHART_REST, anchor: { ...ANCHOR, row: 0, col: 0, dx: 0, dy: 0 } },
      ],
      sparklines: [
        { id: 'both', range: { start: { row: 14, col: 5 }, end: { row: 15, col: 5 } }, source: "='Other sheet'!A1:A$3", type: 'column', markers: false, axis: 'group', color: '#336699' },
        { id: 'own', range: { start: { row: 1, col: 5 }, end: { row: 4, col: 5 } }, source: '=B2:C2', type: 'line', markers: true, axis: 'own' },
      ],
      pivots: [{ id: 'p', name: 'Sums', cell: { row: 9, col: 3 }, valueFormats: [{ type: 'number', decimals: 1 }], labelFormats: [null], style: 'pivot' }],
      frozenRows: 1,
      frozenCols: 1,
      colWidths: { '1': 120, '3': 80 },
      filter: {
        range: { start: { row: 0, col: 0 }, end: { row: 4, col: 2 } },
        columns: [{ col: 0, values: ['Pen', 'Ink', 'Pad', 'Cap'] }],
      },
      conditionalFormats: [
        {
          id: 'big',
          range: { start: { row: 1, col: 1 }, end: { row: 4, col: 1 } },
          condition: { type: 'cellValue', operator: 'greaterThan', value: '=$B$2' },
          format: { backgroundColor: '#ffc7ce' },
        },
        {
          id: 'flag',
          range: { start: { row: 1, col: 0 }, end: { row: 4, col: 0 } },
          condition: { type: 'formula', formula: "=$B2>'Other sheet'!$A$1" },
          format: { bold: true },
        },
        { id: 'dcol', range: { start: { row: 0, col: 3 }, end: { row: 4, col: 3 } }, condition: { type: 'blanks' } },
      ],
      meta: { binding: 'orders' },
    },
    {
      id: 'b',
      name: 'Other sheet',
      rows: 10,
      cols: 4,
      cells: {
        '0:0': { rawValue: '5' },
        '1:0': { rawValue: '=Main!B3+Main!B6' },
        '2:0': { rawValue: '=SUM(Main!B:B)' },
        '3:0': { rawValue: '=Main!A2:C3' },
        '4:0': { rawValue: '=A1+1' },
        '5:1': { rawValue: 'text', format: { textAlign: 'right' } },
        '6:0': { rawValue: '=MAX(Towns[[Sold]:[Sold twice]])' },
      },
      conditionalFormats: [
        {
          id: 'cross',
          range: { start: { row: 0, col: 0 }, end: { row: 5, col: 0 } },
          condition: { type: 'formula', formula: '=A1>Main!$B$3' },
          format: { italic: true },
        },
      ],
      charts: [{ id: 'near', type: 'bar', source: '=Main!$A$1:$B$5', ...CHART_REST, anchor: { ...ANCHOR, row: 1, col: 1 } }],
    },
  ],
  names: [
    { name: 'Total', refersTo: '=Main!$B$2:$B$5', sheet: 'a' },
    { name: 'Rate', refersTo: '=0.19', sheet: 'b' },
    { name: 'Here', refersTo: '=A1:A3', sheet: 'b' },
    { name: 'AllSold', refersTo: '=Towns[Sold]', sheet: 'a' },
  ],
};

/** The same with everything version 3 stores: heights, hidden lines, borders, filters of tables, merges, ... */
const RICH = withVersion3(INITIAL);

async function mount(workbook: Workbook = INITIAL): Promise<Y11nSpreadsheet> {
  const el = document.createElement('y11n-spreadsheet') as Y11nSpreadsheet;
  document.body.appendChild(el);
  await el.updateComplete;
  el.loadWorkbook(workbook);
  await el.updateComplete;
  return el;
}

type Internals = {
  _selection: { moveTo(row: number, col: number, extend?: boolean): void };
  _handleNameSave(e: CustomEvent<{ name: string; refersTo: string; previous?: string; sheet?: string }>): void;
};
const internals = (el: Y11nSpreadsheet) => el as unknown as Internals;

/** Type into a cell as a user does: F2, the text, Enter. */
async function enter(el: Y11nSpreadsheet, row: number, col: number, text: string): Promise<void> {
  internals(el)._selection.moveTo(row, col);
  el.requestUpdate();
  await el.updateComplete;
  const grid = el.shadowRoot!.querySelector('.ls-grid') as HTMLElement;
  grid.dispatchEvent(new KeyboardEvent('keydown', { key: 'F2', bubbles: true, composed: true }));
  await el.updateComplete;
  const editor = el.shadowRoot!.querySelector('#editor') as HTMLInputElement;
  editor.value = text;
  editor.dispatchEvent(new Event('input', { bubbles: true }));
  await el.updateComplete;
  editor.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true, composed: true }));
  await el.updateComplete;
}

function gridData(entries: Record<string, string>): GridData {
  return new Map(Object.entries(entries).map(([key, rawValue]) => [key, { rawValue, displayValue: '', type: 'text' } as CellData]));
}

interface Case {
  name: string;
  act: (el: Y11nSpreadsheet) => unknown;
  ops: Operation[];
}

const LINE = { style: 'thin' as const, color: '#112233' };

/** Changes of what version 3 stores, on `RICH` */
const NEW_CASES: Case[] = [
  {
    name: 'set row heights, and let one fit again',
    act: (el) => el.setRowHeights({ 0: 50, 2: null, 9: 80.4 }),
    ops: [{ type: 'setRowHeights', sheet: 'a', rows: [{ row: 0, height: 50 }, { row: 2, height: null }, { row: 9, height: 80 }] }],
  },
  {
    name: 'hide rows beside hidden ones',
    act: (el) => el.hideRows(8, 2),
    ops: [{ type: 'setHidden', sheet: 'a', axis: 'row', ranges: [[6, 9], [11, 11], [18, 18]] }],
  },
  {
    name: 'show all columns',
    act: (el) => el.unhideColumns(),
    ops: [{ type: 'setHidden', sheet: 'a', axis: 'col', ranges: [] }],
  },
  {
    name: 'set default sizes',
    act: (el) => el.setDefaultSizes({ rowHeight: null, colWidth: 130 }),
    ops: [{ type: 'setDefaultSizes', sheet: 'a', rowHeight: null, colWidth: 130 }],
  },
  {
    name: 'format a cell with borders, which stay',
    act: (el) => el.setCellFormat('1:1', { italic: true }),
    ops: [{ type: 'setCells', sheet: 'a', cells: [{ key: '1:1', format: { numberFormat: { type: 'number', decimals: 1 }, italic: true } }] }],
  },
  {
    name: 'write borders, which leaves the format',
    act: (el) => el.setCellFormat('0:0', { borders: { bottom: LINE } }),
    ops: [{ type: 'setCells', sheet: 'a', cells: [{ key: '0:0', borders: { bottom: LINE } }] }],
  },
  {
    name: 'clear a format with borders',
    act: (el) => el.clearCellFormat('1:1'),
    ops: [{ type: 'setCells', sheet: 'a', cells: [{ key: '1:1', format: null, borders: null }] }],
  },
  {
    name: 'sort around a row hidden by hand (borders stay, comments go with their rows)',
    act: (el) => {
      el.hideRows(3, 1);
      el.sort(range(1, 0, 4, 2), { col: 1, direction: 'descending' });
    },
    ops: [
      { type: 'setHidden', sheet: 'a', axis: 'row', ranges: [[3, 3], [6, 7], [11, 11], [18, 18]] },
      { type: 'sort', sheet: 'a', range: range(1, 0, 4, 2), keys: [{ col: 1, direction: 'descending' }], hasHeader: false, targets: [1, 2, 4], order: [2, 4, 1] },
    ],
  },
];

const CASES: Case[] = [
  {
    name: 'insert rows (cross-sheet formulas, names, rules, filter, frozen panes)',
    act: (el) => el.insertRows(2, 2),
    ops: [{ type: 'structure', sheet: 'a', axis: 'row', kind: 'insert', index: 2, count: 2 }],
  },
  {
    name: 'insert rows above everything',
    act: (el) => el.insertRows(0, 1),
    ops: [{ type: 'structure', sheet: 'a', axis: 'row', kind: 'insert', index: 0, count: 1 }],
  },
  {
    name: 'delete rows (references to them become #REF!, ranges shrink)',
    act: (el) => el.deleteRows(1, 2),
    ops: [{ type: 'structure', sheet: 'a', axis: 'row', kind: 'delete', index: 1, count: 2 }],
  },
  {
    name: 'delete the header row (the filter goes, the freeze shrinks)',
    act: (el) => el.deleteRows(0, 1),
    ops: [{ type: 'structure', sheet: 'a', axis: 'row', kind: 'delete', index: 0, count: 1 }],
  },
  {
    name: 'insert columns (widths, frozen columns, rules move)',
    act: (el) => el.insertColumns(0, 2),
    ops: [{ type: 'structure', sheet: 'a', axis: 'col', kind: 'insert', index: 0, count: 2 }],
  },
  {
    name: 'delete columns with conditional formats and widths on them',
    act: (el) => el.deleteColumns(2, 2),
    ops: [{ type: 'structure', sheet: 'a', axis: 'col', kind: 'delete', index: 2, count: 2 }],
  },
  {
    name: 'delete the frozen column',
    act: (el) => el.deleteColumns(0, 1),
    ops: [{ type: 'structure', sheet: 'a', axis: 'col', kind: 'delete', index: 0, count: 1 }],
  },
  {
    name: 'insert rows on a sheet other names and sheets refer to',
    act: (el) => {
      el.activateSheet('Other sheet');
      el.insertRows(0, 3);
    },
    ops: [{ type: 'structure', sheet: 'b', axis: 'row', kind: 'insert', index: 0, count: 3 }],
  },
  {
    name: 'delete columns on the other sheet',
    act: (el) => {
      el.activateSheet('Other sheet');
      el.deleteColumns(0, 1);
    },
    ops: [{ type: 'structure', sheet: 'b', axis: 'col', kind: 'delete', index: 0, count: 1 }],
  },
  {
    name: 'rename a sheet (formulas, names and rules everywhere)',
    act: (el) => el.renameSheet('Main', 'My data'),
    ops: [{ type: 'renameSheet', sheet: 'a', name: 'My data' }],
  },
  {
    name: 'rename the quoted sheet',
    act: (el) => el.renameSheet('Other sheet', 'Ref'),
    ops: [{ type: 'renameSheet', sheet: 'b', name: 'Ref' }],
  },
  {
    name: 'add a sheet with cells and meta',
    act: (el) =>
      el.addSheet('New', { id: 'n1', index: 1, rows: 5, cols: 3, data: gridData({ '0:0': '1', '1:1': '=Main!B2' }), meta: { kind: 'copy' } }),
    ops: [
      {
        type: 'addSheet',
        sheet: 'n1',
        name: 'New',
        index: 1,
        rows: 5,
        cols: 3,
        meta: { kind: 'copy' },
        cells: { '0:0': { rawValue: '1' }, '1:1': { rawValue: '=Main!B2' } },
      },
    ],
  },
  {
    name: 'add a local sheet',
    act: (el) => el.addSheet('Data', { id: 'd1', rows: 8, cols: 2, local: true, meta: { source: 'stock' } }),
    ops: [{ type: 'addSheet', sheet: 'd1', name: 'Data', index: 2, rows: 8, cols: 2, local: true, meta: { source: 'stock' } }],
  },
  {
    name: 'remove a sheet (names based on it lose their sheet)',
    act: (el) => el.removeSheet('Other sheet'),
    ops: [{ type: 'removeSheet', sheet: 'b' }],
  },
  {
    name: 'move a sheet',
    act: (el) => el.moveSheet('Main', 1),
    ops: [{ type: 'moveSheet', sheet: 'a', index: 1 }],
  },
  {
    name: 'define a name',
    act: (el) => el.defineName('Tax', '0.2', 'Other sheet'),
    ops: [{ type: 'setName', name: 'Tax', refersTo: '0.2', sheet: 'b' }],
  },
  {
    name: 'redefine a name with other casing',
    act: (el) => el.defineName('TOTAL', '=Main!$B$2:$B$3', 'Other sheet'),
    ops: [{ type: 'setName', name: 'TOTAL', refersTo: '=Main!$B$2:$B$3', sheet: 'b' }],
  },
  {
    name: 'remove a name',
    act: (el) => el.removeName('rate'),
    ops: [{ type: 'removeName', name: 'rate' }],
  },
  {
    name: 'rename a name in the name manager (formulas that use it follow)',
    act: (el) =>
      internals(el)._handleNameSave(
        new CustomEvent('name-save', { detail: { name: 'Grand', refersTo: '=Main!$B$2:$B$5', previous: 'Total', sheet: 'Main' } })
      ),
    ops: [{ type: 'renameName', name: 'Total', newName: 'Grand' }],
  },
  {
    name: 'sort, as the permutation it made (formulas shift with their rows)',
    act: (el) =>
      el.sort({ start: { row: 1, col: 0 }, end: { row: 4, col: 2 } }, { col: 1, direction: 'descending' }),
    ops: [
      {
        type: 'sort',
        sheet: 'a',
        range: { start: { row: 1, col: 0 }, end: { row: 4, col: 2 } },
        keys: [{ col: 1, direction: 'descending' }],
        hasHeader: false,
        targets: [1, 2, 3, 4],
        // 30 (row 2), 25 (row 4), 12 (row 1), 7 (row 3)
        order: [2, 4, 1, 3],
      },
    ],
  },
  {
    name: 'set a cell format (the whole merged format is written)',
    act: (el) => el.setCellFormat('1:1', { italic: true }),
    ops: [{ type: 'setCells', sheet: 'a', cells: [{ key: '1:1', format: { numberFormat: { type: 'number', decimals: 1 }, italic: true } }] }],
  },
  {
    name: 'clear a cell format',
    act: (el) => el.clearCellFormat('0:0'),
    ops: [{ type: 'setCells', sheet: 'a', cells: [{ key: '0:0', format: null }] }],
  },
  {
    name: 'clear the format of a cell with nothing else',
    act: (el) => el.clearCellFormat('10:4'),
    ops: [{ type: 'setCells', sheet: 'a', cells: [{ key: '10:4', format: null }] }],
  },
  {
    name: 'type a percentage (value and format)',
    act: (el) => enter(el, 12, 2, '15%'),
    ops: [{ type: 'setCells', sheet: 'a', cells: [{ key: '12:2', value: '0.15', format: { numberFormat: { type: 'percent', decimals: 0 } } }] }],
  },
  {
    name: 'type a formula over a formatted cell (the format stays)',
    act: (el) => enter(el, 4, 0, '=B2&"!"'),
    ops: [{ type: 'setCells', sheet: 'a', cells: [{ key: '4:0', value: '=B2&"!"' }] }],
  },
  {
    name: 'set column widths',
    act: (el) => el.setColumnWidths({ 0: 50, 1: null, 5: 200 }),
    ops: [
      {
        type: 'setColumnWidths',
        sheet: 'a',
        columns: [
          { col: 0, width: 50 },
          { col: 1, width: null },
          { col: 5, width: 200 },
        ],
      },
    ],
  },
  {
    name: 'freeze panes',
    act: (el) => el.freezePanes(3, 2),
    ops: [{ type: 'setFrozen', sheet: 'a', rows: 3, cols: 2 }],
  },
  {
    name: 'unfreeze panes',
    act: (el) => el.unfreezePanes(),
    ops: [{ type: 'setFrozen', sheet: 'a', rows: 0, cols: 0 }],
  },
  {
    name: 'replace conditional formats',
    act: (el) =>
      el.setConditionalFormats([
        {
          id: 'neg',
          range: { start: { row: 1, col: 1 }, end: { row: 9, col: 1 } },
          condition: { type: 'cellValue', operator: 'lessThan', value: 0 },
          format: { textColor: '#9c0006' },
        },
      ]),
    ops: [
      {
        type: 'setConditionalFormats',
        sheet: 'a',
        rules: [
          {
            id: 'neg',
            range: { start: { row: 1, col: 1 }, end: { row: 9, col: 1 } },
            condition: { type: 'cellValue', operator: 'lessThan', value: 0 },
            format: { textColor: '#9c0006' },
          },
        ],
      },
    ],
  },
  {
    name: 'rename a table (formulas, names, everywhere)',
    act: (el) => el.updateTable('t', { name: 'Cities' }),
    ops: [{ type: 'renameTable', sheet: 'a', table: 't', from: 'Towns', to: 'Cities' }],
  },
  {
    name: 'rename a table column (its header cell, formulas, names)',
    act: (el) => enter(el, 13, 1, 'Net'),
    ops: [{ type: 'renameTableColumn', sheet: 'a', table: 't', tableName: 'Towns', range: TOWNS, column: 1, from: 'Sold', to: 'Net' }],
  },
  {
    name: 'convert a table to a range (plain references)',
    act: (el) => el.removeTable('t'),
    ops: [{
        type: 'removeTable',
        sheet: 'a',
        table: 't',
        was: { name: 'Towns', sheetName: 'Main', range: TOWNS, totalsRow: true, columns: ['City', 'Sold', 'Sold twice'] },
      }],
  },
  {
    name: 'insert a row above a table’s totals',
    act: (el) => el.insertRows(16, 1),
    ops: [{ type: 'structure', sheet: 'a', axis: 'row', kind: 'insert', index: 16, count: 1 }],
  },
  {
    name: 'delete a table’s totals row',
    act: (el) => el.deleteRows(16, 1),
    ops: [{ type: 'structure', sheet: 'a', axis: 'row', kind: 'delete', index: 16, count: 1 }],
  },
  {
    name: 'delete a table’s header (the table goes)',
    act: (el) => el.deleteRows(13, 1),
    ops: [{ type: 'structure', sheet: 'a', axis: 'row', kind: 'delete', index: 13, count: 1 }],
  },
  {
    name: 'delete a table column',
    act: (el) => el.deleteColumns(1, 1),
    ops: [{ type: 'structure', sheet: 'a', axis: 'col', kind: 'delete', index: 1, count: 1 }],
  },
  {
    name: 'insert a column into a table (it gets a name)',
    act: (el) => el.insertColumns(1, 1),
    ops: [{ type: 'structure', sheet: 'a', axis: 'col', kind: 'insert', index: 1, count: 1 }],
  },
  {
    name: 'change a chart',
    act: (el) => el.updateChart('qty', { type: 'line', title: undefined, cell: { row: 1, col: 2 } }),
    ops: [{ type: 'setObject', sheet: 'a', list: 'charts', object: { id: 'qty', type: 'line', source: '=$A$1:$B$5', ...CHART_REST, anchor: { ...ANCHOR, row: 1, col: 2, dx: 0, dy: 0 } } }],
  },
  {
    name: 'remove a chart on another sheet',
    act: (el) => el.removeChart('near'),
    ops: [{ type: 'removeObject', sheet: 'b', list: 'charts', id: 'near' }],
  },
  {
    name: 'remove part of the sparklines',
    act: (el) => el.removeSparklines({ start: { row: 1, col: 5 }, end: { row: 2, col: 5 } }),
    ops: [
      {
        type: 'setObject',
        sheet: 'a',
        list: 'sparklines',
        object: { id: 'own', range: { start: { row: 3, col: 5 }, end: { row: 4, col: 5 } }, source: '=B4:C4', type: 'line', markers: true, axis: 'own' },
      },
    ],
  },
];

describe('applyOperations agrees with the grid', () => {
  afterEach(() => {
    document.body.innerHTML = '';
  });

  it('starts from a workbook the grid stores as it is', async () => {
    const el = await mount();
    expect(el.getWorkbook()).toEqual(INITIAL);
  });

  it('stores what version 3 has as it is', async () => {
    const el = await mount(RICH);
    expect(el.getWorkbook()).toEqual(RICH);
  });

  it.each([
    ...CASES.map((c) => ({ ...c, start: INITIAL })),
    ...[...CASES.filter(({ name }) => !name.startsWith('set a cell format')), ...NEW_CASES].map((c) => ({ ...c, name: `version 3: ${c.name}`, start: RICH })),
  ])('$name', async ({ act, ops, start }) => {
    const el = await mount(start);
    const before = el.getWorkbook();
    await act(el);
    await el.updateComplete;
    const expected = el.getWorkbook();
    expect(expected).not.toEqual(before);
    const skipped: string[] = [];
    const actual = applyOperations(
      before,
      { id: 'c:1', ops, sequenced: ops.some(isSequenced), source: 'user', applied: true },
      { onSkip: (_op, reason) => skipped.push(reason) }
    );
    expect(skipped).toEqual([]);
    expect(actual).toEqual(expected);
    // Nothing was changed in place
    expect(before).toEqual(start);
  });

  it('applies a sequence of them as the grid does them in turn', async () => {
    const el = await mount();
    const ops: Operation[] = [];
    for (const index of [2, 7, 9, 12, 13]) {
      const { act, ops: more } = CASES[index];
      await act(el);
      ops.push(...more);
    }
    expect(applyOperations(INITIAL, { id: 'c:1', ops, sequenced: true, source: 'user', applied: true })).toEqual(el.getWorkbook());
  });
});
