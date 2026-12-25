// @vitest-environment jsdom
/**
 * Co-editing in the grid: what one grid emits (`operation`) and what another
 * does with it (`applyRemote()`).
 *
 * The round trip: every action on grid A emits transactions; applied to grid
 * B (through JSON, as over a wire), B must store what A stores, and so must
 * the headless `applyOperations()` replaying the same log from the start.
 */
import { afterEach, beforeEach, describe, expect, it } from 'vitest';
import type { CellData, GridData, OperationDetail } from '../types.js';
import type { Y11nSpreadsheet } from '../y11n-spreadsheet.js';
import '../y11n-spreadsheet.js';
import type { Workbook } from '../engine/workbook.js';
import { applyOperations } from '../collab/apply.js';
import type { Operation, Transaction } from '../collab/operations.js';

import { range, withVersion3 } from './version-3.js';

const BOLD = { bold: true };

/** A workbook where every change has something to rewrite. The filter hides row 4 (Pad). */
const INITIAL: Workbook = {
  format: 'y11n-workbook',
  version: 1,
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
        '2:2': { rawValue: '=B3*2' },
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
      },
      frozenRows: 1,
      colWidths: { '1': 120, '3': 80 },
      filter: {
        range: { start: { row: 0, col: 0 }, end: { row: 4, col: 2 } },
        columns: [{ col: 0, values: ['Pen', 'Ink', 'Cap'] }],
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
      },
      conditionalFormats: [
        {
          id: 'cross',
          range: { start: { row: 0, col: 0 }, end: { row: 5, col: 0 } },
          condition: { type: 'formula', formula: '=A1>Main!$B$3' },
          format: { italic: true },
        },
      ],
    },
    { id: 'd', name: 'Data', rows: 10, cols: 3, cells: {}, local: true },
  ],
  names: [
    { name: 'Total', refersTo: '=Main!$B$2:$B$5', sheet: 'a' },
    { name: 'Rate', refersTo: '=0.19', sheet: 'b' },
    { name: 'Here', refersTo: '=A1:A3', sheet: 'b' },
  ],
};

/** The same with everything version 3 stores */
const RICH = withVersion3(INITIAL);

type Internals = {
  _selection: { moveTo(row: number, col: number, extend?: boolean): void };
  _handleNameSave(e: CustomEvent<{ name: string; refersTo: string; previous?: string; sheet?: string }>): void;
  _undo(): boolean;
  _redo(): boolean;
  _isEditing: boolean;
  _editValue: string;
  _editingCellKey: string | null;
  _modeAnnouncement: string;
  _pasteInProgress: boolean;
  _generationOf(id: number): number;
  _activeSheetId: number;
};
const internals = (el: Y11nSpreadsheet) => el as unknown as Internals;

/** The transactions a grid emitted, in order. */
const emitted = new WeakMap<Y11nSpreadsheet, OperationDetail[]>();

async function mount(workbook: Workbook = INITIAL, rows?: number): Promise<Y11nSpreadsheet> {
  const el = document.createElement('y11n-spreadsheet') as Y11nSpreadsheet;
  document.body.appendChild(el);
  await el.updateComplete;
  const wb = rows ? { ...workbook, sheets: workbook.sheets.map((s, i) => (i === 0 ? { ...s, rows } : s)) } : workbook;
  el.loadWorkbook(wb);
  await el.updateComplete;
  const log: OperationDetail[] = [];
  emitted.set(el, log);
  el.addEventListener('operation', (e) => log.push((e as CustomEvent<OperationDetail>).detail));
  return el;
}

/** Take what a grid emitted since the last call. */
function drain(el: Y11nSpreadsheet): Transaction[] {
  const log = emitted.get(el)!;
  return log.splice(0).map((d) => d.transaction);
}

const grid = (el: Y11nSpreadsheet) => el.shadowRoot!.querySelector('.ls-grid') as HTMLElement;
const editor = (el: Y11nSpreadsheet) => el.shadowRoot!.querySelector('#editor') as HTMLInputElement;

async function select(el: Y11nSpreadsheet, r1: number, c1: number, r2 = r1, c2 = c1): Promise<void> {
  internals(el)._selection.moveTo(r1, c1);
  internals(el)._selection.moveTo(r2, c2, true);
  el.requestUpdate();
  await el.updateComplete;
}

async function press(el: Y11nSpreadsheet, key: string, mods: KeyboardEventInit = {}): Promise<void> {
  grid(el).dispatchEvent(new KeyboardEvent('keydown', { key, bubbles: true, composed: true, ...mods }));
  await el.updateComplete;
}

/** Open the editor on a cell and type, without committing. */
async function startTyping(el: Y11nSpreadsheet, row: number, col: number, text: string): Promise<void> {
  await select(el, row, col);
  await press(el, 'F2');
  editor(el).value = text;
  editor(el).dispatchEvent(new Event('input', { bubbles: true }));
  await el.updateComplete;
}

async function commit(el: Y11nSpreadsheet): Promise<void> {
  editor(el).dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true, composed: true }));
  await el.updateComplete;
}

/** Type into a cell as a user does: F2, the text, Enter. */
async function enter(el: Y11nSpreadsheet, row: number, col: number, text: string): Promise<void> {
  await startTyping(el, row, col, text);
  await commit(el);
}

function gridData(entries: Record<string, string>): GridData {
  return new Map(Object.entries(entries).map(([key, rawValue]) => [key, { rawValue, displayValue: '', type: 'text' } as CellData]));
}

const raw = (el: Y11nSpreadsheet, sheet: string, key: string) => el.getSheetData(sheet).get(key)?.rawValue ?? '';

function setClipboard(text: string): void {
  Object.defineProperty(navigator, 'clipboard', {
    value: {
      readText: async () => text,
      read: async () => {
        throw new Error('no read()');
      },
      writeText: async () => {},
      write: async () => {},
    },
    configurable: true,
  });
}

const settle = () => new Promise((resolve) => setTimeout(resolve, 0));

/** A workbook without its filters, which are each viewer's own (never replicated). */
function withoutFilters(workbook: Workbook): Workbook {
  return { ...workbook, sheets: workbook.sheets.map(({ filter: _filter, tableFilters: _tables, ...sheet }) => sheet) };
}

/**
 * Apply what A emitted to B, as received over a wire, and check that A, B
 * and `applyOperations()` over the whole log store the same workbook. The
 * filters too, unless `filters` is false: a remote change moves them as a
 * local one does, but an undo restores A's exactly where a replayed change
 * cannot (an undone deletion of rows its range ended in).
 */
async function roundTrip(a: Y11nSpreadsheet, b: Y11nSpreadsheet, log: Transaction[], filters = true, start = INITIAL): Promise<Transaction[]> {
  await settle();
  await a.updateComplete;
  const txs = drain(a);
  const skipped: string[] = [];
  for (const tx of txs) {
    b.applyRemote(JSON.parse(JSON.stringify(tx)) as Transaction, { onSkip: (_op, reason) => skipped.push(reason) });
  }
  log.push(...txs);
  await b.updateComplete;
  expect(skipped).toEqual([]);
  const strip = filters ? (w: Workbook) => w : withoutFilters;
  const expected = strip(a.getWorkbook());
  expect(strip(b.getWorkbook())).toEqual(expected);
  const replaySkips: string[] = [];
  expect(strip(applyOperations(start, log, { onSkip: (_op, reason) => replaySkips.push(reason) }))).toEqual(expected);
  expect(replaySkips).toEqual([]);
  return txs;
}

interface Case {
  name: string;
  act: (el: Y11nSpreadsheet) => unknown;
  /** Whether undo/redo changes anything (sheet, name, meta and freeze changes are not undoable) */
  undoable?: boolean;
}

const CASES: Case[] = [
  { name: 'type a value', act: (el) => enter(el, 12, 2, 'hello') },
  { name: 'type 15% (a value and a format)', act: (el) => enter(el, 12, 3, '15%') },
  { name: 'type a formula over a formatted cell', act: (el) => enter(el, 4, 0, '=B2&"!"') },
  {
    name: 'paste',
    act: async (el) => {
      setClipboard('x\ty\n1\t=A1*3');
      await select(el, 13, 0);
      await el.paste();
    },
  },
  {
    name: 'fill down (values and formats)',
    act: async (el) => {
      await select(el, 4, 0, 6, 1);
      await press(el, 'd', { ctrlKey: true, code: 'KeyD' });
    },
  },
  {
    name: 'clear',
    act: async (el) => {
      await select(el, 1, 0, 2, 1);
      await press(el, 'Delete');
    },
  },
  {
    name: 'format and clear formats',
    act: async (el) => {
      await select(el, 1, 0, 2, 1);
      el.formatSelection({ bold: true, textColor: '#123456' });
      await select(el, 0, 0, 0, 1);
      el.clearSelectionFormat();
    },
  },
  {
    name: 'turn text into a list',
    act: async (el) => {
      await enter(el, 12, 4, 'Ann, Bob');
      await select(el, 12, 4);
      el.toggleLists();
    },
  },
  {
    name: 'insert rows above the selection',
    act: async (el) => {
      await select(el, 2, 0);
      el.insertRowsAtSelection('above');
    },
  },
  {
    name: 'delete a row (names, rules, the filter shrink; another sheet gets #REF!)',
    act: async (el) => {
      await select(el, 2, 0);
      el.deleteSelectedRows();
    },
  },
  {
    name: 'delete rows other sheets refer to (#REF!, undone exactly)',
    act: (el) => el.deleteRows(5, 2),
  },
  {
    name: 'insert columns (widths, rules move)',
    act: async (el) => {
      await select(el, 0, 1);
      el.insertColumnsAtSelection('left');
    },
  },
  {
    name: 'delete a column with a width and a rule on it',
    act: async (el) => {
      await select(el, 0, 3);
      el.deleteSelectedColumns();
    },
  },
  {
    name: 'insert rows on another sheet (cross-sheet formulas, names)',
    act: (el) => {
      el.activateSheet('Other sheet');
      el.insertRows(0, 2);
    },
  },
  {
    name: 'sort with the filter on (hidden rows stay)',
    act: async (el) => {
      await select(el, 2, 1);
      el.sortSelection('descending');
    },
  },
  { name: 'sort by the API', act: (el) => el.sort({ start: { row: 1, col: 0 }, end: { row: 4, col: 2 } }, { col: 1 }) },
  {
    name: 'sort on another sheet (formulas shift with their rows)',
    act: (el) => {
      el.activateSheet('Other sheet');
      el.sort({ start: { row: 0, col: 0 }, end: { row: 5, col: 1 } }, { col: 0, direction: 'descending' });
    },
  },
  { name: 'set and reset column widths', act: (el) => el.setColumnWidths({ 0: 50, 1: null, 5: 200 }) },
  { name: 'freeze panes', act: (el) => el.freezePanesAsUser(2, 1), undoable: false },
  { name: 'unfreeze panes', act: (el) => el.unfreezePanes(), undoable: false },
  {
    name: 'add, move and remove conditional formats',
    act: (el) => {
      el.addConditionalFormat({
        id: 'neg',
        range: { start: { row: 1, col: 1 }, end: { row: 9, col: 1 } },
        condition: { type: 'cellValue', operator: 'lessThan', value: 0 },
        format: { textColor: '#9c0006' },
      });
      el.moveConditionalFormat('dcol', 0);
      el.removeConditionalFormat('big');
    },
  },
  {
    name: 'add a sheet with cells and meta',
    act: (el) => el.addSheet('New', { id: 'n1', index: 1, rows: 5, cols: 3, data: gridData({ '0:0': '1', '1:1': '=Main!B2' }), meta: { kind: 'copy' } }),
    undoable: false,
  },
  {
    name: 'add a local sheet (no cells go out)',
    act: (el) => el.addSheet('Rows', { id: 'l1', local: true, data: gridData({ '0:0': 'private' }), meta: { source: 'stock' } }),
    undoable: false,
  },
  { name: 'rename a sheet', act: (el) => el.renameSheet('Other sheet', 'Ref'), undoable: false },
  { name: 'move a sheet', act: (el) => el.moveSheet('Main', 2), undoable: false },
  { name: 'remove a sheet', act: (el) => el.removeSheet('Other sheet'), undoable: false },
  { name: 'define a name', act: (el) => el.defineName('Tax', '0.2', 'Other sheet'), undoable: false },
  { name: 'redefine a name', act: (el) => el.defineName('rate', '=0.2'), undoable: false },
  { name: 'remove a name', act: (el) => el.removeName('Rate'), undoable: false },
  {
    name: 'rename a name in the name manager',
    act: (el) =>
      internals(el)._handleNameSave(
        new CustomEvent('name-save', { detail: { name: 'Grand', refersTo: '=Main!$B$2:$B$5', previous: 'Total', sheet: 'Main' } })
      ),
    undoable: false,
  },
  {
    name: 'rename and redefine a name at once',
    act: (el) =>
      internals(el)._handleNameSave(
        new CustomEvent('name-save', { detail: { name: 'Sum', refersTo: '=Main!$B$2:$B$3', previous: 'Total', sheet: 'Other sheet' } })
      ),
    undoable: false,
  },
  {
    name: 'edit a name in place in the name manager (it moves last)',
    act: (el) =>
      internals(el)._handleNameSave(
        new CustomEvent('name-save', { detail: { name: 'Total', refersTo: '=Main!$B$2:$B$4', previous: 'Total', sheet: 'Main' } })
      ),
    undoable: false,
  },
  {
    name: 'replace all names',
    act: (el) => el.setNames([{ name: 'Here', refersTo: '=B1', sheet: 'Main' }, { name: 'New', refersTo: '=1' }]),
    undoable: false,
  },
  {
    name: 'set sheet meta, by id and by name',
    act: (el) => {
      el.setSheetMeta('a', { binding: 'stock' });
      el.setSheetMeta('Other sheet', { kind: 'notes' });
      el.setSheetMeta('d', null);
    },
    undoable: false,
  },
];

const LINE = { style: 'thin' as const };

/** Changes of what version 3 stores, on `RICH` */
const NEW_CASES: Case[] = [
  { name: 'set row heights, and let one fit again', act: (el) => el.setRowHeights({ 0: 50, 2: null, 9: 80 }) },
  { name: 'hide rows beside hidden ones', act: (el) => el.hideRows(8, 2) },
  { name: 'hide the row of the active cell', act: (el) => el.hideRows(0) },
  { name: 'show some rows', act: (el) => el.unhideRows(7, 5) },
  { name: 'hide columns', act: (el) => el.hideColumns(0, 2) },
  { name: 'show all columns', act: (el) => el.unhideColumns() },
  { name: 'set default sizes', act: (el) => el.setDefaultSizes({ rowHeight: null, colWidth: 130 }) },
  { name: 'write borders beside a format', act: (el) => el.setCellFormat('0:0', { borders: { bottom: LINE } }) },
  { name: 'clear a format with borders', act: (el) => el.clearCellFormat('1:1') },
  {
    name: 'draw borders round a range',
    act: async (el) => {
      await select(el, 1, 0, 4, 2);
      el.setSelectionBorders('outline', LINE);
    },
  },
  {
    name: 'sort around rows hidden by hand',
    act: (el) => {
      el.hideRows(2);
      el.sort(range(1, 0, 4, 2), { col: 1, direction: 'descending' });
    },
  },
  { name: 'delete rows with heights, some hidden, a comment on one', act: (el) => el.deleteRows(2, 6) },
  { name: 'delete the hidden column and its neighbour', act: (el) => el.deleteColumns(2, 2) },
  {
    name: 'clear cells, hidden ones too',
    act: async (el) => {
      await select(el, 5, 0, 8, 2);
      await press(el, 'Delete');
    },
  },
];

/** A table on its own cells, so the cases above stay as they are. */
async function withTable(el: Y11nSpreadsheet): Promise<string> {
  el.addSheet('Towns', {
    id: 'towns',
    rows: 12,
    cols: 6,
    data: gridData({ '0:0': 'City', '0:1': 'Sold', '0:2': 'Twice', '1:0': 'Bursa', '1:1': '4', '1:2': '=B2*2', '2:0': 'Ankara', '2:1': '6', '2:2': '=B3*2', '8:0': '=SUM(Towns[Sold])' }),
  });
  el.activateSheet('Towns');
  return el.addTable({ start: { row: 0, col: 0 }, end: { row: 2, col: 2 } }, { name: 'Towns' });
}

const TABLE_CASES: Case[] = [
  { name: 'create a table', act: () => undefined },
  { name: 'grow by typing below (cells and table)', act: (el) => enter(el, 3, 1, '9') },
  { name: 'grow by typing beside, a formula fills the column', act: (el) => enter(el, 1, 3, '=[@Sold]+1') },
  { name: 'rename a column by its header', act: (el) => enter(el, 0, 1, 'Net') },
  { name: 'rename a table', act: (el) => el.updateTable(el.getTables()[0].id, { name: 'Cities' }) },
  { name: 'totals', act: (el) => el.updateTable(el.getTables()[0].id, { totalsRow: true, totals: { Sold: 'max' } }) },
  { name: 'restyle', act: (el) => el.updateTable(el.getTables()[0].id, { style: { name: 'green', bandedColumns: true } }) },
  { name: 'convert to a range', act: (el) => el.removeTable(el.getTables()[0].id) },
  {
    name: 'add a row above the totals',
    act: async (el) => {
      el.updateTable(el.getTables()[0].id, { totalsRow: true });
      await select(el, 1, 0);
      el.addTableRow();
    },
  },
  {
    name: 'insert a row and a column in it, sort it, delete a column',
    act: async (el) => {
      await select(el, 2, 1);
      el.insertRowsAtSelection('above');
      el.insertColumnsAtSelection('left');
      await enter(el, 2, 2, '5');
      await select(el, 1, 2);
      el.sortSelection('descending');
      await select(el, 0, 0);
      el.deleteSelectedColumns();
    },
  },
  { name: 'delete it with its rows', act: (el) => el.deleteRows(0, 4) },
];

describe('the round trip with tables', () => {
  afterEach(() => {
    document.body.innerHTML = '';
  });

  it.each(TABLE_CASES)('$name, and its undo and redo', async ({ act }) => {
    const a = await mount();
    const b = await mount();
    const log: Transaction[] = [];
    await withTable(a);
    await roundTrip(a, b, log);
    await act(a);
    await roundTrip(a, b, log);
    const after = a.getWorkbook();
    let steps = 0;
    while (internals(a)._undo()) {
      await roundTrip(a, b, log, false);
      steps++;
    }
    expect(a.getTables('Towns')).toEqual([]);
    for (let i = 0; i < steps; i++) expect(internals(a)._redo()).toBe(true);
    await roundTrip(a, b, log, false);
    expect(withoutFilters(a.getWorkbook())).toEqual(withoutFilters(after));
    expect(b.canUndo).toBe(false);
  });
});

const at = (r1: number, c1: number, r2: number, c2: number) => ({ start: { row: r1, col: c1 }, end: { row: r2, col: c2 } });

const OBJECT_CASES: Case[] = [
  { name: 'add a chart', act: (el) => el.addChart({ type: 'line', source: 'Towns!A1:B3' }) },
  {
    name: 'change, move and remove charts',
    act: (el) => {
      const [first, second] = [el.addChart({ source: 'Towns' }), el.addChart({ type: 'pie', source: 'A1:B3' })];
      el.updateChart(first, { title: 'Sold', stacking: 'percent', series: [{ color: '#336699', trendline: true }] });
      el.updateChart(second, { cell: { row: 6, col: 1 }, width: 300 });
      el.removeChart(first);
    },
  },
  {
    name: 'a chart follows rows, columns and names',
    act: (el) => {
      el.addChart({ source: 'Towns!$A$1:$B$3', cell: { row: 5, col: 2 } });
      el.addChart({ source: 'Towns[Sold]', cell: { row: 1, col: 4 } });
      el.insertRows(1, 2);
      el.deleteColumns(2, 1);
      el.renameSheet('Towns', 'Cities');
      el.updateTable(el.getTables()[0].id, { name: 'Places' });
    },
  },
  {
    name: 'add sparklines, over others, and remove some',
    act: (el) => {
      el.addSparklines({ range: at(1, 4, 2, 5), source: 'B2:C2' });
      el.addSparklines({ range: at(2, 5, 3, 5), source: 'B3:C3', type: 'winLoss' });
      el.removeSparklines(at(1, 4, 1, 4));
      el.insertColumns(0, 1);
    },
  },
  {
    name: 'insert, change and move a pivot table',
    act: (el) => {
      const { sheet, cell } = el.insertPivotTable({ source: 'Towns', rows: [{ field: 'City' }], values: [{ field: 'Sold', summary: 'sum' }] }, { sheet: 'Towns', cell: { row: 5, col: 3 } });
      el.updatePivotTable(cell, { source: 'Towns', rows: [{ field: 'City' }], values: [{ field: 'Sold', summary: 'max' }] }, { sheet });
      el.insertRows(4, 1);
    },
  },
  {
    name: 'add, change, move and remove slicers, and choose in one of a pivot table',
    act: (el) => {
      const first = el.addSlicer({ table: 'Towns', field: 'City' });
      el.updateSlicer(first, { title: 'Where', columns: 2, cell: { row: 6, col: 1 } });
      const { cell } = el.insertPivotTable({ source: 'Towns', rows: [{ field: 'City' }], values: [{ field: 'Sold', summary: 'sum' }] }, { sheet: 'Towns', cell: { row: 5, col: 3 }, name: 'Totals' });
      const second = el.addSlicer({ pivot: 'Totals', field: 'City', cell });
      el.setSlicerSelection(second, ['Bursa']);
      el.insertColumns(0, 1);
      el.removeSlicer(first);
    },
  },
  {
    name: 'add, change, show and remove scenarios, which follow rows and names',
    act: (el) => {
      const id = el.addScenario({ name: 'Best', cells: [{ cell: { row: 7, col: 1 }, value: '9' }, { cell: { row: 8, col: 1 }, value: '=Towns!B3*2' }] });
      el.updateScenario(id, { name: 'Good', comment: 'If all goes well' });
      el.insertRows(1, 1);
      el.renameSheet('Towns', 'Cities');
      el.showScenario(id);
      el.removeScenario(el.addScenario({ name: 'Worst', cells: [{ cell: { row: 7, col: 1 }, value: '1' }] }));
    },
  },
  {
    name: 'store, change and paste validation rules, which follow rows, sorts and names',
    act: async (el) => {
      const id = el.addValidation({ ranges: [at(1, 1, 5, 1)], type: 'whole', operator: 'lessThan', formula1: '=Towns!C2*9', prompt: { text: 'Sold' } });
      el.addValidation({ ranges: [at(3, 1, 3, 2)], type: 'list', formula1: '=Towns[City]' });
      el.updateValidation(id, { error: { style: 'warning' } });
      setClipboard('');
      const { clipboard } = navigator;
      let text = '';
      Object.assign(clipboard, { writeText: async (t: string) => void (text = t), readText: async () => text });
      internals(el)._selection.moveTo(1, 1);
      await el.copy();
      internals(el)._selection.moveTo(7, 3);
      await el.paste();
      el.insertRows(2, 1);
      el.renameSheet('Towns', 'Cities');
      el.clearValidation(at(2, 1, 2, 1));
      el.removeValidation(el.addValidation({ ranges: [at(9, 0, 9, 0)], type: 'any', prompt: { text: 'x' } }));
    },
  },
  {
    name: 'write, edit, resolve, cut and copy comments, which follow rows and columns',
    act: async (el) => {
      el.currentUser = { id: 'u1', name: 'Ann' };
      const id = el.addComment({ row: 2, col: 1 }, 'Is this right?');
      const reply = el.replyToComment(id, 'Yes')!;
      el.updateComment(reply, 'No');
      el.resolveComment(id);
      el.insertRows(1, 1);
      el.insertColumns(0, 1);
      setClipboard('');
      let text = '';
      Object.assign(navigator.clipboard, { writeText: async (t: string) => void (text = t), readText: async () => text });
      const { _selection } = internals(el);
      _selection.moveTo(3, 2);
      await el.copy();
      _selection.moveTo(8, 1);
      await el.paste();
      _selection.moveTo(8, 1);
      await el.cut();
      _selection.moveTo(9, 3);
      await el.paste();
      el.removeComment(reply);
    },
  },
  {
    name: 'merge, fill, cut and take merged cells apart, which follow rows and columns',
    act: async (el) => {
      await enter(el, 7, 0, '');
      await enter(el, 7, 1, 'Title');
      await enter(el, 8, 0, 'x');
      el.mergeCells(at(7, 0, 8, 1), 'center');
      el.mergeCells(at(10, 0, 11, 1), 'across');
      el.insertRows(8, 1);
      el.insertColumns(1, 1);
      setClipboard('');
      let text = '';
      Object.assign(navigator.clipboard, { writeText: async (t: string) => void (text = t), readText: async () => text });
      const { _selection } = internals(el);
      _selection.moveTo(7, 0);
      await el.copy();
      _selection.moveTo(13, 0);
      await el.paste();
      _selection.moveTo(13, 0);
      await el.cut();
      _selection.moveTo(14, 0);
      await el.paste();
      el.deleteRows(9, 1);
      el.unmergeCells(at(7, 0, 7, 0));
    },
  },
  {
    name: 'sort rows with comments, which go with them',
    act: async (el) => {
      await enter(el, 9, 0, '1');
      await enter(el, 10, 0, '3');
      await enter(el, 11, 0, '2');
      el.replyToComment(el.addComment({ row: 10, col: 0 }, 'Largest'), 'Yes');
      el.addComment({ row: 9, col: 1 }, 'Beside the smallest');
      el.sort(at(9, 0, 11, 1), { col: 0, direction: 'descending' });
      const cells = el.getComments().filter((c) => c.cell.row >= 9).map((c) => `${c.text} ${c.cell.row}:${c.cell.col}`).sort();
      expect(cells).toEqual(['Beside the smallest 11:1', 'Largest 9:0', 'Yes 9:0']);
    },
  },
  {
    name: 'insert a data table and keep a goal',
    act: (el) => {
      el.showScenario(el.addScenario({ name: 'Start', cells: [{ cell: { row: 6, col: 0 }, value: '4' }, { cell: { row: 6, col: 1 }, value: '=A7*2' }, { cell: { row: 7, col: 0 }, value: '5' }] }));
      el.insertDataTable(at(6, 0, 7, 1), { col: { row: 9, col: 0 } });
      el.goalSeek({ cell: { row: 6, col: 1 }, value: 20, changing: { row: 6, col: 0 }, apply: true });
    },
  },
];

describe('the round trip with pivot tables, charts and sparklines', () => {
  afterEach(() => {
    document.body.innerHTML = '';
  });

  it.each(OBJECT_CASES)('$name, and its undo and redo', async ({ act }) => {
    const a = await mount();
    const b = await mount();
    const log: Transaction[] = [];
    await withTable(a);
    await roundTrip(a, b, log);
    const before = withoutFilters(a.getWorkbook());
    const history = (a as unknown as { _undoStack: unknown[] })._undoStack;
    const from = history.length;
    await act(a);
    await roundTrip(a, b, log);
    const after = withoutFilters(a.getWorkbook());
    const steps = history.length - from;
    expect(steps).toBeGreaterThan(0);
    for (let i = 0; i < steps; i++) expect(internals(a)._undo()).toBe(true);
    await roundTrip(a, b, log, false);
    // A renamed sheet stays renamed
    expect(JSON.parse(JSON.stringify(withoutFilters(a.getWorkbook())).replaceAll('Cities', 'Towns'))).toEqual(before);
    for (let i = 0; i < steps; i++) expect(internals(a)._redo()).toBe(true);
    await roundTrip(a, b, log, false);
    expect(withoutFilters(a.getWorkbook())).toEqual(after);
  });
});

describe('the round trip: A emits, B applies, both store the same', () => {
  afterEach(() => {
    document.body.innerHTML = '';
  });

  it.each(CASES)('$name, and its undo and redo', async ({ act, undoable = true }) => {
    const a = await mount();
    const b = await mount();
    const log: Transaction[] = [];
    const before = a.getWorkbook();
    await act(a);
    const txs = await roundTrip(a, b, log);
    expect(txs.length).toBeGreaterThan(0);
    expect(a.getWorkbook()).not.toEqual(before);
    for (const tx of txs) expect(tx.source === 'user' || tx.source === 'programmatic').toBe(true);

    expect(internals(a)._undo()).toBe(undoable);
    const undone = await roundTrip(a, b, log);
    if (undoable) expect(undone.map((t) => t.source)).toEqual(['undo']);
    expect(internals(a)._redo()).toBe(undoable);
    const redone = await roundTrip(a, b, log);
    if (undoable) expect(redone.map((t) => t.source)).toEqual(['redo']);
    // B recorded nothing it could undo
    expect(b.canUndo).toBe(false);
  });

  it.each([...CASES, ...NEW_CASES])('version 3: $name, and its undo and redo', async ({ act, undoable = true }) => {
    const a = await mount(RICH);
    const b = await mount(RICH);
    const log: Transaction[] = [];
    const before = withoutFilters(a.getWorkbook());
    await act(a);
    await roundTrip(a, b, log, true, RICH);
    const after = withoutFilters(a.getWorkbook());
    expect(after).not.toEqual(before);
    if (!undoable) return;
    let steps = 0;
    while (internals(a)._undo()) {
      steps++;
      await roundTrip(a, b, log, false, RICH);
    }
    expect(steps).toBeGreaterThan(0);
    expect(withoutFilters(a.getWorkbook())).toEqual(before);
    for (let i = 0; i < steps; i++) expect(internals(a)._redo()).toBe(true);
    await roundTrip(a, b, log, false, RICH);
    expect(withoutFilters(a.getWorkbook())).toEqual(after);
    expect(b.canUndo).toBe(false);
  });

  it('applies a session of many changes in turn', async () => {
    const a = await mount();
    const b = await mount();
    const log: Transaction[] = [];
    const session = [
      'type a value',
      'type 15% (a value and a format)',
      'insert rows above the selection',
      'sort with the filter on (hidden rows stay)',
      'insert columns (widths, rules move)',
      'set and reset column widths',
      'add, move and remove conditional formats',
      'define a name',
      'rename a sheet',
      'rename a name in the name manager',
      'delete rows other sheets refer to (#REF!, undone exactly)',
    ];
    for (const name of session) {
      await CASES.find((c) => c.name === name)!.act(a);
      await roundTrip(a, b, log);
    }
    while (internals(a)._undo()) await roundTrip(a, b, log, false);
    while (internals(a)._redo()) await roundTrip(a, b, log, false);
  });
});

describe('what is emitted', () => {
  afterEach(() => {
    document.body.innerHTML = '';
  });

  it('gives each transaction an id of the client id and a counter', async () => {
    const a = await mount();
    a.setCellFormat('0:5', BOLD);
    a.insertRows(0);
    const [first, second] = drain(a);
    expect(first.id).toBe(`${a.clientId}:1`);
    expect(second.id).toBe(`${a.clientId}:2`);
    expect(a.clientId).toMatch(/^[A-Za-z0-9_-]{1,64}$/);
    expect(first.sequenced).toBe(false);
    expect(second.sequenced).toBe(true);
    expect(first.applied && second.applied).toBe(true);
  });

  it('writes a value and a format as separate fields, and the inverse puts back what was there', async () => {
    const a = await mount();
    await enter(a, 12, 3, '15%');
    const [detail] = emitted.get(a)!;
    expect(detail.transaction.ops).toEqual([
      { type: 'setCells', sheet: 'a', cells: [{ key: '12:3', value: '0.15', format: { numberFormat: { type: 'percent', decimals: 0 } } }] },
    ]);
    expect(detail.transaction.source).toBe('user');
    expect(detail.inverse).toEqual([{ type: 'setCells', sheet: 'a', cells: [{ key: '12:3', value: '', format: null }] }]);
  });

  it('emits a sort as the permutation, and its undo as the way back', async () => {
    const a = await mount();
    a.sort({ start: { row: 1, col: 0 }, end: { row: 4, col: 2 } }, { col: 1, direction: 'descending' });
    internals(a)._undo();
    const [sort, undo] = drain(a);
    // Row 4 (Pad) is hidden by the filter and stays: 30 (row 3), 25 (row 5), 12 (row 2)
    expect(sort.ops[0]).toMatchObject({ type: 'sort', sheet: 'a', targets: [1, 2, 4], order: [2, 4, 1] });
    expect(undo.ops[0]).toMatchObject({ type: 'sort', targets: [1, 2, 4], order: [4, 1, 2] });
    expect(undo.source).toBe('undo');
  });

  it('emits a width reset as null', async () => {
    const a = await mount();
    a.setColumnWidth(1, null);
    expect(drain(a)[0].ops).toEqual([{ type: 'setColumnWidths', sheet: 'a', columns: [{ col: 1, width: null }] }]);
  });

  it('carries an inverse only for last-writer-wins transactions', async () => {
    const a = await mount();
    a.setColumnWidth(0, 90);
    a.insertRows(0);
    const [widths, rows] = emitted.get(a)!;
    expect(widths.inverse).toEqual([{ type: 'setColumnWidths', sheet: 'a', columns: [{ col: 0, width: null }] }]);
    expect(rows.inverse).toBeUndefined();
  });

  it('emits nothing for loads, protection, the filter, local sheets or remote changes', async () => {
    const a = await mount();
    const b = await mount();
    a.setData(gridData({ '0:0': 'loaded' }));
    a.setSheetData('Other sheet', gridData({ '0:0': '1' }));
    a.setSheetsData({ 'Other sheet': gridData({ '0:0': '2' }) });
    a.replaceSheetData('d', gridData({ '0:0': '3' }));
    a.loadWorkbook(INITIAL);
    a.setSheetProtection('Main', { allowFilter: true });
    a.setCellsUnlocked({ start: { row: 0, col: 0 }, end: { row: 1, col: 1 } }, true);
    a.setSheetProtection('Main', null);
    a.structureProtected = true;
    a.structureProtected = false;
    a.setFilter({ start: { row: 0, col: 0 }, end: { row: 4, col: 2 } }, [{ col: 0, values: ['Pen'] }]);
    a.removeFilter();
    a.activateSheet('Other sheet');
    a.activateSheet('Main');
    // A local sheet's content
    a.activateSheet('Data');
    await enter(a, 0, 0, 'mine');
    a.insertRows(0);
    a.setColumnWidth(0, 99);
    a.freezePanes(1, 0);
    a.addConditionalFormat({ range: { start: { row: 0, col: 0 }, end: { row: 1, col: 0 } }, condition: { type: 'blanks' } });
    a.sort({ start: { row: 0, col: 0 }, end: { row: 2, col: 0 } }, { col: 0 });
    internals(a)._undo();
    await a.updateComplete;
    expect(drain(a)).toEqual([]);

    // Applying a remote transaction emits nothing either
    a.activateSheet('Main');
    b.insertRows(0);
    b.setCellFormat('0:0', BOLD);
    for (const tx of drain(b)) a.applyRemote(tx);
    await a.updateComplete;
    expect(drain(a)).toEqual([]);
  });

  it('emits sheet changes of a local sheet, without its cells', async () => {
    const a = await mount();
    a.renameSheet('Data', 'Stock');
    a.setSheetMeta('d', { query: 'all' });
    expect(drain(a).flatMap((t) => t.ops)).toEqual([
      { type: 'renameSheet', sheet: 'd', name: 'Stock' },
      { type: 'setSheetMeta', sheet: 'd', meta: { query: 'all' } },
    ]);
  });

  it('fires the operation before the legacy events of the same change', async () => {
    const a = await mount();
    const order: string[] = [];
    a.addEventListener('operation', () => order.push('operation'));
    a.addEventListener('structure-change', () => order.push('structure-change'));
    a.addEventListener('data-change', () => order.push('data-change'));
    a.insertRows(0);
    expect(order).toEqual(['operation', 'data-change', 'structure-change']);
  });
});

describe('applyRemote()', () => {
  afterEach(() => {
    document.body.innerHTML = '';
  });

  /** A transaction made on another grid (not yet emitting anything relevant to this test). */
  async function remote(act: (el: Y11nSpreadsheet) => unknown): Promise<Transaction[]> {
    const other = await mount();
    await act(other);
    await other.updateComplete;
    const txs = drain(other);
    other.remove();
    return txs;
  }

  it('records nothing for undo, and bypasses read-only, protection and validation', async () => {
    const b = await mount();
    b.readOnly = true;
    b.setSheetProtection('Main', {});
    b.validateCell = () => 'never';
    const txs = await remote(async (el) => {
      await enter(el, 1, 0, 'Pencil');
      el.insertRows(0);
    });
    for (const tx of txs) b.applyRemote(tx);
    await b.updateComplete;
    expect(raw(b, 'Main', '2:0')).toBe('Pencil');
    expect(b.canUndo).toBe(false);
  });

  it('fires the legacy events with source remote', async () => {
    const b = await mount();
    const sources: string[] = [];
    for (const type of ['data-change', 'structure-change', 'column-resize', 'names-change', 'sheets-change', 'conditional-format-change', 'freeze-change']) {
      b.addEventListener(type, (e) => sources.push(`${type}:${(e as CustomEvent<{ source: string }>).detail.source}`));
    }
    const txs = await remote((el) => {
      el.setCellFormat('0:5', BOLD);
      el.insertRows(0);
      el.setColumnWidth(0, 70);
      el.defineName('X', '=1');
      el.addSheet('S2');
      el.clearConditionalFormats();
      el.freezePanes(3, 0);
    });
    for (const tx of txs) b.applyRemote(tx);
    expect(sources.every((s) => s.endsWith(':remote'))).toBe(true);
    expect(sources.map((s) => s.split(':')[0])).toEqual(
      expect.arrayContaining(['data-change', 'structure-change', 'column-resize', 'names-change', 'sheets-change', 'conditional-format-change', 'freeze-change'])
    );
  });

  it('leaves the focus on a control outside the grid', async () => {
    const b = await mount();
    const txs = await remote(async (el) => {
      el.insertRows(0, 3);
      await enter(el, 0, 0, 'x');
    });
    const outside = document.createElement('input');
    document.body.appendChild(outside);
    outside.focus();
    for (const tx of txs) b.applyRemote(tx);
    await b.updateComplete;
    await settle();
    expect(document.activeElement).toBe(outside);
  });

  it('moves the selection, and the focus it had, with the cells through a remote row change', async () => {
    const b = await mount();
    const txs = await remote((el) => el.insertRows(2, 2));
    const deleted = await remote((el) => el.deleteRows(6, 3));
    await select(b, 5, 1);
    b.focus();
    await b.updateComplete;
    for (const tx of txs) b.applyRemote(tx);
    await b.updateComplete;
    await settle();
    expect(b.getSelection().activeCell).toEqual({ row: 7, col: 1 });
    const focused = b.shadowRoot!.activeElement as HTMLElement;
    expect(focused?.dataset.row).toBe('7');

    // Deleted under it: to the row that took its place
    for (const tx of deleted) b.applyRemote(tx);
    expect(b.getSelection().activeCell).toEqual({ row: 6, col: 1 });
  });

  it('keeps an open edit through a remote write to its cell; the commit comes later and wins', async () => {
    const b = await mount();
    // Made first: the other grid takes the focus, which would end the edit
    const txs = await remote((el) => enter(el, 12, 2, 'theirs'));
    await startTyping(b, 12, 2, 'mine');
    for (const tx of txs) b.applyRemote(tx);
    await b.updateComplete;
    expect(raw(b, 'Main', '12:2')).toBe('theirs');
    expect(internals(b)._isEditing).toBe(true);
    expect(internals(b)._editValue).toBe('mine');
    drain(b);
    await commit(b);
    expect(raw(b, 'Main', '12:2')).toBe('mine');
    expect(drain(b)[0].ops).toEqual([{ type: 'setCells', sheet: 'a', cells: [{ key: '12:2', value: 'mine' }] }]);
  });

  it('moves an open edit with its cell, and cancels it when its row is deleted', async () => {
    const b = await mount();
    const insert = await remote((el) => el.insertRows(0, 2));
    const remove = await remote((el) => el.deleteRows(13, 1));
    await startTyping(b, 12, 2, 'mine');
    for (const tx of insert) b.applyRemote(tx);
    await b.updateComplete;
    expect(internals(b)._editingCellKey).toBe('14:2');
    await commit(b);
    expect(raw(b, 'Main', '14:2')).toBe('mine');

    await startTyping(b, 13, 1, 'lost');
    for (const tx of remove) b.applyRemote(tx, { author: 'Ana' });
    await b.updateComplete;
    expect(internals(b)._isEditing).toBe(false);
    expect(internals(b)._modeAnnouncement).toBe('Edit of B14 cancelled: Ana deleted row 14. What you type is ignored until you press an arrow key, Enter, F2 or Escape');
    expect(raw(b, 'Main', '13:1')).toBe('');
  });

  it('cancels an edit on a sheet a co-editor deletes', async () => {
    const b = await mount();
    const txs = await remote((el) => el.removeSheet('Other sheet'));
    b.activateSheet('Other sheet');
    await startTyping(b, 0, 1, 'lost');
    for (const tx of txs) b.applyRemote(tx, { author: 'Ana' });
    await b.updateComplete;
    expect(internals(b)._isEditing).toBe(false);
    expect(internals(b)._modeAnnouncement).toBe('Edit of B1 cancelled: Ana deleted the sheet Other sheet. What you type is ignored until you press an arrow key, Enter, F2 or Escape');
    expect(b.sheets).toEqual(['Main', 'Data']);
    expect(b.activeSheet).toBe('Data');
  });

  it('works on a sheet that is not shown, and formulas that read it follow', async () => {
    const b = await mount();
    const txs = await remote(async (el) => {
      el.activateSheet('Other sheet');
      await enter(el, 0, 0, '50');
      el.insertRows(0, 1);
      el.setColumnWidth(2, 140);
      el.freezePanes(1, 1);
    });
    const shown = internals(b)._activeSheetId;
    for (const tx of txs) b.applyRemote(tx);
    await b.updateComplete;
    expect(internals(b)._activeSheetId).toBe(shown);
    expect(raw(b, 'Other sheet', '1:0')).toBe('50');
    // Main!B8 is ='Other sheet'!A1*2, rewritten by the insertion to A2
    expect(raw(b, 'Main', '7:1')).toBe("='Other sheet'!A2*2");
    expect(b.getSheetData('Main').get('7:1')?.displayValue).toBe('100');
    const sheet = b.getWorkbook().sheets[1];
    expect(sheet.colWidths).toEqual({ '2': 140 });
    expect([sheet.frozenRows, sheet.frozenCols]).toEqual([1, 1]);
  });

  it('skips what does not fit, as applyOperations() does', async () => {
    const b = await mount();
    const reasons: string[] = [];
    const ops: Operation[] = [
      { type: 'setCells', sheet: 'zz', cells: [{ key: '0:0', value: 'x' }] },
      { type: 'setCells', sheet: 'a', cells: [{ key: '50:0', value: 'x' }, { key: '0:5', value: 'in' }] },
      { type: 'structure', sheet: 'a', axis: 'row', kind: 'delete', index: 0, count: 20 },
      { type: 'setCells', sheet: 'd', cells: [{ key: '0:0', value: 'not shared' }] },
      { type: 'renameSheet', sheet: 'b', name: 'Main' },
      { type: 'removeName', name: 'Nope' },
    ];
    const tx: Transaction = { id: 'c:1', ops, sequenced: true, source: 'user', applied: true };
    const before = b.getWorkbook();
    b.applyRemote(tx, { onSkip: (_op, reason) => reasons.push(reason) });
    const headless: string[] = [];
    expect(b.getWorkbook()).toEqual(applyOperations(before, tx, { onSkip: (_op, reason) => headless.push(reason) }));
    expect(reasons).toEqual(headless);
    expect(reasons).toHaveLength(6);
    expect(raw(b, 'Main', '0:5')).toBe('in');
    expect(raw(b, 'Data', '0:0')).toBe('');
  });

  it('refuses a malformed transaction without changing anything', async () => {
    const b = await mount();
    const before = b.getWorkbook();
    expect(() => b.applyRemote({ id: 'bad', ops: [{ type: 'nope' }] } as unknown as Transaction)).toThrow(/Invalid transaction/);
    expect(b.getWorkbook()).toEqual(before);
  });

  it('bumps the data generation for a row or column change, not for cell writes', async () => {
    const b = await mount();
    const id = internals(b)._activeSheetId;
    const generation = internals(b)._generationOf(id);
    for (const tx of await remote((el) => el.setCellFormat('0:5', BOLD))) b.applyRemote(tx);
    expect(internals(b)._generationOf(id)).toBe(generation);
    for (const tx of await remote((el) => el.insertColumns(0))) b.applyRemote(tx);
    expect(internals(b)._generationOf(id)).toBe(generation + 1);
  });

  it('queues transactions during a progressive fill and applies them after it', async () => {
    const b = await mount(INITIAL, 1200);
    await select(b, 11, 5);
    await enter(b, 11, 5, '1');
    await enter(b, 12, 5, '2');
    await select(b, 11, 5, 1110, 5);
    await press(b, 'd', { ctrlKey: true, altKey: true, code: 'KeyD' });
    expect(internals(b)._pasteInProgress).toBe(true);
    const tx: Transaction = {
      id: 'c:1',
      ops: [{ type: 'setCells', sheet: 'a', cells: [{ key: '1000:5', value: 'remote' }] }],
      sequenced: false,
      source: 'user',
      applied: true,
    };
    expect(b.applyRemote(tx)).toBe(false);
    for (let i = 0; i < 10 && internals(b)._pasteInProgress; i++) {
      await new Promise((r) => requestAnimationFrame(() => r(null)));
    }
    expect(internals(b)._pasteInProgress).toBe(false);
    expect(raw(b, 'Main', '1000:5')).toBe('remote');
    expect(raw(b, 'Main', '1100:5')).toBe('1090');
    // The fill was recorded
    internals(b)._undo();
    expect(raw(b, 'Main', '1100:5')).toBe('');
  });

  it('announces what concerns the user in a polite region, coalesced', async () => {
    const b = await mount();
    await select(b, 12, 2);
    const region = () => b.shadowRoot!.querySelector('[data-remote-announcements]')!.textContent!.trim();
    for (const tx of await remote((el) => enter(el, 12, 2, 'x'))) b.applyRemote(tx, { author: 'Ana' });
    await b.updateComplete;
    expect(region()).toBe('C13 changed by Ana');
    // Within the second: collected, then said together
    for (const tx of await remote((el) => el.insertRows(4, 2))) b.applyRemote(tx, { author: 'Ana' });
    for (const tx of await remote((el) => el.deleteColumns(5, 1))) b.applyRemote(tx, { author: 'Bo' });
    await b.updateComplete;
    expect(region()).toBe('C13 changed by Ana');
    await new Promise((r) => setTimeout(r, 1050));
    await b.updateComplete;
    expect(region()).toBe('Ana inserted 2 rows above row 5. Bo deleted column F');
  });
});

describe('replaceSheetData()', () => {
  beforeEach(() => {
    document.body.innerHTML = '';
  });

  it('replaces a sheet by id, incrementally, emitting nothing and keeping other history and the selection', async () => {
    const a = await mount();
    await enter(a, 12, 0, 'kept');
    await select(a, 3, 1);
    a.defineName('Stock', '=Data!A1:A3');
    await enter(a, 13, 0, '=SUM(Stock)');
    drain(a);
    const selection = a.getSelection();
    a.replaceSheetData('d', gridData({ '0:0': '1', '1:0': '2', '2:0': '=A1+A2' }));
    await a.updateComplete;
    expect(drain(a)).toEqual([]);
    expect(a.getSheetData('Main').get('13:0')?.displayValue).toBe('6');
    expect(a.getSelection()).toEqual(selection);
    expect(a.canUndo).toBe(true);
    // Only what differs is computed again
    a.replaceSheetData('d', gridData({ '0:0': '10', '1:0': '2', '2:0': '=A1+A2' }));
    expect(a.getSheetData('Data').get('2:0')?.displayValue).toBe('12');
    expect(a.getSheetData('Main').get('13:0')?.displayValue).toBe('24');
    expect(() => a.replaceSheetData('Data', new Map())).toThrow(RangeError);
    // Only a local sheet: a shared sheet's cells are the workbook's
    expect(() => a.replaceSheetData('b', new Map())).toThrow(TypeError);
    expect(raw(a, 'Other sheet', '0:0')).toBe('5');
  });

  /** Rows 1..n of column B, 100 each: the Data sheet as a host fetches it. */
  const column = (n: number) => gridData(Object.fromEntries(Array.from({ length: n }, (_, r) => [`${r}:1`, '100'])));
  const size = (el: Y11nSpreadsheet, id: string) => {
    const sheet = el.getWorkbook().sheets.find((s) => s.id === id)!;
    return { rows: sheet.rows, cols: sheet.cols };
  };

  it('grows a hidden sheet to its rows, so whole columns on other sheets read all of them', async () => {
    const a = await mount();
    await enter(a, 14, 0, '=SUM(Data!B:B)');
    await enter(a, 15, 0, '=COUNT(Data!B:B)');
    await select(a, 2, 2);
    drain(a);
    const selection = a.getSelection();
    a.replaceSheetData('d', column(25));
    await a.updateComplete;
    expect(size(a, 'd')).toEqual({ rows: 25, cols: 3 });
    expect(a.getSheetData('Main').get('14:0')?.displayValue).toBe('2500');
    expect(a.getSheetData('Main').get('15:0')?.displayValue).toBe('25');
    // Fewer rows: the sheet keeps its size unless it is given one
    a.replaceSheetData('d', column(12));
    expect(size(a, 'd')).toEqual({ rows: 25, cols: 3 });
    expect(a.getSheetData('Main').get('14:0')?.displayValue).toBe('1200');
    await enter(a, 19, 0, '=ROWS(Data!C:C)');
    await select(a, 2, 2);
    drain(a);
    expect(a.getSheetData('Main').get('19:0')?.displayValue).toBe('25');
    // Only the size changes for C: what reads it is computed again all the same
    a.replaceSheetData('d', gridData({ ...Object.fromEntries([...column(12)].map(([k, c]) => [k, c.rawValue])), '0:1': '50' }), { rows: 13 });
    expect(size(a, 'd')).toEqual({ rows: 13, cols: 3 });
    expect(a.getSheetData('Main').get('19:0')?.displayValue).toBe('13');
    expect(a.getSheetData('Main').get('14:0')?.displayValue).toBe('1150');
    a.replaceSheetData('d', column(12), { rows: 13, cols: 2 });
    expect(size(a, 'd')).toEqual({ rows: 13, cols: 2 });
    // Never smaller than the rows given: a cell is never outside its sheet
    a.replaceSheetData('d', column(20), { rows: 4 });
    expect(size(a, 'd')).toEqual({ rows: 20, cols: 2 });
    expect(a.getSheetData('Main').get('14:0')?.displayValue).toBe('2000');
    expect(drain(a)).toEqual([]);
    expect(a.getSelection()).toEqual(selection);
    expect(a.activeSheet).toBe('Main');
  });

  it('grows a local sheet to the cells loadWorkbook() is given for it', async () => {
    const a = await mount();
    const cells = Object.fromEntries([...column(18)].map(([k, c]) => [k, { rawValue: c.rawValue }]));
    const wb = a.getWorkbook();
    wb.sheets[0].cells['14:0'] = { rawValue: '=SUM(Data!B:B)' };
    a.loadWorkbook(wb, { sheetCells: { d: cells } });
    expect(size(a, 'd')).toEqual({ rows: 18, cols: 3 });
    expect(a.getSheetData('Main').get('14:0')?.displayValue).toBe('1800');
  });

  it('resizes the sheet shown, and clamps a hidden sheet’s selection to its new size', async () => {
    const a = await mount();
    await enter(a, 14, 0, '=SUM(Data!B:B)');
    a.activateSheet('Data');
    drain(a);
    a.replaceSheetData('d', column(30));
    await a.updateComplete;
    expect(a.rows).toBe(30);
    expect(a.getSheetData('Main').get('14:0')?.displayValue).toBe('3000');
    await select(a, 27, 1);
    a.activateSheet('Main');
    a.replaceSheetData('d', column(5), { rows: 6 });
    expect(size(a, 'd')).toEqual({ rows: 6, cols: 3 });
    expect(a.getSheetData('Main').get('14:0')?.displayValue).toBe('500');
    a.activateSheet('Data');
    await a.updateComplete;
    expect(a.rows).toBe(6);
    expect(a.getSelection().activeCell).toEqual({ row: 5, col: 1 });
    // The sheet shown, made smaller, keeps its selection inside it
    await select(a, 5, 2);
    a.replaceSheetData('d', column(2), { rows: 3, cols: 2 });
    expect(a.rows).toBe(3);
    expect(a.cols).toBe(2);
    expect(a.getSelection().activeCell).toEqual({ row: 2, col: 1 });
    expect(a.getSheetData('Main').get('14:0')?.displayValue).toBe('200');
    expect(drain(a)).toEqual([]);
  });

  it('does not stop a progressive fill on another sheet', async () => {
    const a = await mount(INITIAL, 1200);
    await enter(a, 11, 5, '1');
    await enter(a, 12, 5, '2');
    await select(a, 11, 5, 1110, 5);
    await press(a, 'd', { ctrlKey: true, altKey: true, code: 'KeyD' });
    expect(internals(a)._pasteInProgress).toBe(true);
    a.replaceSheetData('d', gridData({ '0:0': 'fresh' }));
    for (let i = 0; i < 10 && internals(a)._pasteInProgress; i++) {
      await new Promise((r) => requestAnimationFrame(() => r(null)));
    }
    expect(raw(a, 'Main', '1110:5')).toBe('1100');
    expect(raw(a, 'Data', '0:0')).toBe('fresh');
    internals(a)._undo();
    expect(raw(a, 'Main', '1110:5')).toBe('');
  });
});
