// @vitest-environment jsdom
/** Pivot tables in the grid: the dialog, what is said, details, undo, storage. */
import { afterEach, describe, expect, it } from 'vitest';
import type { BeforePivotChangeDetail } from '../types.js';
import type { PivotDraft, Y11nPivotDialog } from '../components/y11n-pivot-dialog.js';
import type { PivotModel } from '../pivot/model.js';
import type { Y11nSpreadsheet } from '../y11n-spreadsheet.js';
import { HeadlessWorkbook } from '../engine/headless.js';
import { cellEl, go, mount, openDialog, press, range, raw, said, shown, status, type } from './object-helpers.js';

const EUR = { type: 'currency', currencySymbol: '€', decimals: 0 } as const;
const ORDERS = {
  '0:0': 'Region', '0:1': 'Item', '0:2': 'Date', '0:3': 'Amount',
  ...Object.fromEntries(
    [
      ['North', 'Pen', '45000', '10'], ['North', 'Ink', '45400', '20'], ['South', 'Pen', '45001', '5'],
      ['South', 'Pen', '45401', '15'], ['North', 'Ink', '45002', '7'],
    ].flatMap(([region, item, date, amount], r) => [
      [`${r + 1}:0`, region],
      [`${r + 1}:1`, item],
      [`${r + 1}:2`, { rawValue: date, format: { numberFormat: { type: 'date', datePattern: 'YYYY-MM-DD' } } }],
      [`${r + 1}:3`, { rawValue: amount, format: { numberFormat: EUR } }],
    ])
  ),
};

const MODEL: PivotModel = {
  source: 'Orders',
  rows: [{ field: 'Region' }, { field: 'Item' }],
  columns: [{ field: 'Date', by: 'year', caption: 'Year' }],
  values: [{ field: 'Amount', summary: 'sum' }],
};

async function orders(): Promise<Y11nSpreadsheet> {
  const el = await mount(ORDERS as never);
  el.addTable(range(0, 0, 5, 3), { name: 'Orders' });
  await el.updateComplete;
  return el;
}

const dialog = (el: Y11nSpreadsheet) => openDialog<Y11nPivotDialog>(el, 'y11n-pivot-dialog');
const row = (el: Y11nSpreadsheet, r: number, from = 0, to = 7) => Array.from({ length: to - from + 1 }, (_, i) => shown(el, `${r}:${from + i}`));

async function choose(d: Y11nPivotDialog, selector: string, value: string): Promise<void> {
  const el = d.shadowRoot!.querySelector(selector) as HTMLSelectElement;
  expect(el, selector).not.toBeNull();
  el.value = value;
  el.dispatchEvent(new Event('change', { bubbles: true }));
  await d.updateComplete;
}

async function click(d: Y11nPivotDialog, selector: string): Promise<void> {
  (d.shadowRoot!.querySelector(selector) as HTMLElement).click();
  await d.updateComplete;
}

const dialogStatus = (d: Y11nPivotDialog) => d.shadowRoot!.querySelector('[role="status"]')!.textContent!.trim();

afterEach(() => {
  document.body.innerHTML = '';
});

describe('pivot tables in the grid', () => {
  it('inserts a formula on a new sheet, with the formats of the columns it is of', async () => {
    const el = await orders();
    const at = el.insertPivotTable(MODEL);
    await el.updateComplete;
    expect(at).toEqual({ sheet: 'Pivot', cell: { row: 0, col: 0 } });
    expect(el.activeSheet).toBe('Pivot');
    expect(raw(el, '0:0')).toBe(
      '=PIVOTBY(HSTACK(Orders[[#Headers],[#Data],[Region]],Orders[[#Headers],[#Data],[Item]]),VSTACK("Year",IF(ISBLANK(Orders[Date]),"",YEAR(Orders[Date]))),VSTACK("Sum of Amount",Orders[Amount]),SUM,3,2,,1)'
    );
    expect(row(el, 0, 0, 4)).toEqual(['', '', 'Year', '', '']);
    expect(row(el, 1, 0, 4)).toEqual(['', '', '2023', '2024', 'Total']);
    expect(row(el, 2, 0, 4)).toEqual(['Region', 'Item', 'Sum of Amount', 'Sum of Amount', 'Sum of Amount']);
    expect(row(el, 3, 0, 4)).toEqual(['North', 'Ink', '€7', '€20', '€27']);
    expect(row(el, 5, 0, 4)).toEqual(['North', '', '€17', '€20', '€37']);
    expect(row(el, 8, 0, 4)).toEqual(['Grand Total', '', '€22', '€35', '€57']);
    const [info] = el.getPivotTables();
    expect(info).toMatchObject({ sheet: 'Pivot', cell: { row: 0, col: 0 }, options: { name: 'PivotTable1', style: 'pivot', valueFormats: [EUR] } });
    expect(info.model).toMatchObject({ source: 'Orders', rows: MODEL.rows, columns: MODEL.columns, rowTotals: 'all', columnTotals: 'grand' });
    expect(el.getPivotTable({ row: 4, col: 3 })).toEqual(info);
    // A server shows the same
    const book = HeadlessWorkbook.load(el.getWorkbook());
    const sheet = book.sheets.find((s) => s.name === 'Pivot')!;
    for (const [key, cell] of el.getData()) expect(book.cell(sheet.id, key)?.display, key).toBe(cell.displayValue);
    const copy = await mount({});
    copy.loadWorkbook(JSON.parse(JSON.stringify(el.getWorkbook())));
    copy.activeSheet = 'Pivot';
    await copy.updateComplete;
    expect(row(copy, 8, 0, 4)).toEqual(['Grand Total', '', '€22', '€35', '€57']);
  });

  it('follows its data and is changed as one undo step', async () => {
    const el = await orders();
    el.insertPivotTable({ source: 'Orders', rows: [{ field: 'Date' }], values: [{ field: 'Amount', summary: 'average' }, { field: 'Amount', summary: 'shareOfSum' }] }, { cell: { row: 0, col: 5 } });
    expect(row(el, 1, 5)).toEqual(['2023-03-15', '€10', '17.5%']);
    await type(el, 1, 3, '53');
    expect(row(el, 1, 5)).toEqual(['2023-03-15', '€53', '53.0%']);
    el.undo();
    expect(el.updatePivotTable({ row: 2, col: 6 }, { source: 'orders', rows: [{ field: 'region' }], values: [{ field: 'amount', summary: 'sum' }], rowSort: { value: 0 } })).toBe(true);
    expect([1, 2, 3].map((r) => row(el, r, 5, 6))).toEqual([['South', '€20'], ['North', '€37'], ['Total', '€57']]);
    expect(shown(el, '4:5')).toBe('');
    expect(el.updatePivotTable({ row: 10, col: 0 }, MODEL)).toBe(false);
    expect(() => el.insertPivotTable({ ...MODEL, source: 'Nope' })).toThrow(/not a table/);
    expect(() => el.insertPivotTable({ ...MODEL, rows: [{ field: 'Nope' }] })).toThrow(/unknownField "Nope"/);
    expect(() => el.insertPivotTable(MODEL, { sheet: 'Nope', cell: { row: 0, col: 0 } })).toThrow(/no sheet/);
    const start = el.getWorkbook();
    el.updatePivotTable({ row: 0, col: 5 }, { source: 'Orders', rows: [{ field: 'Item' }], values: [{ field: 'Amount', summary: 'max' }] });
    const changed = el.getWorkbook();
    el.undo();
    expect(el.getWorkbook()).toEqual(start);
    expect(row(el, 1, 5, 6)).toEqual(['South', '€20']);
    el.redo();
    expect(el.getWorkbook()).toEqual(changed);
  });

  it('keeps rows without a date in a group of their own, not in 1899', async () => {
    const el = await orders();
    await type(el, 1, 2, '');
    el.insertPivotTable({ ...MODEL, rows: MODEL.columns!, columns: [] });
    await el.updateComplete;
    const labels = Array.from({ length: 5 }, (_, r) => shown(el, `${r}:0`));
    expect(labels).not.toContain('1899');
    expect(labels).toContain('2024');
  });

  it('GETPIVOTDATA finds the pivot table from any of its cells, also right after loading', async () => {
    const el = await mount({ '0:0': '=GROUPBY(D1:D3,E1:E3,SUM)', '0:3': 'a', '0:4': '1', '1:3': 'b', '1:4': '2', '2:3': 'a', '2:4': '4', '0:6': '=GETPIVOTDATA("SUM",A3)', '1:6': '=GETPIVOTDATA("SUM",A1)' });
    expect(shown(el, '1:6')).toBe('7');
    expect(shown(el, '0:6')).toBe('7');
    await type(el, 0, 4, '10');
    expect(shown(el, '0:6')).toBe('16');
  });

  it('says what is in the way when something is typed over its numbers', async () => {
    const el = await orders();
    el.insertPivotTable(MODEL);
    await el.updateComplete;
    await type(el, 3, 3, '5');
    expect(said(el)).toBe('Pivot table PivotTable1 can’t be shown: D4 is in its way. Undo, or clear that cell');
    expect(shown(el, '0:0')).toBe('#SPILL!');
  });

  it('replaces one that is in the same cell', async () => {
    const el = await orders();
    const before = el.getWorkbook();
    const cell = { row: 0, col: 5 };
    el.insertPivotTable(MODEL, { cell });
    el.insertPivotTable({ ...MODEL, columns: [] }, { cell, name: 'Second' });
    expect(el.getWorkbook().sheets[0].pivots).toMatchObject([{ name: 'Second' }]);
    while (el.canUndo && el.getWorkbook().sheets[0].pivots) el.undo();
    expect(el.getWorkbook()).toEqual(before);
  });

  it('shows the rows behind a number when a label is an error', async () => {
    const el = await orders();
    await type(el, 3, 0, '=NA()');
    const cell = { row: 0, col: 5 };
    el.insertPivotTable({ source: 'Orders', rows: [{ field: 'Region' }], values: [{ field: 'Amount', summary: 'sum' }] }, { cell });
    const main = el.activeSheet;
    const labels = [1, 2, 3].map((r) => shown(el, `${r}:5`));
    expect(labels).toEqual(['North', 'South', '#N/A']);
    for (const [r, count] of [[1, 3], [3, 1]]) {
      el.activeSheet = main;
      await el.updateComplete;
      await go(el, r, 6);
      el.showPivotDetails();
      await el.updateComplete;
      expect(el.activeSheet).not.toBe(main);
      expect(shown(el, `${count}:0`)).toBe(labels[r - 1]);
      expect(shown(el, `${count + 1}:0`)).toBe('');
    }
  });

  it('says where one is in it', async () => {
    const el = await orders();
    el.insertPivotTable(MODEL);
    await el.updateComplete;
    await go(el, 12, 0);
    await go(el, 3, 2);
    expect(status(el)).toBe('PivotTable1 pivot table, 9 rows, 5 columns, North, Ink, 2023, Sum of Amount, C4: €7');
    await go(el, 3, 3);
    expect(status(el)).toMatch(/^2024, Sum of Amount, D4: €20/);
    await go(el, 4, 3);
    expect(status(el)).toMatch(/^Pen, D5/);
    await go(el, 5, 3);
    expect(status(el)).toMatch(/^North total, D6: €20/);
    await go(el, 8, 3);
    expect(status(el)).toMatch(/^Grand Total, D9: €35/);
    await go(el, 8, 4);
    expect(status(el)).toMatch(/^Total, Sum of Amount, E9: €57/);
    await go(el, 5, 0);
    expect(status(el)).toMatch(/^Region, A6: North, subtotal/);
    await go(el, 1, 3);
    expect(status(el)).toMatch(/^Year, D2: 2024/);
    await go(el, 12, 0);
    expect(status(el)).toMatch(/^Left PivotTable1 pivot table, A13/);
    // A formula somebody typed says as much, without a name
    await type(el, 12, 0, '=GROUPBY(Orders[Region],Orders[Amount],SUM)');
    await go(el, 20, 1);
    await go(el, 13, 1);
    expect(status(el)).toMatch(/^Pivot table, 3 rows, 2 columns, South, SUM, B14: 20/);
    await go(el, 5, 3);
    await press(el, 'H', { altKey: true, shiftKey: true, code: 'KeyH' });
    await el.updateComplete;
    expect(said(el)).toBe('D6, 2024, Sum of Amount, North total: €20');
    expect(cellEl(el, '5:0').classList.contains('ls-pivot-subtotal')).toBe(true);
    expect(cellEl(el, '5:0').querySelector('.ls-object-label')!.textContent).toBe(', subtotal');
    expect(cellEl(el, '8:0').classList.contains('ls-pivot-grand-row')).toBe(true);
    expect(cellEl(el, '13:0').classList.contains('ls-pivot')).toBe(false);
  });

  it('shows the rows behind a number, live, on a new sheet', async () => {
    const el = await orders();
    el.insertPivotTable({ ...MODEL, filters: [{ field: 'Item', items: ['Nib'], exclude: true }] });
    await go(el, 5, 2);
    expect(el.showPivotDetails()).toBe(true);
    await el.updateComplete;
    expect(el.activeSheet).toBe('Details');
    expect(said(el)).toBe('Details on the sheet Details, 2 rows');
    expect([0, 1, 2, 3].map((r) => row(el, r, 0, 3))).toEqual([
      ['Region', 'Item', 'Date', 'Amount'], ['North', 'Pen', '2023-03-15', '€10'], ['North', 'Ink', '2023-03-17', '€7'], ['', '', '', ''],
    ]);
    el.activeSheet = 'Pivot';
    await go(el, 8, 4);
    el.showPivotDetails();
    expect(el.activeSheet).toBe('Details 2');
    expect(shown(el, '5:3')).toBe('€7');
    el.activeSheet = 'Pivot';
    await go(el, 0, 0);
    expect(el.showPivotDetails()).toBe(false);
  });

  it('drops what is beside the formula once its cell holds something else', async () => {
    const el = await orders();
    el.insertPivotTable(MODEL);
    await type(el, 0, 0, 'Notes');
    expect(el.getPivotTables()).toEqual([]);
    expect(el.getWorkbook().sheets[1].pivots).toBeUndefined();
    el.undo();
    el.undo();
    expect(el.getPivotTables()).toHaveLength(1);
    expect(shown(el, '8:4')).toBe('€57');
  });

  it('has its commands in the cell menu', async () => {
    const el = await orders();
    el.insertPivotTable(MODEL);
    const start = el.getWorkbook();
    await go(el, 5, 2);
    await press(el, 'F10', { shiftKey: true });
    const menu = await openDialog(el, 'y11n-menu');
    const items = () => [...menu.shadowRoot!.querySelectorAll<HTMLElement>('[role="group"] [role^="menuitem"]')];
    expect(items().map((i) => i.textContent!.trim())).toEqual(['Change pivot table…', 'Show details on a new sheet', 'Remove pivot table']);
    items()[2].click();
    await el.updateComplete;
    expect(said(el)).toBe('Pivot table PivotTable1 removed');
    expect(raw(el, '0:0')).toBe('');
    el.undo();
    expect(el.getWorkbook()).toEqual(start);
  });

  it('is refused on a protected sheet and by listeners', async () => {
    const el = await orders();
    const seen: BeforePivotChangeDetail[] = [];
    el.addEventListener('before-pivot-change', (e) => {
      seen.push((e as CustomEvent<BeforePivotChangeDetail>).detail);
      e.preventDefault();
    });
    await go(el, 1, 1);
    void el.openPivotDialog();
    const d = await dialog(el);
    await choose(d, '#use-0', 'rows');
    await choose(d, '#use-3', 'values');
    await click(d, '#pivot-save');
    expect(seen).toEqual([{ action: 'create', sheet: '', pivot: 'PivotTable1' }]);
    expect(el.sheets).toEqual(['Sheet1']);
    expect(dialogStatus(d)).toBe('The pivot table was not changed');
    el.setSheetProtection('Sheet1', {});
    expect(el.isCommandAllowed('pivotTable')).toBe(true);
    el.structureProtected = true;
    expect(el.isCommandAllowed('pivotTable')).toBe(false);
  });
});

describe('the pivot table dialog', () => {
  it('builds one from the table around the active cell', async () => {
    const el = await orders();
    await go(el, 2, 1);
    void el.openPivotDialog();
    const d = await dialog(el);
    const root = d.shadowRoot!;
    expect((root.querySelector('#pivot-source') as HTMLInputElement).value).toBe('Orders');
    expect([...root.querySelectorAll('.use label .sr-only')].map((l) => l.textContent)).toEqual(['Use Region in', 'Use Item in', 'Use Date in', 'Use Amount in']);
    await choose(d, '#use-0', 'rows');
    await choose(d, '#use-1', 'rows');
    expect(dialogStatus(d)).toBe('Item in Rows, 2 of 2. Put at least one field in Values');
    await choose(d, '#use-2', 'columns');
    await choose(d, '#use-3', 'values');
    expect(dialogStatus(d)).toBe('Amount in Values, 1 of 1. Preview: 9 rows, 5 columns');
    const preview = [...root.querySelectorAll('table tr')].map((tr) => [...tr.children].map((c) => c.textContent));
    expect(preview[3]).toEqual(['North', 'Ink', '€7', '€20', '€27']);
    expect(root.querySelectorAll('table th[scope="row"]').length).toBeGreaterThan(4);

    // Order, with the focus on the field that moved
    await click(d, '#rows-1-up');
    expect(dialogStatus(d)).toMatch(/^Item, 1 of 2\. /);
    expect(root.activeElement?.id).toBe('rows-0-down');
    await click(d, '#rows-0-options');
    expect(root.querySelector('#rows-0-options')!.getAttribute('aria-expanded')).toBe('true');
    await click(d, '#option-descending');
    await click(d, '#values-0-options');
    await choose(d, '#option-summary', 'average');
    expect(root.querySelector('#area-values .what')!.textContent).toBe('Average of Amount');
    await click(d, '#add-value');
    expect(root.activeElement?.id).toBe('option-summary');
    await choose(d, '#row-totals', 'none');
    await click(d, '#pivot-save');
    await el.updateComplete;
    expect(el.shadowRoot!.querySelector('y11n-pivot-dialog')).toBeNull();
    expect(el.activeSheet).toBe('Pivot');
    expect(said(el)).toBe('Pivot table PivotTable1 created on Pivot!A1');
    expect(raw(el, '0:0')).toBe(
      '=PIVOTBY(HSTACK(Orders[[#Headers],[#Data],[Item]],Orders[[#Headers],[#Data],[Region]]),VSTACK("Year",IF(ISBLANK(Orders[Date]),"",YEAR(Orders[Date]))),HSTACK(VSTACK("Average of Amount",Orders[Amount]),VSTACK("Sum of Amount",Orders[Amount])),HSTACK(AVERAGE,SUM),3,0,{-1,2},1)'
    );
  });

  it('opens one that is there, keeps its number formats and filters by items', async () => {
    const el = await orders();
    el.insertPivotTable({ source: 'Orders', rows: [{ field: 'Region' }], values: [{ field: 'Amount', summary: 'sum' }] }, { cell: { row: 0, col: 5 }, valueFormats: [{ type: 'number', decimals: 2 }] });
    await go(el, 1, 6);
    void el.openPivotDialog();
    const d = await dialog(el);
    expect(d.shadowRoot!.querySelector('h2')!.textContent).toBe('Change pivot table: PivotTable1');
    expect(d.shadowRoot!.querySelector('[name="place"]')).toBeNull();
    await choose(d, '#use-1', 'filters');
    await click(d, '#filters-0-options');
    expect([...d.shadowRoot!.querySelectorAll('.values label')].map((l) => l.textContent!.trim())).toEqual(['All shown', 'Ink', 'Pen']);
    await click(d, '#option-item-0');
    await click(d, '#pivot-save');
    await el.updateComplete;
    expect(said(el)).toBe('Pivot table PivotTable1 changed');
    expect([1, 2, 3].map((r) => row(el, r, 5, 6))).toEqual([['North', '10.00'], ['South', '20.00'], ['Total', '30.00']]);
    expect(raw(el, '0:5')).toContain('VSTACK(TRUE,NOT(ISNUMBER(XMATCH(Orders[Item],{"Ink"}))))');
  });

  it('says why there is no room, and adds what is missing', async () => {
    const el = await orders();
    await go(el, 1, 1);
    void el.openPivotDialog();
    const d = await dialog(el);
    await choose(d, '#use-0', 'rows');
    await choose(d, '#use-3', 'values');
    (d.shadowRoot!.querySelectorAll('[name="place"]')[1] as HTMLInputElement).click();
    await d.updateComplete;
    const at = async (ref: string) => {
      const input = d.shadowRoot!.querySelector('#pivot-cell') as HTMLInputElement;
      input.value = ref;
      input.dispatchEvent(new Event('change', { bubbles: true }));
      await d.updateComplete;
      return dialogStatus(d);
    };
    expect(await at('B3')).toMatch(/on its own data/);
    expect(await at('nowhere')).toMatch(/Type a cell of a sheet/);
    expect(await at('H18')).toMatch(/There is no room for it there: 1 row and 1 column more are needed/);
    await click(d, '#pivot-space');
    await el.updateComplete;
    expect([el.rows, el.cols]).toEqual([21, 9]);
    await d.updateComplete;
    expect(d.shadowRoot!.querySelector('#pivot-space')).toBeNull();
    await type(el, 19, 7, 'x');
    expect(await at('H17')).toMatch(/H20 is in the way/);
    expect(await at('F1')).toMatch(/Preview: 4 rows, 2 columns/);
    await click(d, '#pivot-save');
    await el.updateComplete;
    expect(row(el, 3, 5, 6)).toEqual(['Total', '€57']);
  });

  it('never rewrites a formula it can not show', async () => {
    const el = await orders();
    await type(el, 0, 5, '=GROUPBY(Orders[Region],Orders[Amount]*2,SUM)');
    await go(el, 1, 6);
    void el.openPivotDialog();
    const d = await dialog(el);
    expect(d.shadowRoot!.querySelector('code')!.textContent).toBe('=GROUPBY(Orders[Region],Orders[Amount]*2,SUM)');
    expect(d.shadowRoot!.querySelector('#pivot-save')).toBeNull();
    await click(d, '#start-again');
    expect((d.shadowRoot!.querySelector('#pivot-source') as HTMLInputElement).value).toBe('Orders');
    expect(d.shadowRoot!.activeElement?.id).toBe('pivot-source');
    d.dispatchEvent(new CustomEvent('dialog-close'));
    await el.updateComplete;
    expect(raw(el, '0:5')).toBe('=GROUPBY(Orders[Region],Orders[Amount]*2,SUM)');
  });

  it('creates one from a range, and in collaborative mode once the sheet is confirmed', async () => {
    const el = await mount(ORDERS as never);
    el.collaborative = true;
    const sent: Array<{ id: string; ops: Array<{ type: string }> }> = [];
    el.addEventListener('operation', (e) => sent.push((e as CustomEvent).detail.transaction));
    await go(el, 1, 1);
    void el.openPivotDialog();
    const d = await dialog(el);
    expect((d.shadowRoot!.querySelector('#pivot-source') as HTMLInputElement).value).toBe('Sheet1!A1:D6');
    await choose(d, '#use-0', 'rows');
    await choose(d, '#use-3', 'values');
    let saved: PivotDraft | null = null;
    d.addEventListener('pivot-save', (e) => (saved = (e as CustomEvent<PivotDraft>).detail));
    await click(d, '#pivot-save');
    expect(saved!.model.source).toBe('Sheet1!A1:D6');
    expect(el.sheets).toEqual(['Sheet1']);
    expect(sent.map((t) => t.ops.map((o) => o.type))).toEqual([['addSheet']]);
    el.confirmTransaction(sent[0].id);
    await el.updateComplete;
    expect(el.sheets).toEqual(['Sheet1', 'Pivot']);
    expect(sent.slice(1).map((t) => t.ops.map((o) => o.type))).toEqual([['setObject', 'setCells']]);
    expect(row(el, 1, 0, 1)).toEqual(['North', '€37']);
    expect(el.getPivotTables()[0].model!.source).toBe('Sheet1!A1:D6');
  });
});
