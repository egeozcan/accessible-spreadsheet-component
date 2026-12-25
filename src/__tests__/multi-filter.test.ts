// @vitest-environment jsdom
/** Several filters on one sheet: one per table and one on a plain range. */
import { afterEach, describe, expect, it } from 'vitest';
import type { FilterChangeDetail } from '../types.js';
import type { Y11nSpreadsheet } from '../y11n-spreadsheet.js';
import { cellEl, go, mount, press, range, said } from './object-helpers.js';

const CELLS = {
  '0:0': 'City', '0:1': 'Sold', '1:0': 'Ankara', '1:1': '4', '2:0': 'Bursa', '2:1': '6', '3:0': 'Izmir', '3:1': '5',
  '0:3': 'Item', '0:4': 'Qty', '1:3': 'Pen', '1:4': '1', '2:3': 'Ink', '2:4': '2', '3:3': 'Pad', '3:4': '3',
  '8:0': 'Name', '9:0': 'Ann', '10:0': 'Bob',
  '12:0': '=SUBTOTAL(9,E2:E4)',
};

async function twoTables(): Promise<{ el: Y11nSpreadsheet; towns: string; items: string }> {
  const el = await mount(CELLS);
  const towns = el.addTable(range(0, 0, 3, 1), { name: 'Towns' });
  const items = el.addTable(range(0, 3, 3, 4), { name: 'Items' });
  return { el, towns, items };
}

const hidden = (el: Y11nSpreadsheet) => Array.from({ length: el.rows }, (_, row) => row).filter((row) => el.isRowHidden(row));

function changes(el: Y11nSpreadsheet): FilterChangeDetail[] {
  const out: FilterChangeDetail[] = [];
  el.addEventListener('filter-change', (e) => out.push((e as CustomEvent<FilterChangeDetail>).detail));
  return out;
}

afterEach(() => {
  document.body.innerHTML = '';
});

describe('several filters on a sheet', () => {
  it('hide the rows any of them hides, each changed on its own', async () => {
    const { el, towns, items } = await twoTables();
    const start = el.getWorkbook();
    const fired = changes(el);
    el.setFilter(range(0, 0, 3, 1), [{ col: 0, values: ['Ankara', 'Izmir'] }]);
    el.setFilter(range(0, 3, 3, 4), [{ col: 3, values: ['Pen', 'Ink'] }]);
    el.setFilter(range(8, 0, 10, 0), [{ col: 0, values: ['Bob'] }]);
    expect(hidden(el)).toEqual([2, 3, 9]);
    expect(el.getFilters().map((f) => f.table)).toEqual([undefined, ...[towns, items].sort()]);
    expect(fired.map((f) => f.table)).toEqual([towns, items, undefined]);
    expect(el.getData().get('12:0')?.displayValue).toBe('1');

    el.setColumnFilter(3, null, { table: 'items' });
    expect(hidden(el)).toEqual([2, 9]);
    el.removeFilter({ table: 'Towns' });
    expect(hidden(el)).toEqual([9]);
    el.removeFilter({ table: null });
    expect(el.getFilters()).toEqual([{ table: items, range: range(0, 3, 3, 4), columns: [], hiddenRows: [] }]);
    const end = el.getWorkbook();
    for (let i = 0; i < 6; i++) el.undo();
    expect(el.getWorkbook()).toEqual(start);
    for (let i = 0; i < 6; i++) el.redo();
    expect(el.getWorkbook()).toEqual(end);
  });

  it('take the one the active cell is in, and ask which one when it is in none', async () => {
    const { el } = await twoTables();
    el.setFilter(range(0, 0, 3, 1));
    // The only one there is, wherever the active cell is
    await go(el, 12, 0);
    expect(el.getFilter()?.range).toEqual(range(0, 0, 3, 1));
    el.setFilter(range(0, 3, 3, 4), [{ col: 4, values: ['2', '3'] }]);
    expect(el.getFilter()).toBeNull();
    expect(() => el.setColumnFilter(0, ['Bursa'])).toThrow(/several filters.*'Towns'.*'Items'|several filters.*'Items'.*'Towns'/);
    expect(() => el.setColumnFilter(0, ['Bursa'], { table: 'Nope' })).toThrow(/no table "Nope"/);
    await go(el, 2, 0);
    el.setColumnFilter(0, ['Bursa']);
    expect(hidden(el)).toEqual([1, 3]);
    expect(el.getFilter()?.columns).toEqual([{ col: 0, values: ['Bursa'] }]);
  });

  it('are switched for the table of the active cell by Ctrl+Shift+L, and all reapplied by Ctrl+Alt+L', async () => {
    const { el, items } = await twoTables();
    el.setFilter(range(0, 0, 3, 1), [{ col: 0, values: ['Ankara'] }]);
    await go(el, 1, 3);
    await press(el, 'L', { ctrlKey: true, shiftKey: true, code: 'KeyL' });
    expect(said(el)).toMatch(/^Filter added to D1:E4/);
    expect(el.getFilters().map((f) => f.table)).toContain(items);
    el.setCellFormat('0:0', { bold: true });
    el.fromCSV('Ankara', { start: { row: 2, col: 0 } });
    el.setColumnFilter(4, ['1'], { table: 'Items' });
    expect(hidden(el)).toEqual([2, 3]);
    el.fromCSV('1', { start: { row: 2, col: 4 } });
    await press(el, 'l', { ctrlKey: true, altKey: true, code: 'KeyL' });
    expect(hidden(el)).toEqual([3]);
    await press(el, 'L', { ctrlKey: true, shiftKey: true, code: 'KeyL' });
    expect(said(el)).toBe('Filter removed');
    expect(el.getFilters()).toHaveLength(1);
  });

  it('have a button in each header, which opens the menu of its own filter', async () => {
    const { el } = await twoTables();
    el.setFilter(range(0, 0, 3, 1), [{ col: 0, values: ['Ankara', 'Bursa'] }]);
    el.setFilter(range(0, 3, 3, 4));
    await el.updateComplete;
    const button = (key: string) => cellEl(el, key).querySelector<HTMLElement>('.ls-filter-button')!;
    expect(button('0:0').classList.contains('filtered')).toBe(true);
    expect(button('0:3').classList.contains('filtered')).toBe(false);
    button('0:3').dispatchEvent(new MouseEvent('pointerdown', { bubbles: true, composed: true, cancelable: true, button: 0 }));
    await el.updateComplete;
    const menu = el.shadowRoot!.querySelector('.ls-filter-menu')!;
    expect(menu.textContent).toContain('Pen');
    expect(menu.textContent).not.toContain('Ankara');
  });

  it('can be refused one by one', async () => {
    const { el, towns } = await twoTables();
    el.setFilter(range(0, 0, 3, 1), [{ col: 0, values: ['Ankara'] }]);
    el.setFilter(range(0, 3, 3, 4), [{ col: 4, values: ['1'] }]);
    el.fromCSV('Ankara', { start: { row: 2, col: 0 } });
    el.fromCSV('1', { start: { row: 2, col: 4 } });
    el.addEventListener('before-filter', (e) => {
      if ((e as CustomEvent<FilterChangeDetail>).detail.table === towns) e.preventDefault();
    });
    el.reapplyFilterAsUser();
    await el.updateComplete;
    expect(hidden(el)).toEqual([2, 3]);
    expect(said(el)).toBe('Filter change cancelled');
    el.reapplyFilterAsUser({ table: 'Items' });
    expect(el.getFilter({ table: 'Items' })?.hiddenRows).toEqual([3]);
  });

  it('move with their tables, and go with them', async () => {
    const { el, items } = await twoTables();
    el.setFilter(range(0, 0, 3, 1), [{ col: 0, values: ['Ankara'] }]);
    el.setFilter(range(0, 3, 3, 4), [{ col: 4, values: ['1', '2'] }]);
    const before = el.getWorkbook();
    el.insertRows(0, 2);
    el.deleteColumns(1, 1);
    expect(el.getFilters().map((f) => f.range).sort((a, b) => a.start.col - b.start.col)).toEqual([range(2, 0, 5, 0), range(2, 2, 5, 3)]);
    expect(hidden(el)).toEqual([4, 5]);
    el.removeTable(items);
    // Its filter is one on a plain range now
    expect(el.getFilter({ table: null })?.range).toEqual(range(2, 2, 5, 3));
    for (let i = 0; i < 3; i++) el.undo();
    expect(el.getWorkbook()).toEqual(before);
    expect(hidden(el)).toEqual([2, 3]);
  });

  it('are kept by getWorkbook() and loadWorkbook()', async () => {
    const { el } = await twoTables();
    el.setFilter(range(0, 0, 3, 1), [{ col: 0, values: ['Ankara'] }]);
    el.setFilter(range(0, 3, 3, 4), [{ col: 4, values: ['1', '2'] }]);
    const workbook = el.getWorkbook();
    expect(workbook.version).toBe(3);
    const other = await mount({});
    other.loadWorkbook(JSON.parse(JSON.stringify(workbook)));
    expect(other.getFilters()).toEqual(el.getFilters());
    expect(other.getWorkbook()).toEqual(workbook);
  });
});
