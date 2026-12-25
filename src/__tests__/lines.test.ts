// @vitest-environment jsdom
/** Row heights, hidden rows and columns and default sizes, as the API changes them. */
import { afterEach, describe, expect, it } from 'vitest';
import type { OperationDetail, RowResizeDetail, VisibilityChangeDetail } from '../types.js';
import type { Transaction } from '../collab/operations.js';
import type { Y11nSpreadsheet } from '../y11n-spreadsheet.js';
import { cellEl, go, mount, press, range, raw, shown } from './object-helpers.js';

const CELLS = {
  '0:0': 'Item', '0:1': 'Qty', '1:0': 'Pen', '1:1': '3', '2:0': 'Ink', '2:1': '1', '3:0': 'Pad', '3:1': '2',
  '5:1': '=SUBTOTAL(109,B2:B4)', '6:1': '=SUBTOTAL(9,B2:B4)',
};
const LINE = { style: 'thin' as const };

type Internals = { _selection: { activeCell: { row: number; col: number } } };
const active = (el: Y11nSpreadsheet) => (el as unknown as Internals)._selection.activeCell;

function listen<T>(el: Y11nSpreadsheet, type: string): T[] {
  const out: T[] = [];
  el.addEventListener(type, (e) => out.push((e as CustomEvent<T>).detail));
  return out;
}

/** Two grids with the same workbook; `send()` gives one what the other did. */
async function pair(): Promise<{ a: Y11nSpreadsheet; b: Y11nSpreadsheet; send(): void }> {
  const a = await mount(CELLS);
  const b = await mount({});
  b.loadWorkbook(a.getWorkbook());
  const logs = [a, b].map((el) => ({ el, log: listen<OperationDetail>(el, 'operation') }));
  const send = () => {
    const [ofA, ofB] = logs.map(({ log }) => log.splice(0).map((d) => JSON.parse(JSON.stringify(d.transaction)) as Transaction));
    for (const tx of ofA) b.applyRemote(tx);
    for (const tx of ofB) a.applyRemote(tx);
  };
  return { a, b, send };
}

afterEach(() => {
  document.body.innerHTML = '';
});

describe('row heights', () => {
  it('are set, rounded and clamped, drawn, reported and undone', async () => {
    const el = await mount(CELLS);
    const fired = listen<RowResizeDetail>(el, 'row-resize');
    expect(el.setRowHeights({ 1: 40.4, 2: 5 })).toBe(true);
    expect(el.setRowHeight(1, 40)).toBe(false);
    await el.updateComplete;
    expect(el.getRowHeights()).toEqual({ 1: 40, 2: 12 });
    expect([el.getRowHeight(0), el.getRowHeight(1)]).toEqual([28, 40]);
    expect(cellEl(el, '1:0').style.height).toBe('40px');
    expect(cellEl(el, '0:0').style.height).toBe('');
    expect(fired).toEqual([{ rows: [{ row: 1, height: 40 }, { row: 2, height: 12 }], source: 'programmatic' }]);
    el.undo();
    expect(el.getRowHeights()).toEqual({});
    expect(fired[1]).toEqual({ rows: [{ row: 1, height: null }, { row: 2, height: null }], source: 'undo' });
    el.redo();
    expect(el.getRowHeights()).toEqual({ 1: 40, 2: 12 });
    expect(() => el.setRowHeight(20, 30)).toThrow(RangeError);
    expect(() => el.setRowHeight(1, 0)).toThrow(RangeError);
  });

  it('come back with a deleted row, whatever the others are now', async () => {
    const { a, b, send } = await pair();
    a.setRowHeights({ 1: 40, 2: 50, 5: 60 });
    a.hideRows(2);
    a.deleteRows(1, 2);
    send();
    expect(a.getRowHeights()).toEqual({ 3: 60 });
    b.setRowHeight(3, 80);
    b.hideRows(4);
    send();
    a.undo();
    send();
    for (const el of [a, b]) {
      expect(el.getRowHeights()).toEqual({ 1: 40, 2: 50, 5: 80 });
      expect([2, 3, 6].map((row) => el.isRowHidden(row))).toEqual([true, false, true]);
    }
    expect(a.getWorkbook()).toEqual(b.getWorkbook());
  });

  it('are left alone by an undo when a co-editor changed them since', async () => {
    const { a, b, send } = await pair();
    a.setRowHeights({ 1: 40, 2: 50 });
    send();
    b.setRowHeight(1, 70);
    send();
    a.undo();
    expect(a.getRowHeights()).toEqual({ 1: 70 });
  });

  it('have a default for the sheet, which the headers above don’t follow', async () => {
    const el = await mount(CELLS);
    const fired = listen<RowResizeDetail>(el, 'row-resize');
    el.freezePanes(1, 0);
    el.setDefaultSizes({ rowHeight: 40, colWidth: 150 });
    await el.updateComplete;
    expect(el.getDefaultSizes()).toEqual({ rowHeight: 40, colWidth: 150 });
    expect([el.getRowHeight(3), el.getColumnWidth(3)]).toEqual([40, 150]);
    expect(fired[0]).toEqual({ rows: [], defaultHeight: 40, source: 'programmatic' });
    expect(cellEl(el, '0:0').style.top).toBe('calc(var(--_header-height) + var(--_cell-height) * 0)');
    const grid = el.shadowRoot!.querySelector<HTMLElement>('.ls-grid')!;
    expect(grid.style.getPropertyValue('--_cell-height')).toBe('40px');
    el.undo();
    await el.updateComplete;
    expect(el.getDefaultSizes()).toEqual({ rowHeight: 28, colWidth: 100 });
    expect(grid.style.getPropertyValue('--_cell-height')).toBe('');
  });
});

describe('hidden rows and columns', () => {
  it('take no room, are left out by SUBTOTAL 109 alone, and stay hidden beside a filter', async () => {
    const el = await mount(CELLS);
    const fired = listen<VisibilityChangeDetail>(el, 'visibility-change');
    el.hideRows(1);
    expect([shown(el, '5:1'), shown(el, '6:1')]).toEqual(['3', '6']);
    expect(el.getRowHeight(1)).toBe(0);
    el.setFilter(range(0, 0, 3, 1), [{ col: 0, values: ['Pen', 'Ink'] }]);
    expect([1, 2, 3].map((row) => el.isRowHidden(row))).toEqual([true, false, true]);
    el.removeFilter();
    expect([1, 2, 3].map((row) => el.isRowHidden(row))).toEqual([true, false, false]);
    el.hideColumns(1, 2);
    expect([0, 1, 2, 3].map((col) => el.isColumnHidden(col))).toEqual([false, true, true, false]);
    await el.updateComplete;
    expect(cellEl(el, '0:1')).toBeNull();
    expect(fired).toEqual([
      { axis: 'row', hidden: [[1, 1]], source: 'programmatic' },
      { axis: 'col', hidden: [[1, 2]], source: 'programmatic' },
    ]);
    expect(el.unhideColumns()).toBe(true);
    expect(el.unhideRows(1)).toBe(true);
    expect(el.unhideRows()).toBe(false);
    expect(shown(el, '5:1')).toBe('6');
  });

  it('always leave one to see, and never have the active cell', async () => {
    const el = await mount(CELLS);
    await go(el, 0, 0);
    expect(el.hideColumns(0, 8)).toBe(false);
    expect(el.hideColumns(0, 7)).toBe(true);
    expect(el.hideColumns(7)).toBe(false);
    expect(active(el)).toEqual({ row: 0, col: 7 });
    el.unhideColumns(2, 1);
    el.hideRows(0, 3);
    expect(active(el)).toEqual({ row: 3, col: 7 });
    await press(el, 'ArrowLeft');
    expect(active(el)).toEqual({ row: 3, col: 2 });
    await press(el, 'Home');
    expect(active(el)).toEqual({ row: 3, col: 2 });
    await press(el, 'End');
    expect(active(el)).toEqual({ row: 3, col: 7 });
    await press(el, 'Home', { ctrlKey: true });
    expect(active(el)).toEqual({ row: 3, col: 2 });
  });

  it('are shown again by an undo that leaves what a co-editor hid', async () => {
    const { a, b, send } = await pair();
    a.hideRows(1, 2);
    send();
    b.hideRows(6, 3);
    b.unhideRows(2);
    send();
    a.undo();
    send();
    expect(a.getWorkbook().sheets[0].hiddenRows).toEqual([[6, 8]]);
    // Only the row the undo showed: the other one was shown by the co-editor
    a.redo();
    send();
    expect(a.getWorkbook().sheets[0].hiddenRows).toEqual([[1, 1], [6, 8]]);
    expect(b.getWorkbook()).toEqual(a.getWorkbook());
  });

  it('are cleared, filled and copied with the rest, but a sort leaves them where they are', async () => {
    const el = await mount(CELLS);
    el.hideRows(2);
    el.sort(range(1, 0, 3, 1), { col: 1 });
    expect(['1:0', '2:0', '3:0'].map((key) => raw(el, key))).toEqual(['Pad', 'Ink', 'Pen']);
    await go(el, 1, 0, 3, 0);
    await press(el, 'Delete');
    expect(['1:0', '2:0', '3:0'].map((key) => raw(el, key))).toEqual(['', '', '']);
    el.undo();
    el.setFilter(range(0, 0, 3, 1), [{ col: 0, values: ['Pad', 'Ink'] }]);
    await go(el, 1, 0, 3, 0);
    await press(el, 'Delete');
    expect(['1:0', '2:0', '3:0'].map((key) => raw(el, key))).toEqual(['', '', 'Pen']);
  });
});

describe('borders', () => {
  it('are written and undone apart from the rest of a format', async () => {
    const { a, b, send } = await pair();
    a.setCellFormat('1:0', { bold: true, borders: { top: LINE } });
    send();
    b.setCellFormat('1:0', { italic: true });
    send();
    a.undo();
    send();
    // The border was only the first one's to take back; the bold of a cell others formatted since is not
    expect(a.getCellFormat('1:0')).toEqual({ bold: true, italic: true });
    expect(b.getCellFormat('1:0')).toEqual({ bold: true, italic: true });
    a.redo();
    expect(a.getCellFormat('1:0')).toEqual({ bold: true, italic: true, borders: { top: LINE } });
  });

  it('stay in place in a co-editor’s sort, also for an undo recorded before it', async () => {
    const { a, b, send } = await pair();
    a.setCellFormat('1:0', { bold: true, borders: { top: LINE } });
    send();
    b.sort(range(1, 0, 3, 1), { col: 1 });
    send();
    // Pen went from row 2 to row 4 with its bold; the line stayed
    expect([a.getCellFormat('3:0'), a.getCellFormat('1:0')]).toEqual([{ bold: true }, { borders: { top: LINE } }]);
    a.undo();
    send();
    expect([a.getCellFormat('3:0'), a.getCellFormat('1:0')]).toEqual([undefined, undefined]);
    expect(a.getWorkbook()).toEqual(b.getWorkbook());
  });
});
