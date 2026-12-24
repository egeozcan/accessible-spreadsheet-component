// @vitest-environment jsdom
/**
 * The active cell is the grid's only tab stop. Whatever others change, it is
 * on a row and in a column that are shown, and the focus that was in the grid
 * stays in it.
 */
import { afterEach, describe, expect, it } from 'vitest';
import type { Workbook } from '../../engine/workbook.js';
import type { Y11nSpreadsheet } from '../../y11n-spreadsheet.js';
import { type World, focusProblems, world } from './harness.js';

const INITIAL: Workbook = {
  format: 'y11n-workbook',
  version: 1,
  sheets: [
    { id: 'm', name: 'Main', rows: 20, cols: 10, cells: Object.fromEntries(Array.from({ length: 10 }, (_, r) => [`${r}:0`, { rawValue: r ? String(r) : 'No' }])) },
    { id: 'o', name: 'Other', rows: 10, cols: 5, cells: {} },
  ],
};

type Internals = { _selection: { moveTo(row: number, col: number, extend?: boolean): void; activeCell: { row: number; col: number } } };
const inner = (g: Y11nSpreadsheet) => g as unknown as Internals;

async function pair(row: number, col = 0): Promise<{ w: World; a: Y11nSpreadsheet; b: Y11nSpreadsheet; check: () => Promise<{ row: number; col: number }> }> {
  const w = await world(INITIAL, ['Ana', 'Bo']);
  const [a, b] = w.clients.map((c) => c.grid);
  Object.assign(b, { _focusActiveCell: () => {} });
  a.focus();
  inner(a)._selection.moveTo(row, col);
  a.requestUpdate();
  await a.updateComplete;
  a.focus();
  expect(a.shadowRoot!.activeElement?.getAttribute('role')).toBe('gridcell');
  const check = async () => {
    await w.settle();
    await a.updateComplete;
    await new Promise((r) => setTimeout(r, 0));
    expect(focusProblems(a, true)).toEqual([]);
    return { ...inner(a)._selection.activeCell };
  };
  return { w, a, b, check };
}

afterEach(() => {
  document.body.innerHTML = '';
});

describe('the active cell when a hidden line takes its place', () => {
  it('a row hidden by hand, when a co-editor deletes the active one', async () => {
    const { a, b, check } = await pair(2);
    a.hideRows(3);
    await check();
    let told = 0;
    a.addEventListener('selection-change', () => told++);
    b.deleteRows(2);
    expect(await check()).toEqual({ row: 3, col: 0 });
    expect(told).toBeGreaterThan(0);
  });

  it('a row hidden by a filter', async () => {
    const { a, b, check } = await pair(2);
    a.setFilter({ start: { row: 0, col: 0 }, end: { row: 9, col: 0 } });
    a.setColumnFilter(0, ['2', '6']);
    b.deleteRows(2);
    // Those with 3, 4 and 5 are hidden, and are at 2, 3 and 4 now
    expect(await check()).toEqual({ row: 5, col: 0 });
  });

  it('a hidden column', async () => {
    const { a, b, check } = await pair(2, 2);
    a.hideColumns(3, 2);
    await check();
    b.deleteColumns(2);
    expect(await check()).toEqual({ row: 2, col: 4 });
  });

  it('when a co-editor takes back an insertion', async () => {
    const { a, b, check } = await pair(2);
    a.hideRows(2);
    await check();
    b.insertRows(2);
    await check();
    inner(a)._selection.moveTo(2, 0);
    a.requestUpdate();
    await check();
    b.undo();
    await check();
  });

  it('when a co-editor hides the row it is on, and on a sheet shown later', async () => {
    const { a, b, check } = await pair(2);
    b.hideRows(1, 3);
    expect(await check()).toEqual({ row: 4, col: 0 });
    a.activateSheet('Other');
    await check();
    b.hideRows(4, 2);
    await check();
    a.activateSheet('Main');
    expect(await check()).toEqual({ row: 6, col: 0 });
  });

  it('stays in the range that is selected, which stays too', async () => {
    const { a, check } = await pair(1);
    a.hideRows(4, 2);
    inner(a)._selection.moveTo(1, 0);
    inner(a)._selection.moveTo(5, 1, true);
    a.requestUpdate();
    expect(await check()).toEqual({ row: 3, col: 1 });
    expect(a.getSelection().range).toEqual({ start: { row: 1, col: 0 }, end: { row: 5, col: 1 } });
  });

  it('when everything is hidden, the first line stays', async () => {
    const { b, check } = await pair(5);
    b.hideRows(1, 19);
    expect(await check()).toEqual({ row: 0, col: 0 });
  });

  it('when an own undo that waited hides it again', async () => {
    const { a, check } = await pair(8);
    a.setFilter({ start: { row: 0, col: 0 }, end: { row: 9, col: 0 } });
    a.setColumnFilter(0, ['2', '6']);
    a.setColumnFilter(0, null);
    a.insertRowsAtSelection('below');
    a.undo();
    a.undo();
    inner(a)._selection.moveTo(4, 0);
    a.requestUpdate();
    await a.updateComplete;
    a.focus();
    const { row } = await check();
    expect(row).not.toBe(4);
  });
});
