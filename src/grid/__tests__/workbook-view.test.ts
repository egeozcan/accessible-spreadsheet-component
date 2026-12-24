// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from 'vitest';
import type { SheetView, WorkbookView } from '../../objects/command.js';
import type { GridData } from '../../types.js';
import type { Y11nSpreadsheet } from '../../y11n-spreadsheet.js';
import '../../y11n-spreadsheet.js';

const viewOf = (el: Y11nSpreadsheet) => (el as unknown as { _view: WorkbookView })._view;
const idOf = (el: Y11nSpreadsheet, name: string) => el.getWorkbook().sheets.find((s) => s.name === name)!.id;
const cells = (...raws: string[]): GridData => new Map(raws.map((rawValue, row) => [`${row}:0`, { rawValue, displayValue: rawValue, type: 'text' }]));

async function mount(setup?: (el: Y11nSpreadsheet) => void): Promise<Y11nSpreadsheet> {
  const el = document.createElement('y11n-spreadsheet') as Y11nSpreadsheet;
  setup?.(el);
  document.body.appendChild(el);
  await el.updateComplete;
  return el;
}

afterEach(() => {
  vi.restoreAllMocks();
  document.body.innerHTML = '';
});

describe('the view of a sheet', () => {
  it('is one object that says what the sheet holds now, shown or not', async () => {
    const el = await mount((grid) => grid.setData(cells('a', 'b')));
    const id = idOf(el, 'Sheet1');
    const view = viewOf(el).sheet(id)!;
    const read = () => ({ name: view.name, rows: view.rows, cell: view.cell('0:0')?.rawValue, tables: view.objects().tables.length, frozen: view.frozen().rows, width: view.columnWidth(1) });
    expect(read()).toEqual({ name: 'Sheet1', rows: 100, cell: 'a', tables: 0, frozen: 0, width: null });

    // Shown
    el.setData(cells('c', 'd'));
    el.setColumnWidth(1, 77);
    el.freezePanes(1, 0);
    el.addTable({ start: { row: 0, col: 0 }, end: { row: 1, col: 0 } });
    el.insertRows(5, 3);
    el.renameSheet('Sheet1', 'First');
    expect(read()).toEqual({ name: 'First', rows: 103, cell: 'c', tables: 1, frozen: 1, width: 77 });

    // Not shown, and changed there
    el.addSheet('Second', { data: cells('z') });
    el.activeSheet = 'Second';
    await el.updateComplete;
    expect(read()).toEqual({ name: 'First', rows: 103, cell: 'c', tables: 1, frozen: 1, width: 77 });
    el.setSheetData('First', cells('e'));
    expect(read().cell).toBe('e');
    expect(viewOf(el).sheet(idOf(el, 'Second'))!.cell('0:0')?.rawValue).toBe('z');

    // Shown again
    el.activeSheet = 'First';
    await el.updateComplete;
    expect(read()).toMatchObject({ name: 'First', cell: 'e' });
    expect(viewOf(el).sheet(id)).toBe(view);
    expect(viewOf(el).sheets()[0]).toBe(view);
  });

  it('of a workbook that was replaced is not that of the new one', async () => {
    const el = await mount((grid) => grid.setData(cells('a')));
    const workbook = el.getWorkbook();
    const id = workbook.sheets[0].id;
    workbook.sheets[0].cells['0:0'].rawValue = 'loaded';
    el.loadWorkbook(workbook);
    expect(viewOf(el).sheet(id)!.cell('0:0')?.rawValue).toBe('loaded');
    el.loadWorkbook({ ...workbook, sheets: [{ ...workbook.sheets[0], id: 'other' }] });
    expect(viewOf(el).sheet(id)).toBeUndefined();
    expect(viewOf(el).sheet('other')!.cell('0:0')?.rawValue).toBe('loaded');
  });

  it('is not built for the cells of a drawing', async () => {
    const el = await mount((grid) => grid.setData(cells('a', 'b')));
    const view = viewOf(el);
    const views = new Set<SheetView>();
    const { sheet } = view;
    vi.spyOn(view, 'sheet').mockImplementation((id) => {
      const found = sheet(id);
      if (found) views.add(found);
      return found;
    });
    for (let i = 0; i < 3; i++) {
      el.requestUpdate();
      await el.updateComplete;
    }
    expect(el.renderRoot.querySelectorAll('[role=gridcell]').length).toBeGreaterThan(100);
    expect(views.size).toBe(1);
  });
});
