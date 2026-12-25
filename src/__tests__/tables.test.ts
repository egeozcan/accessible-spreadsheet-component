// @vitest-environment jsdom
/** Tables in the grid: what typing does, their commands, undo, what is said. */
import { afterEach, describe, expect, it, vi } from 'vitest';
import type { BeforeTableChangeDetail, CellData } from '../types.js';
import { cellEl, go, mount as mountCells, openDialog, press, range, raw, said, shown, status, thereAndBack, type, type Internals } from './object-helpers.js';
import type { Y11nSpreadsheet } from '../y11n-spreadsheet.js';
import type { Y11nTableDialog } from '../components/y11n-table-dialog.js';

const SALES: Record<string, string> = {
  '0:0': 'Region', '0:1': 'Amount', '0:2': 'Double',
  '1:0': 'North', '1:1': '10', '1:2': '=B2*2',
  '2:0': 'South', '2:1': '20', '2:2': '=B3*2',
  '3:0': 'East', '3:1': '30', '3:2': '=B4*2',
  '8:0': '=SUM(Sales[Amount])',
};

const mount = (entries: Record<string, string | Partial<CellData>> = SALES) => mountCells(entries);
const dialog = (el: Awaited<ReturnType<typeof mount>>) => openDialog<Y11nTableDialog>(el, 'y11n-table-dialog');

async function salesTable(entries?: Record<string, string | Partial<CellData>>) {
  const el = await mount(entries);
  const id = el.addTable(range(0, 0, 3, 2), { name: 'Sales' });
  await el.updateComplete;
  return { el, id };
}

afterEach(() => {
  document.body.innerHTML = '';
});

describe('tables in the grid', () => {
  it('gives a range a name formulas use, as one undo step', async () => {
    const el = await mount();
    const before = el.getWorkbook();
    expect(shown(el, '8:0')).toBe('#REF!');
    el.addTable(range(0, 0, 3, 2), { name: 'Sales' });
    expect(shown(el, '8:0')).toBe('60');
    expect(el.getTables()).toMatchObject([{ name: 'Sales', columns: ['Region', 'Amount', 'Double'], totalsRow: false }]);
    expect(before.version).toBe(1);
    expect(el.getWorkbook().version).toBe(2);
    el.undo();
    // The formula was there before the table: it is as it was typed, not converted as by "Convert to range"
    expect(raw(el, '8:0')).toBe('=SUM(Sales[Amount])');
    expect(el.getWorkbook()).toEqual(before);
  });

  it('can be made and unmade by undo and redo', async () => {
    const { '8:0': _formula, ...cells } = SALES;
    const el = await mount(cells);
    const before = el.getWorkbook();
    el.addTable(range(0, 0, 3, 2), { name: 'Sales' });
    await type(el, 8, 0, '=SUM(Sales[Amount])');
    await type(el, 0, 1, 'Net');
    await type(el, 4, 0, 'West');
    await go(el, 2, 0);
    el.insertRowsAtSelection('above');
    await go(el, 3, 0);
    el.toggleFilter();
    el.addTableRow();
    await go(el, 0, 1);
    el.deleteSelectedColumns();
    await thereAndBack(el, before);
  });

  it('refuses ranges and names that can’t be a table', async () => {
    const { el } = await salesTable();
    expect(() => el.addTable(range(2, 2, 6, 4))).toThrow(RangeError);
    expect(() => el.addTable(range(10, 0, 10, 2))).toThrow(RangeError);
    expect(() => el.addTable(range(10, 0, 12, 2), { name: 'sales' })).toThrow(/taken/);
    expect(() => el.addTable(range(10, 0, 12, 2), { name: 'A1' })).toThrow(/valid/);
    expect(() => el.defineName('SALES', '=1')).toThrow(/table/);
    el.defineName('Rate', '=0.2');
    expect(() => el.addTable(range(10, 0, 12, 2), { name: 'rate' })).toThrow(/taken/);
  });

  describe('typing', () => {
    it('below a table makes it grow, with formats and calculated columns', async () => {
      const { el, id } = await salesTable({ ...SALES, '3:1': { rawValue: '30', format: { numberFormat: { type: 'currency' } } } });
      el.addConditionalFormat({ range: range(1, 1, 3, 1), condition: { type: 'cellValue', operator: 'greaterThan', value: '15' }, format: { bold: true } });
      const before = el.getWorkbook();
      await type(el, 4, 1, '40');
      expect(el.getTables()[0].range).toEqual(range(0, 0, 4, 2));
      expect(raw(el, '4:2')).toBe('=B5*2');
      expect(el.getCellFormat('4:1')).toEqual({ numberFormat: { type: 'currency' } });
      expect(el.getConditionalFormats()[0].range).toEqual(range(1, 1, 4, 1));
      expect(shown(el, '8:0')).toBe('100');
      expect(said(el)).toBe('Sales table grew by 1 row');
      // Growing is a step of its own, as Excel's AutoCorrect
      el.undo();
      expect(el.getTables()[0].range).toEqual(range(0, 0, 3, 2));
      expect(raw(el, '4:1')).toBe('40');
      expect(raw(el, '4:2')).toBe('');
      el.undo();
      expect(el.getWorkbook()).toEqual(before);
      expect(id).toBe(el.getTables()[0].id);
    });

    it('beside a table makes it grow by a column, and a formula there fills it', async () => {
      const { el } = await salesTable();
      const before = el.getWorkbook();
      await type(el, 2, 3, '=[@Amount]+1');
      expect(el.getTables()[0].columns).toEqual(['Region', 'Amount', 'Double', 'Column4']);
      expect(raw(el, '0:3')).toBe('Column4');
      expect([raw(el, '1:3'), raw(el, '2:3'), raw(el, '3:3')]).toEqual(Array(3).fill('=Sales[@Amount]+1'));
      // Typed before the table had the column, it was still outside
      expect([shown(el, '1:3'), shown(el, '2:3'), shown(el, '3:3')]).toEqual(['11', '21', '31']);
      expect(said(el)).toBe('Formula filled down the column Column4');
      expect(before).not.toEqual(el.getWorkbook());
    });

    it('a formula changed in a calculated column changes the column, unless it is off', async () => {
      const { el } = await salesTable();
      await type(el, 2, 2, '=[Amount]*3');
      await type(el, 2, 2, '=B3*3');
      expect(raw(el, '1:2')).toBe('=B2*3');
      el.autoExpandTables = false;
      await type(el, 2, 2, '=B3*4');
      expect(raw(el, '1:2')).toBe('=B2*3');
      await type(el, 4, 0, 'West');
      expect(el.getTables()[0].range.end.row).toBe(3);
    });

    it('does not grow over filled cells, a totals row or for the host', async () => {
      const { el, id } = await salesTable({ ...SALES, '4:0': 'x' });
      await type(el, 4, 1, '40');
      expect(el.getTables()[0].range.end.row).toBe(3);
      const { el: other } = await salesTable();
      other.fromCSV('West,1', { start: { row: 4, col: 0 } });
      expect(other.getTables()[0].range.end.row).toBe(3);
      expect(id).toBeTruthy();
    });

    it('renames a column from its header, everywhere', async () => {
      const { el } = await salesTable({ ...SALES, '9:0': '=Sales[[#Totals],[Region]]' });
      el.defineName('All', '=SUM(Sales[Amount])');
      const before = el.getWorkbook();
      const values: unknown[] = [];
      el.addEventListener('data-change', (e) => values.push((e as CustomEvent).detail.updates));
      await type(el, 0, 1, 'Net');
      expect(raw(el, '0:1')).toBe('Net');
      expect(raw(el, '8:0')).toBe('=SUM(Sales[Net])');
      expect(el.getNames()[0].refersTo).toBe('=SUM(Sales[Net])');
      expect(shown(el, '8:0')).toBe('60');
      expect(values).toEqual([[{ id: '0:1', value: 'Net' }]]);
      expect(said(el)).toBe('Column Amount renamed to Net');
      // A name another column has gets a number, a cleared header the default name
      await type(el, 0, 2, 'net');
      expect(raw(el, '0:2')).toBe('net2');
      await go(el, 0, 1);
      await press(el, 'Delete');
      expect(raw(el, '0:1')).toBe('Column2');
      expect(raw(el, '8:0')).toBe('=SUM(Sales[Column2])');
      for (let i = 0; i < 3; i++) el.undo();
      expect(el.getWorkbook()).toEqual(before);
    });

    it('undoes an edit made before a rename to a formula that works', async () => {
      const { el } = await salesTable();
      await type(el, 9, 0, '=MAX(Sales[Amount])');
      await type(el, 9, 0, 'gone');
      await type(el, 0, 1, 'Net');
      el.undo();
      expect(raw(el, '0:1')).toBe('Amount');
      el.redo();
      el.undo();
      el.undo();
      expect(raw(el, '9:0')).toBe('=MAX(Sales[Amount])');
      expect(shown(el, '9:0')).toBe('30');
    });

    it('brings a filtered table back with its filter, also beside one on a plain range', async () => {
      const { el, id } = await salesTable();
      el.setFilter(range(0, 0, 3, 2), [{ col: 0, values: ['South'] }]);
      el.setFilter(range(5, 0, 7, 1), [{ col: 1, values: [''] }]);
      const before = [el.getFilters(), el.getWorkbook()];
      expect(before[0]).toHaveLength(2);
      el.removeTable(id);
      expect(el.getFilters()).toHaveLength(1);
      el.undo();
      expect([el.getFilters(), el.getWorkbook()]).toEqual(before);
      el.redo();
      expect(el.getFilters()).toHaveLength(1);
      // A co-editor's column before it: the filter is on the column it was on
      el.applyRemote({ id: 'b:1', ops: [{ type: 'structure', sheet: el.getWorkbook().sheets[0].id, axis: 'col', kind: 'insert', index: 0, count: 1 }], sequenced: true, source: 'user', applied: true });
      el.undo();
      expect(el.getFilters().find((f) => f.table)).toMatchObject({ range: range(0, 1, 3, 3), columns: [{ col: 1, values: ['South'] }] });
      // Without the other one, it stays on the range meanwhile
      el.removeFilter({ table: null });
      el.removeTable(id);
      expect(el.getFilters()).toMatchObject([{ columns: [{ col: 1, values: ['South'] }] }]);
      el.undo();
      expect(el.getFilters()).toMatchObject([{ table: id }]);
    });

    it('shows the header an inserted column gets', async () => {
      const { el } = await salesTable();
      const header = () => [raw(el, '0:1'), el.getData().get('0:1')?.displayValue, el.toCSV().split('\n')[0].trim(), cellEl(el, '0:1')?.textContent];
      const inserted = ['Column2', 'Column2', 'Region,Column2,Amount,Double'];
      el.insertColumns(1);
      await el.updateComplete;
      expect(header().slice(0, 3)).toEqual(inserted);
      expect(header()[3]).toContain('Column2');
      el.undo();
      expect(header()[1]).toBe('Amount');
      el.redo();
      expect(header().slice(0, 3)).toEqual(inserted);
      el.undo();
      el.applyRemote({ id: 'b:1', ops: [{ type: 'structure', sheet: el.getWorkbook().sheets[0].id, axis: 'col', kind: 'insert', index: 1, count: 1 }], sequenced: true, source: 'user', applied: true });
      expect(header().slice(0, 3)).toEqual(inserted);
    });

    it('undoes and redoes a header typed on a protected sheet, with the formulas that followed it', async () => {
      // One typed without the brackets a rename writes: undo puts it back as it was
      const { el } = await salesTable({ ...SALES, '9:0': '=SUM( Sales[Amount] )' });
      el.defineName('Total', '=SUM( Sales[Amount] )');
      el.addConditionalFormat({ range: range(1, 1, 3, 1), condition: { type: 'formula', formula: '=B2>AVERAGE( Sales[Amount] )' }, format: { bold: true } });
      const before = el.getWorkbook();
      el.setCellsUnlocked(range(0, 1, 1, 1), true);
      el.setSheetProtection('Sheet1', {});
      await type(el, 1, 1, '11');
      await type(el, 0, 1, 'Net');
      expect([raw(el, '0:1'), raw(el, '8:0')]).toEqual(['Net', '=SUM(Sales[Net])']);
      expect(el.isCommandAllowed('undo')).toBe(true);
      expect(el.undo()).toBe(true);
      const { conditionalFormats } = el.getWorkbook().sheets[0];
      expect([raw(el, '0:1'), raw(el, '8:0'), raw(el, '9:0')]).toEqual(['Amount', '=SUM(Sales[Amount])', '=SUM( Sales[Amount] )']);
      expect([el.getNames()[0].refersTo, conditionalFormats]).toEqual(['=SUM( Sales[Amount] )', before.sheets[0].conditionalFormats]);
      expect(el.redo()).toBe(true);
      expect(raw(el, '0:1')).toBe('Net');
      expect([el.undo(), el.undo()]).toEqual([true, true]);
      expect(raw(el, '1:1')).toBe('10');
      expect(el.canUndo).toBe(false);
    });

    it('does not undo the name of a column whose header is locked by now', async () => {
      const { el } = await salesTable();
      el.setCellsUnlocked(range(0, 1, 0, 1), true);
      el.setSheetProtection('Sheet1', {});
      await type(el, 0, 1, 'Net');
      el.setCellsUnlocked(range(0, 1, 0, 1), false);
      expect(el.isCommandAllowed('undo')).toBe(false);
      expect(el.undo()).toBe(false);
      expect(raw(el, '0:1')).toBe('Net');
    });

    it('lets the host veto and rewrite a header, and respects protection and validation', async () => {
      const { el } = await salesTable();
      const veto = (e: Event) => e.preventDefault();
      el.addEventListener('before-change', veto);
      await type(el, 0, 1, 'Net');
      expect(raw(el, '0:1')).toBe('Amount');
      el.removeEventListener('before-change', veto);
      el.addEventListener('before-table-change', (e) => {
        if ((e as CustomEvent<BeforeTableChangeDetail>).detail.action === 'rename-column') e.preventDefault();
      });
      await type(el, 0, 1, 'Net');
      expect(raw(el, '0:1')).toBe('Amount');
      el.setSheetProtection('Sheet1', {});
      el.setCellsUnlocked(range(4, 0, 4, 2), true);
      await type(el, 4, 0, 'West');
      expect(raw(el, '4:0')).toBe('West');
      expect(el.getTables()[0].range.end.row).toBe(3);
    });
  });

  describe('commands', () => {
    it('adds a row below, and above totals by inserting one', async () => {
      const { el, id } = await salesTable();
      const before = el.getWorkbook();
      await go(el, 2, 1);
      expect(el.addTableRow()).toBe(true);
      await el.updateComplete;
      expect(said(el)).toBe('Row 5 added to Sales');
      expect(raw(el, '4:2')).toBe('=B5*2');
      expect((el as unknown as Internals)._selection.activeCell).toEqual({ row: 4, col: 0 });
      el.updateTable(id, { totalsRow: true, totals: { Amount: 'average' } });
      expect(raw(el, '5:1')).toBe('=SUBTOTAL(101,Sales[Amount])');
      expect(raw(el, '5:0')).toBe('Total');
      expect(raw(el, '5:2')).toBe('=SUBTOTAL(109,Sales[Double])');
      expect(el.addTableRow()).toBe(true);
      await el.updateComplete;
      expect(said(el)).toBe('Row 6 inserted for Sales; the cells below moved down, beside the table too');
      expect(el.getTables()[0].range).toEqual(range(0, 0, 6, 2));
      expect(raw(el, '5:2')).toBe('=B6*2');
      expect(raw(el, '6:0')).toBe('Total');
      expect(before.sheets).toHaveLength(1);
    });

    it('moves merged cells below it down for a row or totals, and does not grow into them', async () => {
      const { el } = await salesTable();
      el.mergeCells(range(4, 0, 5, 1));
      const offered = vi.fn();
      el.addEventListener('before-table-change', offered);
      await type(el, 4, 0, 'Note');
      expect([el.getTables()[0].range.end.row, offered.mock.calls.length]).toEqual([3, 0]);
      await go(el, 3, 2);
      expect(el.addTableRow()).toBe(true);
      await el.updateComplete;
      expect(said(el)).toBe('Row 5 inserted for Sales; the cells below moved down, beside the table too');
      expect(el.getTables()[0].range).toEqual(range(0, 0, 4, 2));
      expect(el.getMergedRanges()).toEqual([range(5, 0, 6, 1)]);
      expect(raw(el, '5:0')).toBe('Note');
      expect((el as unknown as Internals)._selection.activeCell).toEqual({ row: 4, col: 0 });
      await type(el, 5, 0, '');
      await go(el, 1, 0);
      await press(el, 'F10', { shiftKey: true });
      ((await openMenu(el)).shadowRoot!.querySelector('[data-id="table-totals"]') as HTMLElement).click();
      await el.updateComplete;
      expect(el.getTables()[0]).toMatchObject({ totalsRow: true, range: range(0, 0, 5, 2) });
      expect(el.getMergedRanges()).toEqual([range(6, 0, 7, 1)]);
    });

    it('turns totals on by moving what is below down, and off again', async () => {
      const { el } = await salesTable({ ...SALES, '4:0': 'Note' });
      await go(el, 1, 0);
      expect(await press(el, 'F10', { shiftKey: true })).toBe(true);
      const menu = await openMenu(el);
      expect([...menu.shadowRoot!.querySelectorAll('[role="group"] .item')].map((i) => i.textContent!.trim())).toEqual([
        'Add row', 'Totals row', 'Filter buttons', 'Table options…', 'Convert to range',
      ]);
      (menu.shadowRoot!.querySelector('[data-id="table-totals"]') as HTMLElement).click();
      await el.updateComplete;
      expect(raw(el, '4:0')).toBe('Total');
      expect(raw(el, '5:0')).toBe('Note');
      expect(el.getTables()[0]).toMatchObject({ totalsRow: true, range: range(0, 0, 4, 2) });
    });

    it('converts to a range with plain references; undo brings the table and the formulas back', async () => {
      const { el, id } = await salesTable({ ...SALES, '1:2': '=Sales[@Amount]*2', '9:0': '=COUNTA(Sales[#Headers])' });
      await type(el, 10, 0, '=SUM(Sales[Amount])');
      const before = el.getWorkbook();
      expect(el.removeTable(id)).toBe(true);
      expect(raw(el, '8:0')).toBe('=SUM(Sheet1!$B$2:$B$4)');
      expect(raw(el, '1:2')).toBe('=$B2*2');
      expect(raw(el, '9:0')).toBe('=COUNTA(Sheet1!$A$1:$C$1)');
      expect(shown(el, '8:0')).toBe('60');
      const after = el.getWorkbook();
      el.undo();
      expect(el.getWorkbook()).toEqual(before);
      el.undo();
      expect(raw(el, '10:0')).toBe('');
      el.redo();
      el.redo();
      expect(el.getWorkbook()).toEqual(after);
    });

    it('moves its filter with it, and sorts its data without the totals', async () => {
      const { el, id } = await salesTable();
      el.updateTable(id, { totalsRow: true });
      await go(el, 2, 1);
      el.toggleFilter();
      expect(el.getFilter()!.range).toEqual(range(0, 0, 3, 2));
      expect(el.sortSelection('descending')).toBe(true);
      expect([raw(el, '1:0'), raw(el, '3:0'), raw(el, '4:0')]).toEqual(['East', 'North', 'Total']);
      el.addTableRow();
      expect(el.getFilter()!.range).toEqual(range(0, 0, 4, 2));
    });

    it('refuses to delete the header alone, and follows row and column changes with undo', async () => {
      const { el } = await salesTable();
      await go(el, 0, 0);
      expect(el.deleteSelectedRows()).toBe(false);
      await el.updateComplete;
      expect(said(el)).toMatch(/header or all rows of the table Sales/);
      const before = el.getWorkbook();
      await go(el, 0, 0, 5, 0);
      expect(el.deleteSelectedRows()).toBe(true);
      expect(el.getTables()).toEqual([]);
      expect(shown(el, '2:0')).toBe('#REF!');
      el.undo();
      expect(el.getWorkbook()).toEqual(before);
      expect(shown(el, '8:0')).toBe('60');
      await go(el, 0, 1);
      el.deleteSelectedColumns();
      expect(el.getTables()[0].columns).toEqual(['Region', 'Double']);
      expect(shown(el, '8:0')).toBe('#REF!');
      el.undo();
      expect(shown(el, '8:0')).toBe('60');
    });

    it('fills calculated columns in rows inserted into it', async () => {
      const { el } = await salesTable();
      await go(el, 2, 0);
      el.insertRowsAtSelection('above');
      expect(raw(el, '2:2')).toBe('=B3*2');
      expect(el.getTables()[0].range.end.row).toBe(4);
    });

    it('clips or drops what no longer fits when the host resizes the sheet', async () => {
      const { el } = await salesTable();
      el.rows = 3;
      await el.updateComplete;
      expect(el.getTables()[0].range).toEqual(range(0, 0, 2, 2));
      el.rows = 1;
      await el.updateComplete;
      expect(el.getTables()).toEqual([]);
    });
  });

  describe('formulas being typed', () => {
    it('writes the table’s names for the cells picked', async () => {
      const { el } = await salesTable();
      const pick = (el as unknown as { _refText(a: object, b?: object): string })._refText.bind(el);
      await go(el, 2, 4);
      await press(el, 'F2');
      expect(pick({ row: 1, col: 1 }, { row: 3, col: 1 })).toBe('Sales[Amount]');
      expect(pick({ row: 1, col: 1 }, { row: 3, col: 2 })).toBe('Sales[[Amount]:[Double]]');
      expect(pick({ row: 1, col: 0 }, { row: 3, col: 2 })).toBe('Sales');
      expect(pick({ row: 2, col: 1 })).toBe('B3');
      expect(pick({ row: 1, col: 1 }, { row: 2, col: 1 })).toBe('B2:B3');
      await press(el, 'Escape');
    });
  });

  describe('what is said and shown', () => {
    it('names the table on entering, the column when it changes, and leaving', async () => {
      const { el, id } = await salesTable();
      el.updateTable(id, { totalsRow: true });
      await go(el, 6, 1);
      await go(el, 3, 1);
      expect(status(el)).toBe('Sales table, 3 rows, 3 columns. Amount, B4: 30');
      await go(el, 2, 1);
      expect(status(el)).toBe('B3: 20');
      await go(el, 2, 2);
      expect(status(el)).toBe('Double, C3: 40');
      await go(el, 0, 2);
      expect(status(el)).toBe('C1: Double, column header, Sales table');
      await go(el, 4, 2);
      expect(status(el)).toBe('Double total, Sum, C5: 120');
      await go(el, 6, 2);
      expect(status(el)).toBe('Left Sales table, C7');
    });

    it('says once how to reach the commands', async () => {
      const el = await mount();
      await go(el, 7, 7);
      el.addTable(range(0, 0, 3, 2), { name: 'Sales' });
      await go(el, 1, 0);
      expect(status(el)).toBe('Sales table, 3 rows, 3 columns, Shift F10 for its commands. Region, A2: North');
      await go(el, 7, 7);
      await go(el, 1, 0);
      expect(status(el)).toBe('Sales table, 3 rows, 3 columns. Region, A2: North');
    });

    it('labels header and total cells for browse mode, and reads the headings', async () => {
      const { el, id } = await salesTable();
      el.updateTable(id, { totalsRow: true });
      await el.updateComplete;
      expect(cellEl(el, '0:1').textContent!.replace(/\s+/g, ' ').trim()).toContain(', column header, Sales table');
      expect(cellEl(el, '4:2').querySelector('.ls-object-label')!.textContent).toBe(', Double total, Sum');
      expect(cellEl(el, '2:1').querySelector('.ls-object-label')).toBeNull();
      expect(cellEl(el, '2:1').classList.contains('ls-table-band')).toBe(true);
      await go(el, 2, 1);
      await press(el, 'H', { altKey: true, shiftKey: true, code: 'KeyH' });
      expect(said(el)).toBe('B3, Amount, South: 20');
    });
  });

  describe('dialog', () => {
    it('creates a table from the block of cells around the active one', async () => {
      const el = await mount();
      await go(el, 2, 1);
      void el.openTableDialog();
      const d = await dialog(el);
      const field = (id: string) => d.shadowRoot!.querySelector(id) as HTMLInputElement;
      expect(field('#table-range').value).toBe('A1:C4');
      expect(field('#table-name').value).toBe('Table1');
      field('#table-name').value = 'A1';
      field('#table-name').dispatchEvent(new Event('input'));
      field('#table-save').click();
      await el.updateComplete;
      await d.updateComplete;
      const name = field('#table-name');
      expect(d.shadowRoot!.querySelector('#table-name-error')!.textContent).toMatch(/[Ss]tart with a letter/);
      expect(name.getAttribute('aria-invalid')).toBe('true');
      expect(name.getAttribute('aria-describedby')).toContain('table-name-error');
      expect(d.shadowRoot!.activeElement).toBe(name);
      // Said again when it is tried again with the focus still there
      const again = () => [...d.shadowRoot!.querySelectorAll('[role="status"]')].map((r) => r.textContent).join('');
      expect(again()).toBe('');
      field('#table-save').click();
      await vi.waitFor(() => expect(again()).toMatch(/[Ss]tart with a letter/));
      field('#table-name').value = 'Sales';
      field('#table-name').dispatchEvent(new Event('input'));
      await d.updateComplete;
      field('#table-totals-row').click();
      await d.updateComplete;
      field('#table-save').click();
      await el.updateComplete;
      await el.updateComplete;
      expect(el.shadowRoot!.querySelector('y11n-table-dialog')).toBeNull();
      expect(el.getTables()).toMatchObject([{ name: 'Sales', totalsRow: true, range: range(0, 0, 4, 2) }]);
      expect(el.getFilter()!.range).toEqual(range(0, 0, 3, 2));
    });

    it('changes name, style and totals of the table it is opened on', async () => {
      const { el, id } = await salesTable();
      el.updateTable(id, { totalsRow: true });
      await go(el, 1, 1);
      void el.openTableDialog();
      const d = await dialog(el);
      const field = (q: string) => d.shadowRoot!.querySelector(q) as HTMLInputElement;
      field('#table-name').value = 'Orders';
      field('#table-name').dispatchEvent(new Event('input'));
      const total = d.shadowRoot!.querySelector('#table-total-1') as HTMLSelectElement;
      total.value = 'max';
      total.dispatchEvent(new Event('change'));
      field('#table-bandedRows').click();
      await d.updateComplete;
      field('#table-save').click();
      await el.updateComplete;
      expect(el.getTables()[0]).toMatchObject({ name: 'Orders', style: { bandedRows: false } });
      expect(raw(el, '4:1')).toBe('=SUBTOTAL(104,Orders[Amount])');
      expect(raw(el, '8:0')).toBe('=SUM(Orders[Amount])');
    });
  });
});

async function openMenu(el: Y11nSpreadsheet): Promise<HTMLElement> {
  for (let i = 0; i < 50 && !el.shadowRoot!.querySelector('y11n-menu'); i++) await new Promise((r) => setTimeout(r, 10));
  const menu = el.shadowRoot!.querySelector('y11n-menu') as HTMLElement & { updateComplete: Promise<unknown> };
  await menu.updateComplete;
  return menu;
}
