// @vitest-environment jsdom
import { afterEach, describe, expect, it } from 'vitest';
import type { CellData, GridData, ProtectionChangeDetail } from '../types.js';
import type { Y11nSpreadsheet } from '../y11n-spreadsheet.js';
import '../y11n-spreadsheet.js';
import { TOOLBAR_ITEMS, type Y11nToolbar } from '../components/y11n-toolbar.js';
import '../components/y11n-toolbar.js';

/** Sheet protection: locked by default, `unlocked` cells stay editable, structure protection for the workbook. */

function data(entries: Record<string, string | Partial<CellData>>): GridData {
  const map: GridData = new Map();
  for (const [key, value] of Object.entries(entries)) {
    const cell = typeof value === 'string' ? { rawValue: value } : value;
    const rawValue = cell.rawValue ?? '';
    const type = rawValue !== '' && !isNaN(Number(rawValue)) ? 'number' : 'text';
    map.set(key, { displayValue: rawValue, type, ...cell, rawValue } as CellData);
  }
  return map;
}

async function createSpreadsheet(rows = 20, cols = 6): Promise<Y11nSpreadsheet> {
  const el = document.createElement('y11n-spreadsheet') as Y11nSpreadsheet;
  el.rows = rows;
  el.cols = cols;
  document.body.appendChild(el);
  await el.updateComplete;
  return el;
}

const grid = (el: Y11nSpreadsheet) => el.shadowRoot!.querySelector('.ls-grid') as HTMLElement;
/** What the grid last announced, once rendered. */
async function said(el: Y11nSpreadsheet): Promise<string> {
  await el.updateComplete;
  return el.shadowRoot!.querySelector('[role="log"]')!.textContent!.trim();
}
const raw = (el: Y11nSpreadsheet, key: string) => el.getData().get(key)?.rawValue ?? '';
const cellEl = (el: Y11nSpreadsheet, key: string) =>
  el.shadowRoot!.querySelector(`.ls-cell[data-key="${key}"]`) as HTMLElement;
const editor = (el: Y11nSpreadsheet) => el.shadowRoot!.querySelector('#editor') as HTMLInputElement;
const isEditing = (el: Y11nSpreadsheet) => (el as unknown as { _isEditing: boolean })._isEditing;

/** Select like the Name Box does, and let its focus move settle before typing. */
async function go(el: Y11nSpreadsheet, ref: string) {
  el.goTo(ref);
  await el.updateComplete;
  await new Promise((resolve) => setTimeout(resolve));
}

async function type(el: Y11nSpreadsheet, text: string) {
  await press(el, 'F2');
  editor(el).value = text;
  editor(el).dispatchEvent(new Event('input', { bubbles: true }));
  await el.updateComplete;
  editor(el).dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true, composed: true }));
  await el.updateComplete;
}

/** A1:B2 filled, B1 and an empty B3 unlocked, Sheet1 protected. */
async function protectedSheet(): Promise<Y11nSpreadsheet> {
  const el = await createSpreadsheet();
  el.setData(
    data({
      '0:0': 'a',
      '0:1': { rawValue: 'b', unlocked: true },
      '1:0': '1',
      '1:1': '2',
      '2:1': { rawValue: '', unlocked: true },
    })
  );
  el.setSheetProtection('Sheet1', {});
  await el.updateComplete;
  return el;
}
const range = (r1: number, c1: number, r2: number, c2: number) => ({
  start: { row: r1, col: c1 },
  end: { row: r2, col: c2 },
});

async function press(el: Y11nSpreadsheet, key: string, mods: KeyboardEventInit = {}) {
  grid(el).dispatchEvent(new KeyboardEvent('keydown', { key, bubbles: true, composed: true, ...mods }));
  await el.updateComplete;
}

describe('sheet protection', () => {
  let sheet: Y11nSpreadsheet;

  afterEach(() => sheet?.remove());

  describe('the unlocked flag', () => {
    it('stays on a cell whose value is cleared', async () => {
      sheet = await createSpreadsheet();
      sheet.setData(data({ '0:0': { rawValue: 'a', unlocked: true } }));
      await go(sheet, 'A1');
      await press(sheet, 'Delete');
      expect(sheet.getData().get('0:0')).toMatchObject({ rawValue: '', unlocked: true });
    });

    it('moves with its cell when rows are inserted, also between cells of the same value', async () => {
      sheet = await createSpreadsheet();
      sheet.setData(data({ '0:0': 'x', '1:0': { rawValue: 'x', unlocked: true }, '3:0': { rawValue: '', unlocked: true } }));
      sheet.insertRows(0);
      const cells = sheet.getData();
      expect(cells.get('1:0')?.unlocked).toBeUndefined();
      expect(cells.get('2:0')).toMatchObject({ rawValue: 'x', unlocked: true });
      expect(cells.has('3:0')).toBe(false);
      expect(cells.get('4:0')).toMatchObject({ rawValue: '', unlocked: true });
      sheet.undo();
      expect(sheet.getData().get('1:0')).toMatchObject({ rawValue: 'x', unlocked: true });
      expect(sheet.getData().get('0:0')?.unlocked).toBeUndefined();
    });

    it('moves with its cell when sorted, also between cells of the same value', async () => {
      sheet = await createSpreadsheet();
      sheet.setData(data({ '0:0': 'b', '0:1': 'x', '1:0': 'a', '1:1': { rawValue: 'x', unlocked: true } }));
      sheet.sort(range(0, 0, 1, 1), { col: 0 });
      const cells = sheet.getData();
      expect(cells.get('0:1')).toMatchObject({ rawValue: 'x', unlocked: true });
      expect(cells.get('1:1')?.unlocked).toBeUndefined();
    });
  });

  describe('API', () => {
    it('protects and unprotects a sheet, firing protection-change', async () => {
      sheet = await createSpreadsheet();
      const events: ProtectionChangeDetail[] = [];
      sheet.addEventListener('protection-change', (e) => events.push((e as CustomEvent<ProtectionChangeDetail>).detail));
      expect(sheet.getSheetProtection('Sheet1')).toBeNull();
      sheet.setSheetProtection('sheet1', { allowFilter: false });
      expect(sheet.getSheetProtection('Sheet1')).toEqual({ allowFilter: false });
      // A copy
      sheet.getSheetProtection('Sheet1')!.allowFilter = true;
      expect(sheet.getSheetProtection('Sheet1')).toEqual({ allowFilter: false });
      sheet.setSheetProtection('Sheet1', null);
      expect(sheet.getSheetProtection('Sheet1')).toBeNull();
      expect(events).toEqual([
        { kind: 'sheet', sheet: 'Sheet1', protection: { allowFilter: false }, structureProtected: false },
        { kind: 'sheet', sheet: 'Sheet1', protection: null, structureProtected: false },
      ]);
      expect(() => sheet.setSheetProtection('Nope', {})).toThrow(RangeError);
      expect(() => sheet.getSheetProtection('Nope')).toThrow(RangeError);
    });

    it('protects a sheet that is not shown, and keeps the protection through sheet switches and renames', async () => {
      sheet = await createSpreadsheet();
      sheet.addSheet('Data');
      sheet.setSheetProtection('Data', {});
      expect(sheet.getSheetProtection('Sheet1')).toBeNull();
      sheet.activeSheet = 'Data';
      expect(sheet.getSheetProtection('Data')).toEqual({});
      sheet.renameSheet('Data', 'Rates');
      sheet.activeSheet = 'Sheet1';
      expect(sheet.getSheetProtection('Rates')).toEqual({});
    });

    it('drops the undo history of the sheet whose protection changes, not that of others', async () => {
      sheet = await createSpreadsheet();
      sheet.addSheet('Other', { activate: true });
      sheet.setCellsUnlocked(range(0, 0, 0, 0), true);
      await go(sheet, 'A1');
      await type(sheet, 'x');
      sheet.activeSheet = 'Sheet1';
      await go(sheet, 'A1');
      await type(sheet, 'y');
      expect(sheet.canUndo).toBe(true);
      sheet.setSheetProtection('Sheet1', {});
      // Only Other's edit is left
      expect(sheet.undo()).toBe(true);
      expect(sheet.activeSheet).toBe('Other');
      expect(sheet.canUndo).toBe(false);
      expect(raw(sheet, '0:0')).toBe('');
    });

    it('unlocks and locks cells, keeping empty unlocked cells, without an undo step', async () => {
      sheet = await createSpreadsheet();
      sheet.setData(data({ '0:0': 'a', '1:1': { rawValue: '', format: { bold: true } } }));
      const events: ProtectionChangeDetail[] = [];
      sheet.addEventListener('protection-change', (e) => events.push((e as CustomEvent<ProtectionChangeDetail>).detail));
      sheet.setCellsUnlocked(range(0, 0, 1, 1), true);
      const cells = sheet.getData();
      expect(cells.get('0:0')).toMatchObject({ rawValue: 'a', unlocked: true });
      expect(cells.get('0:1')).toMatchObject({ rawValue: '', unlocked: true });
      expect(cells.get('1:1')).toMatchObject({ format: { bold: true }, unlocked: true });
      expect(sheet.canUndo).toBe(false);
      sheet.setCellsUnlocked(range(0, 0, 1, 1), false);
      const after = sheet.getData();
      expect(after.get('0:0')).toEqual(expect.not.objectContaining({ unlocked: true }));
      expect(after.has('0:1')).toBe(false);
      expect(after.get('1:1')).toEqual({ rawValue: '', displayValue: '', type: 'text', format: { bold: true } });
      expect(events.map((e) => [e.kind, e.sheet, e.range, e.unlocked])).toEqual([
        ['cells', 'Sheet1', range(0, 0, 1, 1), true],
        ['cells', 'Sheet1', range(0, 0, 1, 1), false],
      ]);
      expect(() => sheet.setCellsUnlocked(range(0, 0, 99, 0), true)).toThrow(RangeError);
    });

    it('unlocks cells on a sheet that is not shown', async () => {
      sheet = await createSpreadsheet();
      sheet.addSheet('Data', { rows: 5, cols: 2 });
      sheet.setCellsUnlocked(range(4, 1, 4, 1), true, 'Data');
      expect(sheet.getSheetData('Data').get('4:1')).toMatchObject({ unlocked: true });
      expect(sheet.getData().has('4:1')).toBe(false);
      expect(() => sheet.setCellsUnlocked(range(5, 0, 5, 0), true, 'Data')).toThrow(RangeError);
    });
  });

  describe('cells on a protected sheet', () => {
    it('refuses to edit a locked cell, also an empty one, and says the sheet is protected', async () => {
      sheet = await protectedSheet();
      await go(sheet, 'A1');
      await press(sheet, 'x');
      expect(isEditing(sheet)).toBe(false);
      expect(await said(sheet)).toBe('A1 is locked: Sheet1 is protected');
      await go(sheet, 'C5');
      await press(sheet, 'F2');
      expect(isEditing(sheet)).toBe(false);
    });

    it('edits an unlocked cell, also an empty one', async () => {
      sheet = await protectedSheet();
      await go(sheet, 'B1');
      await type(sheet, 'new');
      expect(raw(sheet, '0:1')).toBe('new');
      expect(sheet.getData().get('0:1')?.unlocked).toBe(true);
      await go(sheet, 'B3');
      await type(sheet, '5');
      expect(raw(sheet, '2:1')).toBe('5');
    });

    it('leaves locked cells alone when clearing, pasting or filling over them, and says why', async () => {
      sheet = await protectedSheet();
      await go(sheet, 'A1:B2');
      await press(sheet, 'Delete');
      expect(raw(sheet, '0:0')).toBe('a');
      expect(raw(sheet, '0:1')).toBe('');
      expect(raw(sheet, '1:1')).toBe('2');
      expect(await said(sheet)).toBe('3 locked cells were not changed: Sheet1 is protected');
      await go(sheet, 'A2:A3');
      await press(sheet, 'd', { ctrlKey: true });
      expect(raw(sheet, '2:0')).toBe('');
      expect(await said(sheet)).toBe('1 locked cell was not changed: Sheet1 is protected');
    });

    it('formats only the unlocked cells', async () => {
      sheet = await protectedSheet();
      await go(sheet, 'A1:B1');
      sheet.toggleFormat('bold');
      await sheet.updateComplete;
      expect(sheet.getCellFormat('0:0')).toBeUndefined();
      expect(sheet.getCellFormat('0:1')).toEqual({ bold: true });
      expect(await said(sheet)).toBe('1 locked cell was not changed: Sheet1 is protected');
    });

    it('marks locked cells and the formula bar read-only, and hides the fill handle on a locked cell', async () => {
      sheet = await protectedSheet();
      await go(sheet, 'A1');
      await sheet.updateComplete;
      expect(cellEl(sheet, '0:0').getAttribute('aria-readonly')).toBe('true');
      expect(cellEl(sheet, '0:1').getAttribute('aria-readonly')).toBe('false');
      expect(cellEl(sheet, '4:4').getAttribute('aria-readonly')).toBe('true');
      expect(cellEl(sheet, '2:1').getAttribute('aria-readonly')).toBe('false');
      expect(sheet.shadowRoot!.querySelector('.ls-fill-handle')).toBeNull();
      const bar = sheet.shadowRoot!.querySelector('y11n-formula-bar') as unknown as { readOnly: boolean };
      expect(bar.readOnly).toBe(true);
      await go(sheet, 'B1');
      await sheet.updateComplete;
      expect(bar.readOnly).toBe(false);
      expect(cellEl(sheet, '0:1').querySelector('.ls-fill-handle')).not.toBeNull();
      // Unprotected: nothing is read-only
      sheet.setSheetProtection('Sheet1', null);
      await sheet.updateComplete;
      expect(cellEl(sheet, '0:0').getAttribute('aria-readonly')).toBe('false');
    });

    it('marks the grid read-only when no cell of a protected sheet is unlocked', async () => {
      sheet = await protectedSheet();
      expect(grid(sheet).getAttribute('aria-readonly')).toBe('false');
      sheet.setCellsUnlocked(range(0, 0, 19, 5), false);
      await sheet.updateComplete;
      expect(grid(sheet).getAttribute('aria-readonly')).toBe('true');
      sheet.setCellsUnlocked(range(3, 3, 3, 3), true);
      await sheet.updateComplete;
      expect(grid(sheet).getAttribute('aria-readonly')).toBe('false');
      sheet.setSheetProtection('Sheet1', null);
      sheet.setCellsUnlocked(range(0, 0, 19, 5), false);
      await sheet.updateComplete;
      expect(grid(sheet).getAttribute('aria-readonly')).toBe('false');
    });

    it('cancels an edit of a cell that becomes locked', async () => {
      sheet = await createSpreadsheet();
      await go(sheet, 'A1');
      await press(sheet, 'F2');
      expect(isEditing(sheet)).toBe(true);
      sheet.setSheetProtection('Sheet1', {});
      await sheet.updateComplete;
      expect(isEditing(sheet)).toBe(false);
      expect(raw(sheet, '0:0')).toBe('');
    });

    it('says a sheet is protected when the user switches to it', async () => {
      sheet = await createSpreadsheet();
      sheet.addSheet('Rates');
      sheet.setSheetProtection('Rates', {});
      await sheet.updateComplete;
      await press(sheet, 'PageDown', { ctrlKey: true });
      expect(sheet.activeSheet).toBe('Rates');
      expect(await said(sheet)).toBe('Rates, sheet 2 of 2, protected');
    });

    it('lets programmatic changes through', async () => {
      sheet = await protectedSheet();
      sheet.setCellFormat('0:0', { bold: true });
      sheet.insertRows(0);
      expect(sheet.getCellFormat('1:0')).toEqual({ bold: true });
      expect(raw(sheet, '1:0')).toBe('a');
    });
  });

  describe('commands on a protected sheet', () => {
    it('refuses to insert or delete rows and columns, saying why', async () => {
      sheet = await protectedSheet();
      await go(sheet, 'B1');
      expect(sheet.insertRowsAtSelection()).toBe(false);
      expect(await said(sheet)).toBe('Cannot insert rows: Sheet1 is protected');
      expect(sheet.deleteSelectedColumns()).toBe(false);
      expect(await said(sheet)).toBe('Cannot delete columns: Sheet1 is protected');
      // The keyboard way, on whole rows
      await press(sheet, ' ', { shiftKey: true });
      await press(sheet, '+', { ctrlKey: true, shiftKey: true, code: 'Equal' });
      expect(await said(sheet)).toBe('Cannot insert rows: Sheet1 is protected');
      expect(raw(sheet, '0:1')).toBe('b');
      expect(sheet.canUndo).toBe(false);
    });

    it('sorts only when every cell to move is unlocked', async () => {
      sheet = await createSpreadsheet();
      sheet.setData(data({ '0:0': 'b', '1:0': 'a', '0:2': 'z', '1:2': 'y' }));
      sheet.setCellsUnlocked(range(0, 0, 1, 0), true);
      sheet.setSheetProtection('Sheet1', {});
      await go(sheet, 'A1:A2');
      expect(sheet.sortSelection()).toBe(true);
      expect(raw(sheet, '0:0')).toBe('a');
      await go(sheet, 'C1:C2');
      expect(sheet.sortSelection()).toBe(false);
      expect(raw(sheet, '0:2')).toBe('z');
      expect(await said(sheet)).toBe('Cannot sort: Sheet1 is protected and the rows to move contain locked cells');
    });

    it('refuses conditional-format changes and opens the rule manager read-only', async () => {
      sheet = await protectedSheet();
      sheet.addConditionalFormat({ range: range(0, 0, 1, 1), condition: { type: 'duplicates' }, format: { bold: true } });
      await go(sheet, 'B1');
      expect(sheet.applyConditionalFormatPreset('duplicates')).toBeNull();
      expect(await said(sheet)).toBe('Cannot change conditional formats: Sheet1 is protected');
      expect(sheet.clearSelectionConditionalFormats()).toBe(false);
      expect(await said(sheet)).toBe('Cannot change conditional formats: Sheet1 is protected');
      expect(sheet.getConditionalFormats()).toHaveLength(1);
      await sheet.openConditionalFormatManager();
      const dialog = sheet.shadowRoot!.querySelector('y11n-conditional-format-dialog') as unknown as {
        readOnly: boolean;
        dispatchEvent(e: Event): boolean;
      };
      expect(dialog.readOnly).toBe(true);
      const id = sheet.getConditionalFormats()[0].id;
      dialog.dispatchEvent(new CustomEvent('cf-remove', { detail: { id }, bubbles: true, composed: true }));
      expect(sheet.getConditionalFormats()).toHaveLength(1);
    });

    it('filters, unless the protection disallows it', async () => {
      sheet = await protectedSheet();
      await go(sheet, 'A1');
      expect(sheet.toggleFilter()).toBe(true);
      expect(sheet.getFilter()).not.toBeNull();
      sheet.setSheetProtection('Sheet1', { allowFilter: false });
      expect(sheet.toggleFilter()).toBe(false);
      expect(sheet.getFilter()).not.toBeNull();
      expect(await said(sheet)).toBe('Cannot filter: Sheet1 is protected');
      expect(await sheet.openFilterMenu(0)).toBe(false);
      // Programmatic filtering is not restricted
      sheet.removeFilter();
      expect(sheet.getFilter()).toBeNull();
    });

    it('freezes panes and resizes columns', async () => {
      sheet = await protectedSheet();
      await go(sheet, 'B2');
      expect(sheet.freezePanesAsUser()).toBe(true);
      expect(sheet.frozenRows).toBe(1);
      sheet.autoFitSelectedColumns();
    });

    it('refuses to undo or redo a change to a cell that is now locked', async () => {
      sheet = await protectedSheet();
      await go(sheet, 'B1');
      await type(sheet, 'new');
      expect(raw(sheet, '0:1')).toBe('new');
      sheet.setCellsUnlocked(range(0, 1, 0, 1), false);
      expect(sheet.undo()).toBe(false);
      expect(raw(sheet, '0:1')).toBe('new');
      expect(await said(sheet)).toBe('Cannot undo: Sheet1 is protected');
      expect(sheet.canUndo).toBe(true);
      sheet.setCellsUnlocked(range(0, 1, 0, 1), true);
      expect(sheet.undo()).toBe(true);
      expect(raw(sheet, '0:1')).toBe('b');
      sheet.setCellsUnlocked(range(0, 1, 0, 1), false);
      expect(sheet.redo()).toBe(false);
      expect(await said(sheet)).toBe('Cannot redo: Sheet1 is protected');
    });

    it('refuses to undo a change on another sheet whose cell is now locked, staying where it is', async () => {
      sheet = await createSpreadsheet();
      sheet.addSheet('Rates');
      sheet.setCellsUnlocked(range(0, 0, 0, 0), true);
      sheet.setSheetProtection('Sheet1', {});
      await go(sheet, 'A1');
      await type(sheet, 'x');
      sheet.activeSheet = 'Rates';
      await go(sheet, 'A1');
      await type(sheet, 'y');
      sheet.setCellsUnlocked(range(0, 0, 0, 0), false, 'Sheet1');
      expect(sheet.undo()).toBe(true);
      expect(sheet.undo()).toBe(false);
      expect(sheet.activeSheet).toBe('Rates');
      expect(await said(sheet)).toBe('Cannot undo: Sheet1 is protected');
      expect(sheet.getSheetData('Sheet1').get('0:0')?.rawValue).toBe('x');
    });
  });

  describe('structure protection', () => {
    const tabsOf = (el: Y11nSpreadsheet) =>
      el.shadowRoot!.querySelector('y11n-sheet-tabs') as HTMLElement & { readOnly: boolean };

    it('is a reflected property that fires protection-change', async () => {
      sheet = await createSpreadsheet();
      const events: ProtectionChangeDetail[] = [];
      sheet.addEventListener('protection-change', (e) => events.push((e as CustomEvent<ProtectionChangeDetail>).detail));
      sheet.structureProtected = true;
      sheet.structureProtected = true;
      await sheet.updateComplete;
      expect(sheet.hasAttribute('structure-protected')).toBe(true);
      sheet.removeAttribute('structure-protected');
      expect(sheet.structureProtected).toBe(false);
      expect(events).toEqual([
        { kind: 'structure', sheet: null, protection: null, structureProtected: true },
        { kind: 'structure', sheet: null, protection: null, structureProtected: false },
      ]);
    });

    it('makes the sheet tabs read-only and refuses their sheet changes, but not switching', async () => {
      sheet = await createSpreadsheet();
      sheet.sheetTabs = true;
      sheet.addSheet('Rates');
      sheet.structureProtected = true;
      await sheet.updateComplete;
      const tabs = tabsOf(sheet);
      expect(tabs.readOnly).toBe(true);
      const fire = (type: string, detail: unknown) =>
        tabs.dispatchEvent(new CustomEvent(type, { detail, bubbles: true, composed: true }));
      const rates = sheet.getSheetInfo()[1];
      const internalId = (sheet as unknown as { _sheets: Array<{ id: number; uid: string }> })._sheets.find(
        (s) => s.uid === rates.id
      )!.id;
      fire('sheet-add', undefined);
      expect(await said(sheet)).toBe('Cannot add sheets: the workbook structure is protected');
      fire('sheet-rename', { id: internalId, name: 'Other' });
      expect(await said(sheet)).toBe('Cannot rename sheets: the workbook structure is protected');
      fire('sheet-remove', { id: internalId });
      fire('sheet-move', { id: internalId, index: 0 });
      expect(sheet.sheets).toEqual(['Sheet1', 'Rates']);
      fire('sheet-select', { id: internalId });
      expect(sheet.activeSheet).toBe('Rates');
      // Programmatic calls are not restricted
      sheet.addSheet('More');
      sheet.renameSheet('More', 'Most');
      expect(sheet.sheets).toEqual(['Sheet1', 'Rates', 'Most']);
    });

    it('shows which sheets are protected on their tabs', async () => {
      sheet = await createSpreadsheet();
      sheet.addSheet('Rates');
      sheet.setSheetProtection('Rates', {});
      await sheet.updateComplete;
      const tabs = tabsOf(sheet) as unknown as { sheets: Array<{ name: string; protected?: boolean }> };
      expect(tabs.sheets.map((t) => [t.name, !!t.protected])).toEqual([
        ['Sheet1', false],
        ['Rates', true],
      ]);
    });

    it('refuses user changes to names, in the name manager and the Name Box', async () => {
      sheet = await createSpreadsheet();
      sheet.structureProtected = true;
      await sheet.openNameManager();
      const manager = sheet.shadowRoot!.querySelector('y11n-name-manager') as HTMLElement & { readOnly: boolean };
      expect(manager.readOnly).toBe(true);
      manager.dispatchEvent(
        new CustomEvent('name-save', { detail: { name: 'Rate', refersTo: '=0.2', sheet: 'Sheet1' }, bubbles: true, composed: true })
      );
      expect(sheet.getNames()).toEqual([]);
      sheet.closeNameManager();
      const bar = sheet.shadowRoot!.querySelector('y11n-formula-bar')!;
      bar.dispatchEvent(new CustomEvent('name-box-commit', { detail: { value: 'Total' }, bubbles: true, composed: true }));
      expect(sheet.getNames()).toEqual([]);
      expect(await said(sheet)).toBe('Cannot change names: the workbook structure is protected');
      sheet.defineName('Rate', '=0.2');
      expect(sheet.getNames().map((n) => n.name)).toEqual(['Rate']);
    });
  });

  describe('isCommandAllowed and the toolbar', () => {
    it('allows everything on a sheet that is not protected, and only viewing in read-only mode', async () => {
      sheet = await createSpreadsheet();
      sheet.setData(data({ '0:0': 'a' }));
      await go(sheet, 'A1');
      await type(sheet, 'b');
      const allowed = () => TOOLBAR_ITEMS.filter((item) => sheet.isCommandAllowed(item));
      expect(allowed()).toEqual(TOOLBAR_ITEMS.filter((item) => item !== 'redo'));
      sheet.readOnly = true;
      expect(allowed()).toEqual(['copy', 'autoFit', 'filter', 'reapplyFilter', 'whatIf', 'comments', 'freeze', 'find', 'names']);
    });

    it('on a protected sheet, allows writing to the selection only where it has an unlocked cell', async () => {
      sheet = await protectedSheet();
      const allowed = () => TOOLBAR_ITEMS.filter((item) => sheet.isCommandAllowed(item));
      // A pivot table can go on a sheet of its own
      const viewing = ['copy', 'autoFit', 'filter', 'reapplyFilter', 'whatIf', 'pivotTable', 'comments', 'freeze', 'find', 'names'];
      await go(sheet, 'A1:A2');
      expect(allowed()).toEqual(viewing);
      await go(sheet, 'A1:B1');
      const writing = allowed().filter((item) => !viewing.includes(item));
      expect(writing).toEqual([
        'cut', 'paste', 'pasteSpecial', 'bold', 'italic', 'underline', 'strikethrough', 'fontFamily', 'fontSize', 'textColor',
        'backgroundColor', 'borders', 'textAlign', 'verticalAlign', 'wrap', 'numberFormat', 'decreaseDecimals',
        'increaseDecimals', 'clearFormat', 'sortAscending', 'sortDescending', 'list', 'autoSum',
      ]);
      expect(sheet.isCommandAllowed('insertRowAbove')).toBe(false);
      expect(sheet.isCommandAllowed('deleteColumn')).toBe(false);
      sheet.setSheetProtection('Sheet1', { allowFilter: false });
      expect(sheet.isCommandAllowed('filter')).toBe(false);
      expect(sheet.isCommandAllowed('reapplyFilter')).toBe(false);
    });

    it('allows undo only when the step to undo is allowed', async () => {
      sheet = await protectedSheet();
      await go(sheet, 'B1');
      await type(sheet, 'new');
      expect(sheet.isCommandAllowed('undo')).toBe(true);
      sheet.setCellsUnlocked(range(0, 1, 0, 1), false);
      expect(sheet.isCommandAllowed('undo')).toBe(false);
      expect(sheet.canUndo).toBe(true);
    });

    it('disables the toolbar controls the grid does not allow, following protection-change', async () => {
      sheet = await protectedSheet();
      const toolbar = document.createElement('y11n-toolbar') as Y11nToolbar;
      document.body.appendChild(toolbar);
      try {
        toolbar.target = sheet;
        await go(sheet, 'A1');
        await new Promise((resolve) => setTimeout(resolve));
        await toolbar.updateComplete;
        const enabled = () =>
          [...toolbar.shadowRoot!.querySelectorAll<HTMLElement>('[data-item]')]
            .filter((el) => !el.matches(':disabled'))
            .map((el) => el.getAttribute('aria-label'));
        expect(enabled()).toEqual(['Copy', 'Fit column width', 'Filter', 'What-if analysis', 'Pivot table', 'Comments', 'Freeze panes', 'Find', 'Name manager']);
        sheet.setSheetProtection('Sheet1', { allowFilter: false });
        await new Promise((resolve) => setTimeout(resolve));
        await toolbar.updateComplete;
        expect(enabled()).not.toContain('Filter');
        sheet.setSheetProtection('Sheet1', null);
        await new Promise((resolve) => setTimeout(resolve));
        await toolbar.updateComplete;
        expect(enabled()).toContain('Insert rows or columns');
        expect(enabled()).toContain('Bold');
      } finally {
        toolbar.remove();
      }
    });
  });
});
