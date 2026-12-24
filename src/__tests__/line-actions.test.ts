// @vitest-environment jsdom
/** Resizing, hiding and showing rows and columns as the user does. */
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import type { OperationDetail, RowResizeDetail, VisibilityChangeDetail } from '../types.js';
import type { Y11nMenu } from '../components/y11n-menu.js';
import type { Y11nSizeDialog } from '../components/y11n-size-dialog.js';
import type { Y11nSpreadsheet } from '../y11n-spreadsheet.js';
import { cellEl, mount as mountGrid } from './object-helpers.js';

afterEach(() => {
  document.body.innerHTML = '';
  vi.restoreAllMocks();
});

async function mount(cells: Record<string, string>, rows = 20, cols = 8): Promise<Y11nSpreadsheet> {
  const el = await mountGrid(cells);
  Object.assign(el, { rows, cols });
  await el.updateComplete;
  return el;
}

async function go(el: Y11nSpreadsheet, to: string): Promise<void> {
  el.goTo(to);
  await el.updateComplete;
  await el.updateComplete;
}

const find = <T extends HTMLElement>(el: Y11nSpreadsheet, selector: string) => el.shadowRoot!.querySelector<T>(selector);
const said = (el: Y11nSpreadsheet) => find(el, '[role=log]')!.textContent!.trim();
const status = (el: Y11nSpreadsheet) => find(el, '.sr-only[role=status]')!.textContent!.trim();
const row = (el: Y11nSpreadsheet, index: number) => find(el, `[data-header-row="${index}"]`)!;
const col = (el: Y11nSpreadsheet, index: number) => find(el, `[data-header-col="${index}"]`)!;

async function key(el: Y11nSpreadsheet, code: string, more: KeyboardEventInit = {}): Promise<KeyboardEvent> {
  const event = new KeyboardEvent('keydown', { code, key: code.replace('Digit', ''), bubbles: true, composed: true, cancelable: true, ...more });
  find(el, '.ls-grid')!.dispatchEvent(event);
  await el.updateComplete;
  await el.updateComplete;
  return event;
}
const HIDE = ['Digit9', { ctrlKey: true }] as const;
const SHOW = ['Digit9', { ctrlKey: true, shiftKey: true }] as const;

function selectLines(el: Y11nSpreadsheet, axis: 'row' | 'col', from: number, to: number): void {
  const selection = (el as unknown as { _selection: { selectRows(a: number, b: number): void; selectColumns(a: number, b: number): void } })._selection;
  if (axis === 'row') selection.selectRows(from, to);
  else selection.selectColumns(from, to);
}

async function eventually<T>(get: () => T | null | undefined): Promise<T> {
  for (let i = 0; i < 200; i++) {
    const found = get();
    if (found) return found;
    await new Promise((resolve) => setTimeout(resolve, 5));
  }
  throw new Error('never there');
}

/** The menu of what is selected. */
async function menuOf(el: Y11nSpreadsheet, target?: HTMLElement) {
  (target ?? find(el, '.active-cell')!).dispatchEvent(new MouseEvent('contextmenu', { bubbles: true, composed: true, cancelable: true }));
  const menu = await eventually(() => {
    const found = find<Y11nMenu>(el, 'y11n-menu');
    return found?.shadowRoot?.querySelector('[role^=menuitem]') ? found : null;
  });
  const item = (id: string) => menu.shadowRoot!.querySelector<HTMLElement>(`[data-id="${id}"]`);
  return {
    item,
    disabled: (id: string) => item(id)!.getAttribute('aria-disabled') === 'true',
    choose: async (id: string) => {
      item(id)!.click();
      await el.updateComplete;
      await el.updateComplete;
    },
  };
}

async function sizeDialog(el: Y11nSpreadsheet) {
  const dialog = await eventually(() => {
    const found = find<Y11nSizeDialog>(el, 'y11n-size-dialog');
    return found?.shadowRoot?.querySelector('input') ? found : null;
  });
  const input = dialog.shadowRoot!.querySelector('input')!;
  return {
    dialog,
    input,
    save: async (text: string) => {
      input.value = text;
      input.dispatchEvent(new InputEvent('input', { bubbles: true }));
      dialog.shadowRoot!.querySelector('form')!.dispatchEvent(new SubmitEvent('submit', { cancelable: true }));
      await dialog.updateComplete;
      await el.updateComplete;
    },
  };
}

function drag(el: Y11nSpreadsheet, index: number, by: number, end: 'pointerup' | 'Escape' | null = 'pointerup'): void {
  const at = (type: string, clientY: number) => new PointerEvent(type, { button: 0, clientY, bubbles: true, composed: true, cancelable: true });
  find(el, `[data-resize-row="${index}"]`)!.dispatchEvent(at('pointerdown', 100));
  document.dispatchEvent(at('pointermove', 100 + by));
  if (end === 'pointerup') document.dispatchEvent(at('pointerup', 100 + by));
  else if (end) document.dispatchEvent(new KeyboardEvent('keydown', { key: end, bubbles: true, cancelable: true }));
}

describe('hiding and showing', () => {
  it('hides the selected rows with Ctrl+9 and shows them from beside them with Ctrl+Shift+9', async () => {
    const el = await mount({ '3:0': 'here' });
    const fired: VisibilityChangeDetail[] = [];
    el.addEventListener('visibility-change', (e) => fired.push((e as CustomEvent<VisibilityChangeDetail>).detail));
    await go(el, 'A5:A8');
    const event = await key(el, ...HIDE);
    expect(event.defaultPrevented).toBe(true);
    expect(said(el)).toBe('Rows 5 to 8 hidden');
    expect(fired).toEqual([{ axis: 'row', hidden: [[4, 7]], source: 'user' }]);
    expect(find(el, '.active-cell')!.dataset.key).toBe('8:0');
    expect(el.shadowRoot!.activeElement).toBe(cellEl(el, '8:0'));
    // The headers on both sides say so
    expect(row(el, 3).getAttribute('aria-label')).toBe('Row 4, rows 5 to 8 hidden below');
    expect(row(el, 8).getAttribute('aria-label')).toBe('Row 9, rows 5 to 8 hidden above');
    expect(row(el, 9).getAttribute('aria-label')).toBe('Row 10');
    expect([...row(el, 3).classList]).toContain('gap-after');
    expect([...row(el, 8).classList]).toContain('gap-before');

    await key(el, ...SHOW);
    expect(said(el)).toBe('4 hidden rows shown');
    expect(el.isRowHidden(5)).toBe(false);
    await key(el, ...SHOW);
    expect(said(el)).toBe('No hidden rows here');
    el.undo();
    await el.updateComplete;
    expect(said(el)).toBe('Undone: hidden rows and columns');
    expect(el.isRowHidden(5)).toBe(true);
  });

  it('says once that hidden rows or columns were passed', async () => {
    const el = await mount({ '3:0': 'here' });
    el.hideRows(4, 4);
    el.hideColumns(1);
    await go(el, 'A4');
    expect(status(el)).toBe('A4: here');
    await key(el, 'ArrowDown', { key: 'ArrowDown' });
    expect(status(el)).toBe('A9, rows 5 to 8 hidden');
    await key(el, 'ArrowDown', { key: 'ArrowDown' });
    expect(status(el)).toBe('A10');
    await key(el, 'ArrowRight', { key: 'ArrowRight' });
    expect(status(el)).toBe('C10, column B hidden');
    await key(el, 'ArrowLeft', { key: 'ArrowLeft' });
    expect(status(el)).toBe('A10, column B hidden');
    // A jump over them is not a step across
    await key(el, 'Home', { key: 'Home', ctrlKey: true });
    expect(status(el)).toBe('A1');
    el.announceCellDescription({ row: 8, col: 2 });
    await el.updateComplete;
    expect(said(el)).toContain('rows 5 to 8 hidden above');
    expect(said(el)).toContain('column B hidden to the left');
  });

  it('keeps one row to see, and lets the host refuse', async () => {
    const el = await mount({}, 6, 3);
    await go(el, 'A1:A6');
    await key(el, ...HIDE);
    expect(said(el)).toBe('One row has to stay visible');
    el.addEventListener('before-visibility-change', (e) => e.preventDefault(), { once: true });
    await go(el, 'A2');
    await key(el, ...HIDE);
    expect(said(el)).toBe('Hiding and showing cancelled');
    expect(el.isRowHidden(1)).toBe(false);
  });

  it('shows them when the double line is clicked, without selecting the row', async () => {
    const el = await mount({}, 10, 6);
    el.hideRows(4, 4);
    el.hideColumns(4, 2);
    await el.updateComplete;
    expect(el.shadowRoot!.querySelectorAll('.ls-gap')).toHaveLength(2);
    const handle = find(el, '[data-header-row="8"] .ls-gap')!;
    expect(handle.title).toBe('Show 4 hidden rows');
    const down = new PointerEvent('pointerdown', { button: 0, bubbles: true, composed: true, cancelable: true });
    handle.dispatchEvent(down);
    handle.click();
    await el.updateComplete;
    expect(el.isRowHidden(5)).toBe(false);
    expect(find(el, '.active-cell')!.dataset.key).toBe('0:0');
    // Where the sheet ends it is in the last header shown
    find(el, '[data-header-col="3"] .ls-gap')!.click();
    await el.updateComplete;
    expect(el.isColumnHidden(5)).toBe(false);
  });

  it('is refused in a read-only grid and on a protected sheet', async () => {
    const el = await mount({});
    el.hideRows(3);
    el.setSheetProtection('Sheet1', {});
    await go(el, 'A2');
    const before = el.getWorkbook();
    await key(el, ...HIDE);
    expect(said(el)).toBe('Cannot change row heights, or hide rows and columns: Sheet1 is protected');
    find(el, '[data-header-row="4"] .ls-gap')!.click();
    drag(el, 1, 20);
    for (const command of ['rowHeight', 'hideRows', 'unhideRows', 'hideColumns', 'unhideColumns'] as const) expect(el.isCommandAllowed(command)).toBe(false);
    expect(el.isCommandAllowed('columnWidth')).toBe(true);
    selectLines(el, 'row', 1, 1);
    await el.updateComplete;
    const menu = await menuOf(el);
    expect(['row-height', 'fit-rows', 'hide-rows', 'unhide-rows'].every(menu.disabled)).toBe(true);
    expect(await el.openSizeDialog('row')).toBe(false);
    expect(el.getWorkbook()).toEqual(before);
    el.setSheetProtection('Sheet1', null);
    el.readOnly = true;
    await key(el, ...HIDE);
    expect(said(el)).toBe('The spreadsheet is read-only');
    expect(el.isCommandAllowed('hideRows')).toBe(false);
  });

  it('leaves the keys to a page that wants them', async () => {
    const el = await mount({});
    el.disabledShortcuts = ['hideRows'];
    await go(el, 'A2');
    expect((await key(el, ...HIDE)).defaultPrevented).toBe(false);
    expect(el.isRowHidden(1)).toBe(false);
  });

  it('is in the menu of whole rows and columns, and shows everything from the corner', async () => {
    const el = await mount({});
    selectLines(el, 'col', 1, 2);
    await el.updateComplete;
    let menu = await menuOf(el);
    expect(menu.item('hide-columns')!.textContent).toContain('Hide 2 columns');
    expect(menu.disabled('unhide-columns')).toBe(true);
    await menu.choose('hide-columns');
    expect([1, 2].every((c) => el.isColumnHidden(c))).toBe(true);
    expect(said(el)).toBe('Columns B to C hidden');
    expect(col(el, 3).getAttribute('aria-label')).toBe('Column D, columns B to C hidden to the left');
    el.hideRows(2, 2);
    await el.updateComplete;
    menu = await menuOf(el, find(el, '.ls-corner-header')!);
    await menu.choose('unhide-all');
    expect(said(el)).toBe('All rows and columns shown');
    expect(el.isColumnHidden(1) || el.isRowHidden(2)).toBe(false);
    // One step
    el.undo();
    expect(el.isColumnHidden(1) && el.isRowHidden(2)).toBe(true);
  });

  it('keeps the focus in the grid when a co-editor hides the row it is on', async () => {
    const [a, b] = [await mount({ '0:0': 'x' }), await mount({})];
    b.loadWorkbook(a.getWorkbook());
    a.addEventListener('operation', (e) => b.applyRemote((e as CustomEvent<OperationDetail>).detail.transaction));
    await go(b, 'A3');
    cellEl(b, '2:0').focus();
    a.hideRows(2, 2);
    await b.updateComplete;
    await b.updateComplete;
    expect(b.shadowRoot!.activeElement).toBe(cellEl(b, '4:0'));
  });

  it('says how many hidden cells a clear or fill wrote to', async () => {
    const el = await mount({ '0:0': 'a', '1:0': 'b', '2:0': 'c', '3:0': 'd' });
    el.hideRows(1, 2);
    await go(el, 'A1:A4');
    await key(el, 'Delete', { key: 'Delete' });
    expect(said(el)).toBe('Cleared 4 cells, 2 of them hidden');
    expect(find(el, '.ls-status-note')!.textContent).toBe('Cleared 4 cells, 2 of them hidden');
    await go(el, 'A6');
    expect(find(el, '.ls-status-note')).toBeNull();
  });
});

describe('resizing rows', () => {
  it('follows the pointer, for all selected rows, and Escape leaves them', async () => {
    const el = await mount({});
    const fired: RowResizeDetail[] = [];
    for (const type of ['before-row-resize', 'row-resize']) el.addEventListener(type, (e) => fired.push((e as CustomEvent<RowResizeDetail>).detail));
    drag(el, 2, 12, null);
    expect(el.getRowHeight(2)).toBe(40);
    expect(el.getRowHeights()).toEqual({});
    document.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape' }));
    expect(el.getRowHeight(2)).toBe(28);
    expect(fired).toEqual([]);

    selectLines(el, 'row', 1, 3);
    drag(el, 2, 12);
    await el.updateComplete;
    expect(el.getRowHeights()).toEqual({ 1: 40, 2: 40, 3: 40 });
    expect(said(el)).toBe('Rows 2 to 4 height 40 pixels');
    const rows = [1, 2, 3].map((r) => ({ row: r, height: 40 }));
    expect(fired).toEqual([{ rows, source: 'user' }, { rows, source: 'user' }]);

    // Another row on its own; a double click takes the height away
    drag(el, 6, -100);
    expect(el.getRowHeights()[6]).toBe(12);
    find(el, '[data-resize-row="6"]')!.dispatchEvent(new MouseEvent('dblclick', { bubbles: true, cancelable: true }));
    await el.updateComplete;
    expect(el.getRowHeights()[6]).toBeUndefined();
    expect(said(el)).toBe('Row 7 fits its content');
    expect(el.fitRowsToContent()).toBe(true);
    expect(el.getRowHeights()).toEqual({});
  });

  it('can be refused by the host', async () => {
    const el = await mount({});
    el.addEventListener('before-row-resize', (e) => e.preventDefault());
    drag(el, 2, 12);
    await el.updateComplete;
    expect(el.getRowHeights()).toEqual({});
    expect(said(el)).toBe('Resize cancelled');
  });

  it('takes a number in a dialog, for rows and for columns', async () => {
    const el = await mount({});
    el.setRowHeight(2, 50);
    selectLines(el, 'row', 1, 2);
    await el.updateComplete;
    await (await menuOf(el)).choose('row-height');
    let form = await sizeDialog(el);
    // They differ
    expect(form.input.value).toBe('');
    await form.save('5');
    expect(form.dialog.problem!.text).toBe('Enter a number from 12 to 2000');
    await form.save('33');
    expect(find(el, 'y11n-size-dialog')).toBeNull();
    expect(el.getRowHeights()).toEqual({ 1: 33, 2: 33 });

    selectLines(el, 'col', 1, 1);
    await el.openSizeDialog('col');
    form = await sizeDialog(el);
    expect(form.input.value).toBe('100');
    await form.save('140');
    expect(el.getColumnWidths()).toEqual({ 1: 140 });
    expect(said(el)).toBe('Column B width 140 pixels');
  });

  it('sets the default when all rows are selected, and refuses more than 10,000 others', async () => {
    const el = await mount({}, 20_000, 3);
    el.setRowHeight(4, 90);
    selectLines(el, 'row', 0, 10_000);
    await el.openSizeDialog('row');
    await (await sizeDialog(el)).save('40');
    expect(said(el)).toBe('Cannot set the height of more than 10000 rows at once, except of all rows');
    expect(el.getRowHeights()).toEqual({ 4: 90 });

    const fired: RowResizeDetail[] = [];
    el.addEventListener('row-resize', (e) => fired.push((e as CustomEvent<RowResizeDetail>).detail));
    selectLines(el, 'row', 0, 19_999);
    await el.openSizeDialog('row');
    await (await sizeDialog(el)).save('40');
    expect(said(el)).toBe('All rows height 40 pixels');
    expect(el.getDefaultSizes().rowHeight).toBe(40);
    expect(el.getRowHeights()).toEqual({});
    expect(fired).toEqual([
      { rows: [], defaultHeight: 40, source: 'user' },
      { rows: [{ row: 4, height: null }], source: 'user' },
    ]);
    el.undo();
    expect([el.getRowHeights(), el.getDefaultSizes().rowHeight]).toEqual([{ 4: 90 }, 28]);
  });
});

describe('fitting rows to their content', () => {
  beforeEach(() => {
    // 16px a line of ten characters
    vi.spyOn(HTMLElement.prototype, 'offsetHeight', 'get').mockImplementation(function (this: HTMLElement) {
      const text = this.classList.contains('ls-cell') ? this.querySelector('.cell-text')?.textContent : undefined;
      return text ? Math.ceil((text.length * 10) / parseFloat(this.style.width)) * 16 : 0;
    });
  });
  const LONG = 'x'.repeat(45);
  const settled = async (el: Y11nSpreadsheet) => {
    for (let i = 0; i < 4; i++) await el.updateComplete;
  };

  it('follows the text, the format, the width and undo, and stores nothing', async () => {
    const el = await mount({ '1:0': LONG });
    const operations = vi.fn();
    const grid = () => find(el, '.ls-grid')!;
    expect([...grid().classList]).not.toContain('free-scroll');
    el.setCellFormat('1:0', { wrap: true });
    el.addEventListener('operation', operations);
    await settled(el);
    expect(el.getRowHeight(1)).toBe(5 * 16 + 2);
    expect(cellEl(el, '1:1').style.height).toBe('82px');
    expect(row(el, 1).style.height).toBe('82px');
    // Rows of different heights: it scrolls freely
    expect([...grid().classList]).toContain('free-scroll');
    expect(el.getRowHeights()).toEqual({});
    expect(operations).not.toHaveBeenCalled();
    expect(el.getWorkbook().version).toBe(1);

    el.setColumnWidth(0, 200);
    await settled(el);
    expect(el.getRowHeight(1)).toBe(3 * 16 + 2);
    el.undo();
    el.undo();
    await settled(el);
    expect(el.getRowHeight(1)).toBe(28);
    expect([...grid().classList]).not.toContain('free-scroll');
  });

  it('gives way to a height set by hand, and can be turned off', async () => {
    const el = await mount({ '1:0': LONG });
    el.setCellFormat('1:0', { wrap: true });
    el.setRowHeight(1, 20);
    await settled(el);
    expect(el.getRowHeight(1)).toBe(20);
    el.setRowHeight(1, null);
    await settled(el);
    expect(el.getRowHeight(1)).toBe(82);
    el.setAttribute('auto-fit-rows', 'false');
    await settled(el);
    expect(el.getRowHeight(1)).toBe(28);
    expect([...find(el, '.ls-grid')!.classList]).not.toContain('free-scroll');
    el.removeAttribute('auto-fit-rows');
    await settled(el);
    expect(el.getRowHeight(1)).toBe(82);
  });
});
