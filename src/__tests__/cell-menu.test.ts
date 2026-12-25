// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from 'vitest';
import type { Y11nMenu } from '../components/y11n-menu.js';
import type { CellData } from '../types.js';
import type { Y11nSpreadsheet } from '../y11n-spreadsheet.js';
import '../y11n-spreadsheet.js';

const cell = (rawValue: string, extra: Partial<CellData> = {}): CellData => ({ rawValue, displayValue: rawValue, type: 'text', ...extra });

async function mount(cells: Record<string, CellData> = {}, options: Partial<Y11nSpreadsheet> = {}): Promise<Y11nSpreadsheet> {
  const el = document.createElement('y11n-spreadsheet') as Y11nSpreadsheet;
  Object.assign(el, { rows: 10, cols: 6 }, options);
  document.body.appendChild(el);
  el.setData(new Map(Object.entries(cells)));
  await el.updateComplete;
  return el;
}

const said = (el: Y11nSpreadsheet) => [...el.shadowRoot!.querySelectorAll('[aria-live]')].map((n) => n.textContent!.trim()).join(' | ');
const at = (el: Y11nSpreadsheet, selector: string) => el.shadowRoot!.querySelector<HTMLElement>(selector)!;
const cellAt = (el: Y11nSpreadsheet, row: number, col: number) => at(el, `[data-row="${row}"][data-col="${col}"]`);

async function key(el: Y11nSpreadsheet, init: KeyboardEventInit): Promise<KeyboardEvent> {
  const event = new KeyboardEvent('keydown', { bubbles: true, composed: true, cancelable: true, ...init });
  at(el, '.ls-grid').dispatchEvent(event);
  await el.updateComplete;
  return event;
}

const F10 = { key: 'F10', shiftKey: true };
const HEAR = { key: 'H', code: 'KeyH', altKey: true, shiftKey: true };

/** A right click as a browser does one. */
async function rightClick(el: Y11nSpreadsheet, target: HTMLElement, init: MouseEventInit = {}): Promise<MouseEvent> {
  target.dispatchEvent(new PointerEvent('pointerdown', { button: 2, bubbles: true, composed: true, cancelable: true, ...init }));
  const event = new MouseEvent('contextmenu', { button: 2, bubbles: true, composed: true, cancelable: true, ...init });
  target.dispatchEvent(event);
  await el.updateComplete;
  return event;
}

async function menuOf(el: Y11nSpreadsheet): Promise<Y11nMenu> {
  for (let i = 0; i < 200; i++) {
    const found = el.shadowRoot!.querySelector<Y11nMenu>('y11n-menu');
    if (found?.shadowRoot) {
      await found.updateComplete;
      return found;
    }
    await new Promise((resolve) => setTimeout(resolve, 10));
  }
  throw new Error('no menu');
}

const items = (menu: Y11nMenu) => [...menu.shadowRoot!.querySelectorAll<HTMLElement>('[role^="menuitem"]')];
const reasonOf = (menu: Y11nMenu, el: HTMLElement) => menu.shadowRoot!.getElementById(el.getAttribute('aria-describedby') ?? '')?.textContent;
const names = (menu: Y11nMenu) => items(menu).map((i) => i.querySelector('.label')!.textContent!.trim());
const item = (menu: Y11nMenu, id: string) => menu.shadowRoot!.querySelector<HTMLElement>(`[data-id="${id}"]`)!;

afterEach(() => {
  document.body.innerHTML = '';
});

describe('the menu of a cell', () => {
  it('has the commands of the grid on a plain cell, from the keyboard', async () => {
    const el = await mount({ '0:0': cell('a') });
    el.goTo('A1:B3');
    await el.updateComplete;
    expect((await key(el, F10)).defaultPrevented).toBe(true);
    const menu = await menuOf(el);
    expect(menu.shadowRoot!.querySelector('[role="menu"]')!.getAttribute('aria-label')).toBe('Commands for A1:B3');
    expect(names(menu)).toEqual([
      'Cut', 'Copy', 'Paste', 'Paste special…',
      'Insert 3 rows above', 'Insert 3 rows below', 'Insert 2 columns left', 'Insert 2 columns right', 'Delete 3 rows', 'Delete 2 columns',
      'Merge & center', 'Merge cells', 'Merge across', 'Unmerge cells',
      'Add comment…', 'Data validation…', 'Format cells…', 'Describe cell',
    ]);
    item(menu, 'insert-rows-above').click();
    await el.updateComplete;
    expect(el.shadowRoot!.querySelector('y11n-menu')).toBeNull();
    expect(el.getData().get('3:0')?.rawValue).toBe('a');
  });

  it('puts what the cell is part of after the clipboard, under its name', async () => {
    const el = await mount({ '0:0': cell('Region'), '0:1': cell('Amount'), '1:0': cell('North'), '1:1': cell('10', { type: 'number' }) });
    el.goTo('A1:B2');
    el.addTable({ start: { row: 0, col: 0 }, end: { row: 1, col: 1 } }, { name: 'Sales' });
    el.goTo('A2');
    await el.updateComplete;
    await key(el, F10);
    const menu = await menuOf(el);
    const group = menu.shadowRoot!.querySelector('[role="group"]')!;
    expect(group.getAttribute('aria-label')).toContain('Sales');
    expect(names(menu).indexOf('Add row')).toBe(4);
    expect(names(menu).slice(-2)).toEqual(['Format cells…', 'Describe cell']);
  });

  it('keeps disabled commands in reach, with the reason tied to them', async () => {
    const el = await mount({ '0:0': cell('a') });
    el.setSheetProtection('Sheet1', {});
    await el.updateComplete;
    await key(el, F10);
    const menu = await menuOf(el);
    const reason = (id: string) => reasonOf(menu, item(menu, id));
    expect(item(menu, 'cut').getAttribute('aria-disabled')).toBe('true');
    expect(reason('cut')).toBe('The selected cells are locked');
    expect(reason('insert-rows-above')).toBe('Sheet1 is protected');
    expect(item(menu, 'copy').getAttribute('aria-disabled')).toBeNull();
    menu.focusInitial();
    expect(menu.shadowRoot!.activeElement).toBe(item(menu, 'cut'));
    item(menu, 'cut').click();
    await el.updateComplete;
    expect(el.shadowRoot!.querySelector('y11n-menu')).toBe(menu);
  });

  it('says why nothing can be changed in a read-only grid, and that a last line stays', async () => {
    const el = await mount({ '0:0': cell('a') }, { readOnly: true });
    await key(el, F10);
    const menu = await menuOf(el);
    const disabled = items(menu).filter((i) => i.getAttribute('aria-disabled') === 'true');
    expect(disabled.map((i) => reasonOf(menu, i))).toEqual(disabled.map(() => 'The spreadsheet is read-only'));
    expect(items(menu).filter((i) => !disabled.includes(i)).map((i) => i.dataset.id)).toEqual(['copy', 'describe']);

    const small = await mount({}, { rows: 1 });
    await key(small, F10);
    const last = await menuOf(small);
    expect(reasonOf(last, item(last, 'delete-rows'))).toBe('A sheet needs at least one row');
  });

  it('shows a reason once for the commands of a group that have it', async () => {
    const el = await mount({ '0:0': cell('a') });
    el.setSheetProtection('Sheet1', {});
    await el.updateComplete;
    await key(el, F10);
    const menu = await menuOf(el);
    const shown = [...menu.shadowRoot!.querySelectorAll('.description')].map((d) => d.textContent);
    // One each for: rows and columns, their merging, a comment, …
    const sections = [...menu.shadowRoot!.querySelectorAll('[role="separator"]')].length + 1;
    expect(shown.filter((text) => text === 'Sheet1 is protected').length).toBeLessThan(sections);
    const lines = ['insert-rows-above', 'insert-rows-below', 'insert-columns-left', 'insert-columns-right', 'delete-rows', 'delete-columns'];
    expect(new Set(lines.map((id) => item(menu, id).getAttribute('aria-describedby'))).size).toBe(1);
    expect(lines.map((id) => reasonOf(menu, item(menu, id)))).toEqual(lines.map(() => 'Sheet1 is protected'));
    expect(reasonOf(menu, item(menu, 'copy'))).toBeUndefined();
  });

  it('goes to an entry by its first letter in the language of the grid', async () => {
    const el = await mount({ '0:0': cell('a') }, { locale: 'tr' });
    el.strings = { menu: { copy: 'Isıt', paste: 'İzle' } };
    await el.updateComplete;
    await key(el, F10);
    const menu = await menuOf(el);
    const letter = async (k: string) => {
      menu.shadowRoot!.activeElement!.dispatchEvent(new KeyboardEvent('keydown', { key: k, bubbles: true, composed: true, cancelable: true }));
      await menu.updateComplete;
      await menu.updateComplete;
      return (menu.shadowRoot!.activeElement as HTMLElement).dataset.id;
    };
    for (let i = 0; i < 100 && !menu.shadowRoot!.activeElement; i++) await new Promise((r) => setTimeout(r, 5));
    expect([await letter('ı'), await letter('i'), await letter('I'), await letter('İ')]).toEqual(['copy', 'paste', 'copy', 'paste']);
  });

  it.each(['paste', 'toolbar'])('says so when the clipboard can’t be read, with the key to use (%s)', async (from) => {
    const denied = async () => Promise.reject(new Error('NotAllowedError'));
    Object.defineProperty(navigator, 'clipboard', { configurable: true, value: { read: denied, readText: denied } });
    try {
      const el = await mount({ '0:0': cell('a') });
      if (from === 'toolbar') await el.paste();
      else {
        await key(el, F10);
        item(await menuOf(el), 'paste').click();
      }
      await vi.waitFor(() => expect(said(el)).toContain('Press Ctrl+V to paste'));
      // The keys bring the text along
      const grid = at(el, '.ls-grid');
      await key(el, { key: 'v', ctrlKey: true });
      const given = new Event('paste', { bubbles: true, composed: true });
      Object.assign(given, { clipboardData: { getData: (type: string) => (type === 'text/plain' ? 'brought\talong' : '') } });
      grid.dispatchEvent(given);
      await vi.waitFor(() => expect([el.getData().get('0:0')?.rawValue, el.getData().get('0:1')?.rawValue]).toEqual(['brought', 'along']));
      // Its table, where there is one
      await key(el, { key: 'v', ctrlKey: true });
      Object.assign(given, { clipboardData: { getData: (type: string) => (type === 'text/plain' ? 'text' : '<table><tr><td>a</td><td><b>table</b></td></tr></table>') } });
      grid.dispatchEvent(given);
      await vi.waitFor(() => expect(el.getData().get('0:1')?.rawValue).toBe('table'));
    } finally {
      Reflect.deleteProperty(navigator, 'clipboard');
    }
  });

  it('selects the cell of a right click outside the selection, and keeps the selection for one inside', async () => {
    const el = await mount();
    el.goTo('A1:C3');
    await el.updateComplete;
    expect((await rightClick(el, cellAt(el, 1, 1))).defaultPrevented).toBe(true);
    expect((await menuOf(el)).label).toBe('Commands for A1:C3');
    const other = await mount();
    other.goTo('A1:C3');
    await other.updateComplete;
    await rightClick(other, cellAt(other, 4, 4));
    expect((await menuOf(other)).label).toBe('Commands for E5');
  });

  it('is for the whole row or column on a header, with the commands of that direction', async () => {
    const el = await mount();
    await rightClick(el, at(el, '[data-header-row="2"]'));
    const menu = await menuOf(el);
    expect(menu.label).toBe('Commands for A3:F3');
    expect(names(menu)).toEqual([
      'Row height…', 'Fit to content', 'Hide row', 'Unhide rows', 'Insert row above', 'Insert row below', 'Delete row',
      'Cut', 'Copy', 'Paste', 'Paste special…', 'Merge & center', 'Merge cells', 'Unmerge cells', 'Add comment…', 'Data validation…', 'Format cells…', 'Describe cell',
    ]);

    const cols = await mount();
    await rightClick(cols, at(cols, '[data-header-col="1"]'));
    expect(names(await menuOf(cols)).slice(0, 7)).toEqual(['Column width…', 'Fit to content', 'Hide column', 'Unhide columns', 'Insert column left', 'Insert column right', 'Delete column']);
  });

  it('leaves the event to a page that handles it, and Shift+right click to the browser', async () => {
    const el = await mount();
    const listener = vi.fn((e: Event) => e.preventDefault());
    document.body.addEventListener('contextmenu', listener);
    await rightClick(el, cellAt(el, 1, 1));
    await key(el, F10);
    document.body.removeEventListener('contextmenu', listener);
    expect(listener).toHaveBeenCalledTimes(2);
    expect((await rightClick(el, cellAt(el, 1, 1), { shiftKey: true })).defaultPrevented).toBe(false);
    await new Promise((resolve) => setTimeout(resolve, 50));
    expect(el.shadowRoot!.querySelector('y11n-menu')).toBeNull();
  });

  it('with cell-menu="objects" is only on cells of tables and pivot tables', async () => {
    const el = await mount({ '0:0': cell('Region'), '1:0': cell('North') });
    el.setAttribute('cell-menu', 'objects');
    el.addTable({ start: { row: 0, col: 0 }, end: { row: 1, col: 0 } }, { name: 'Sales' });
    el.goTo('D5');
    await el.updateComplete;
    expect((await rightClick(el, cellAt(el, 4, 3))).defaultPrevented).toBe(false);
    expect((await key(el, F10)).defaultPrevented).toBe(false);
    expect((await rightClick(el, cellAt(el, 1, 0))).defaultPrevented).toBe(true);
    expect(names(await menuOf(el))[0]).toBe('Add row');
    expect(names(await menuOf(el))).not.toContain('Cut');
  });
});

describe('hearing a cell', () => {
  it('reads the format when Alt+Shift+H is pressed again on the same cell', async () => {
    const el = await mount({ '0:0': cell('North', { format: { bold: true, fontFamily: 'Georgia' } }), '0:1': cell('x') }, { labelColumn: null });
    await key(el, HEAR);
    expect(said(el)).not.toMatch(/bold/i);
    await key(el, HEAR);
    expect(said(el)).toMatch(/A1.*North.*bold.*Georgia/i);
    await key(el, HEAR);
    expect(said(el)).not.toMatch(/bold/i);
    // Another cell starts with its headings again
    await key(el, { key: 'ArrowRight' });
    await key(el, HEAR);
    await key(el, { key: 'ArrowLeft' });
    await key(el, HEAR);
    expect(said(el)).not.toMatch(/bold/i);
  });

  it('describes any cell, with whether it can be changed', async () => {
    const el = await mount({ '1:1': cell('5', { type: 'number', unlocked: true, format: { borders: { top: { style: 'thin' } } } }) });
    expect(el.describeCell()).toBe('A1, no format');
    el.setSheetProtection('Sheet1', {});
    expect(el.describeCell({ row: 1, col: 1 })).toMatch(/^B2.*5.*border.*unlocked/i);
    expect(el.describeCell({ row: 0, col: 0 })).toMatch(/protected/);
    await el.updateComplete;
    expect(said(el)).not.toMatch(/protected/);
    el.announceCellDescription({ row: 0, col: 0 });
    await el.updateComplete;
    expect(said(el)).toMatch(/^A1.*protected/);
  });
});
