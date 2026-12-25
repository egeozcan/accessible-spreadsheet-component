// @vitest-environment jsdom
import { afterEach, describe, expect, it } from 'vitest';
import type { Y11nFormatDialog } from '../components/y11n-format-dialog.js';
import { pseudoStrings } from '../i18n/__tests__/pseudo.js';
import type { CellData, FormatChangeDetail } from '../types.js';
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

async function key(el: Y11nSpreadsheet, init: KeyboardEventInit): Promise<KeyboardEvent> {
  const event = new KeyboardEvent('keydown', { bubbles: true, composed: true, cancelable: true, ...init });
  el.shadowRoot!.querySelector('.ls-grid')!.dispatchEvent(event);
  await el.updateComplete;
  return event;
}

async function dialogOf(el: Y11nSpreadsheet): Promise<Y11nFormatDialog> {
  for (let i = 0; i < 200; i++) {
    const found = el.shadowRoot!.querySelector<Y11nFormatDialog>('y11n-format-dialog');
    if (found?.shadowRoot) {
      await found.updateComplete;
      return found;
    }
    await new Promise((resolve) => setTimeout(resolve, 10));
  }
  throw new Error('no dialog');
}

async function open(el: Y11nSpreadsheet, ref: string, tab?: Parameters<Y11nSpreadsheet['openFormatDialog']>[0]) {
  el.goTo(ref);
  await el.updateComplete;
  expect(await el.openFormatDialog(tab)).toBe(true);
  const dialog = await dialogOf(el);
  const $ = <T extends HTMLElement = HTMLInputElement>(id: string) => dialog.shadowRoot!.getElementById(id) as T;
  return {
    dialog,
    $,
    async fill(id: string, value: string) {
      const field = $(id);
      field.value = value;
      field.dispatchEvent(new Event('input', { bubbles: true }));
      field.dispatchEvent(new Event('change', { bubbles: true }));
      await dialog.updateComplete;
    },
    async click(id: string) {
      $(id).click();
      await dialog.updateComplete;
    },
    async apply() {
      $('format-apply').click();
      await dialog.updateComplete;
      await el.updateComplete;
    },
  };
}

afterEach(() => {
  document.body.innerHTML = '';
});

describe('Format cells', () => {
  it('opens with Ctrl+1 at the number format, and not when the shortcut is switched off', async () => {
    const el = await mount();
    const event = await key(el, { key: '1', code: 'Digit1', ctrlKey: true });
    expect(event.defaultPrevented).toBe(true);
    const dialog = await dialogOf(el);
    expect(dialog.shadowRoot!.querySelector('[role="tab"][aria-selected="true"]')!.id).toBe('format-tab-number');

    const off = await mount();
    off.setAttribute('disabled-shortcuts', 'formatCells');
    expect((await key(off, { key: '1', code: 'Digit1', ctrlKey: true })).defaultPrevented).toBe(false);
    // Cmd+1 is the browser's
    const cmd = await mount();
    expect((await key(cmd, { key: '1', code: 'Digit1', metaKey: true })).defaultPrevented).toBe(false);
  });

  it('applies only what was touched, as one undo step', async () => {
    const el = await mount({
      '0:0': cell('1', { format: { bold: true, fontSize: 20 } }),
      '0:1': cell('2', { format: { italic: true, numberFormat: { type: 'percent' } } }),
    });
    const seen: FormatChangeDetail[] = [];
    for (const type of ['before-format-change', 'format-change']) el.addEventListener(type, (e) => seen.push((e as CustomEvent<FormatChangeDetail>).detail));
    const before = el.getWorkbook();
    const { $, fill, click, apply } = await open(el, 'A1:B1', 'font');
    expect($('format-bold').indeterminate).toBe(true);
    expect($('format-size').value).toBe('');
    await fill('format-family', 'Georgia');
    await click('format-underline');
    await click('format-tab-alignment');
    await fill('format-indent', '2');
    await apply();
    expect(el.shadowRoot!.querySelector('y11n-format-dialog')).toBeNull();
    expect(el.getCellFormat('0:0')).toEqual({ bold: true, fontSize: 20, fontFamily: 'Georgia', underline: true, indent: 2 });
    expect(el.getCellFormat('0:1')).toEqual({ italic: true, numberFormat: { type: 'percent' }, fontFamily: 'Georgia', underline: true, indent: 2 });
    expect(said(el)).toContain('Format applied to 2 cells');
    expect(seen).toHaveLength(2);
    expect(seen[0]).toEqual({ cellIds: ['0:0', '0:1'], format: { fontFamily: 'Georgia', underline: true, indent: 2 }, source: 'user' });
    el.undo();
    expect(el.getWorkbook()).toEqual(before);
    expect(el.canUndo).toBe(false);
    el.redo();
    expect(el.getCellFormat('0:0')?.fontFamily).toBe('Georgia');
  });

  it('shows a code in the language of the grid, stores it in en-US and says what is wrong with one', async () => {
    const el = await mount({ '0:0': cell('1234.5') }, { locale: 'tr-TR' });
    const { dialog, $, fill, apply } = await open(el, 'A1');
    await fill('format-category', 'custom');
    await fill('format-code', '#.##0,00;[red');
    await apply();
    const code = $('format-code');
    expect(code.getAttribute('aria-invalid')).toBe('true');
    const problem = dialog.shadowRoot!.getElementById(code.getAttribute('aria-describedby')!.split(' ')[0])!;
    expect(problem.textContent!.trim()).not.toBe('');
    expect(dialog.shadowRoot!.activeElement).toBe(code);
    await fill('format-code', '#.##0,00 "kg"');
    await apply();
    expect(el.getCellFormat('0:0')).toEqual({ numberFormat: { type: 'custom', code: '#,##0.00 "kg"' } });
    const again = await open(el, 'A1');
    expect(again.$('format-code').value).toBe('#.##0,00 "kg"');
  });

  it('sets the color a field starts with, which picking it would not change', async () => {
    const el = await mount({ '0:0': cell('a') });
    const { dialog, $, click } = await open(el, 'A1', 'fill');
    expect([$('format-fill-color').value, $('format-fill-color-start').textContent]).toEqual(['#ffffff', 'Use white']);
    await click('format-fill-color-start');
    expect(dialog.shadowRoot!.activeElement).toBe($('format-fill-color'));
    await click('format-apply');
    expect(el.getCellFormat('0:0')).toEqual({ backgroundColor: '#ffffff' });
  });

  it('goes through the codes to start from with the arrow keys, and takes one with Enter', async () => {
    const el = await mount({ '0:0': cell('1234.5', { type: 'number' }) });
    const { $, fill, dialog } = await open(el, 'A1', 'number');
    const category = $<HTMLSelectElement>('format-category');
    category.value = 'custom';
    category.dispatchEvent(new Event('change', { bubbles: true }));
    await dialog.updateComplete;
    await fill('format-code', '0.0000');
    const codes = $<HTMLSelectElement>('format-known-codes');
    const press = async (key: string) => {
      codes.dispatchEvent(new KeyboardEvent('keydown', { key, bubbles: true, composed: true, cancelable: true }));
      await dialog.updateComplete;
    };
    await press('ArrowDown');
    codes.value = '#,##0';
    codes.dispatchEvent(new Event('change', { bubbles: true }));
    await dialog.updateComplete;
    expect([$('format-code').value, codes.value]).toEqual(['0.0000', '#,##0']);
    await press('Enter');
    expect([$('format-code').value, codes.value]).toEqual(['#,##0', '']);
    // With the pointer it is one choice
    codes.dispatchEvent(new Event('pointerdown'));
    codes.value = '0%';
    codes.dispatchEvent(new Event('change', { bubbles: true }));
    await dialog.updateComplete;
    expect($('format-code').value).toBe('0%');
  });

  it('draws lines around the selection on both cells of a side', async () => {
    const el = await mount();
    const { dialog, fill, click, apply } = await open(el, 'B2:C3', 'border');
    expect(dialog.shadowRoot!.activeElement?.id).toBe('format-tab-border');
    await fill('format-line-style', 'medium');
    await click('format-preset-outline');
    await apply();
    const medium = { style: 'medium' };
    expect(el.getCellFormat('1:1')).toEqual({ borders: { top: medium, left: medium } });
    expect(el.getCellFormat('2:2')).toEqual({ borders: { bottom: medium, right: medium } });
    expect(el.getCellFormat('0:1')).toEqual({ borders: { bottom: medium } });
    el.undo();
    expect(el.getData().size).toBe(0);
  });

  it('locks and unlocks cells, but not while the sheet is protected', async () => {
    const el = await mount({ '0:0': cell('a') });
    const { $, click, apply } = await open(el, 'A1:B1', 'protection');
    expect($('format-locked').checked).toBe(true);
    await click('format-locked');
    await apply();
    expect([el.getData().get('0:0')?.unlocked, el.getData().get('0:1')?.unlocked]).toEqual([true, true]);
    el.setSheetProtection('Sheet1', {});
    const again = await open(el, 'A1', 'protection');
    expect(again.$('format-locked').disabled).toBe(true);
  });

  it('is refused, with the reason, for a read-only grid and for locked cells', async () => {
    const el = await mount({ '0:0': cell('a') }, { readOnly: true });
    expect(await el.openFormatDialog()).toBe(false);
    await el.updateComplete;
    expect(said(el)).toMatch(/read-only/i);
    const locked = await mount({ '0:0': cell('a') });
    locked.setSheetProtection('Sheet1', {});
    expect(await locked.openFormatDialog()).toBe(false);
    await locked.updateComplete;
    expect(said(locked)).toMatch(/protected/i);
    expect(locked.shadowRoot!.querySelector('y11n-format-dialog')).toBeNull();
  });

  it('leaves no text or name outside the string tables', async () => {
    const el = await mount({ '0:0': cell('1234.5', { type: 'number' }), '1:1': cell('a', { format: { bold: true } }) }, { strings: pseudoStrings() });
    const { dialog, fill, click } = await open(el, 'A1:B2');
    // Data: samples of the formats, codes, fonts and what is typed
    const DATA = 'output, option, datalist, .sample, code, #format-negatives, #format-type';
    const plain = new Set<string>();
    const sweep = () => {
      const walker = document.createTreeWalker(dialog.shadowRoot!, NodeFilter.SHOW_TEXT);
      for (let node = walker.nextNode(); node; node = walker.nextNode()) {
        const text = node.textContent!.replace(/^[\s,]+|\s+$/g, '');
        if (text && !/^⟦[^]*⟧$/.test(text) && !node.parentElement?.closest(`style, ${DATA}`)) plain.add(text);
      }
      for (const named of dialog.shadowRoot!.querySelectorAll('[aria-label], [title]')) {
        for (const text of [named.getAttribute('aria-label'), named.getAttribute('title')]) if (text && !/^⟦[^]*⟧$/.test(text)) plain.add(text);
      }
    };
    for (const tab of ['number', 'alignment', 'font', 'border', 'fill', 'protection']) {
      await click(`format-tab-${tab}`);
      sweep();
      if (tab !== 'number') continue;
      for (const category of ['number', 'currency', 'accounting', 'date', 'fraction', 'text', 'custom']) {
        await fill('format-category', category);
        sweep();
      }
    }
    expect([...plain]).toEqual([]);
  });

  it('gives the focus back when it is closed', async () => {
    const el = await mount();
    const { dialog, $ } = await open(el, 'B2');
    $('format-cancel').click();
    await dialog.updateComplete;
    await el.updateComplete;
    await new Promise((resolve) => setTimeout(resolve, 20));
    expect((el.shadowRoot!.activeElement as HTMLElement).dataset.key ?? el.shadowRoot!.activeElement!.getAttribute('data-row')).toBeTruthy();
  });
});

describe('formats of the selection', () => {
  it('draws borders for the user, vetoable and undoable', async () => {
    const el = await mount();
    el.goTo('A1:B2');
    expect(el.setSelectionBorders('all')).toBe(true);
    await el.updateComplete;
    expect(said(el)).toContain('All borders');
    expect(el.getCellFormat('0:0')).toEqual({ borders: { top: { style: 'thin' }, left: { style: 'thin' }, bottom: { style: 'thin' }, right: { style: 'thin' } } });
    el.addEventListener('before-format-change', (e) => e.preventDefault(), { once: true });
    expect(el.setSelectionBorders('none')).toBe(false);
    expect(el.getCellFormat('0:0')?.borders).toBeDefined();
    expect(el.setSelectionBorders('none')).toBe(true);
    expect(el.getCellFormat('0:0')).toBeUndefined();
    el.undo();
    el.undo();
    expect(el.getData().size).toBe(0);
  });

  it('records no undo step for what changes nothing', async () => {
    const el = await mount();
    el.goTo('A1:B2');
    el.setSelectionBorders('none');
    el.setRangeFormat({ start: { row: 0, col: 0 }, end: { row: 1, col: 1 } }, { borders: null });
    el.clearCellFormat('0:0');
    expect(el.canUndo).toBe(false);
    el.setCellFormat('0:0', { bold: true });
    el.undo();
    expect(el.canUndo).toBe(false);
  });

  it('is not vetoable for code, and merges borders side by side', async () => {
    const el = await mount();
    el.addEventListener('before-format-change', (e) => e.preventDefault());
    el.setCellFormat('0:0', { borders: { top: { style: 'thin' } } });
    el.setCellFormat('0:0', { borders: { left: { style: 'double' } } });
    expect(el.getCellFormat('0:0')).toEqual({ borders: { top: { style: 'thin' }, left: { style: 'double' } } });
    el.setCellFormat('0:0', { borders: { top: null } });
    expect(el.getCellFormat('0:0')).toEqual({ borders: { left: { style: 'double' } } });
  });
});
