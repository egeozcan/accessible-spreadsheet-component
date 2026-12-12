// @vitest-environment jsdom
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import type { BeforeChangeDetail } from '../types.js';
import type { Y11nSpreadsheet } from '../y11n-spreadsheet.js';
import '../y11n-spreadsheet.js';

describe('moving formulas with Cut', () => {
  let grid: Y11nSpreadsheet;
  let text: string;
  const raw = (key: string) => grid.getData().get(key)?.rawValue ?? '';

  beforeEach(async () => {
    text = '';
    Object.defineProperty(navigator, 'clipboard', {
      configurable: true,
      value: {
        writeText: async (value: string) => { text = value; },
        readText: async () => text,
      },
    });
    grid = document.createElement('y11n-spreadsheet') as Y11nSpreadsheet;
    grid.rows = 8;
    grid.cols = 6;
    document.body.appendChild(grid);
    await grid.updateComplete;
    grid.fromCSV('7,=A1,=A1\n99');
    grid.goTo('B1');
  });

  afterEach(() => {
    grid.remove();
    Reflect.deleteProperty(navigator, 'clipboard');
  });

  it('moves a formula once, leaves other references alone and keeps cut and paste separately undoable', async () => {
    grid.fromCSV('=B1', { start: { row: 0, col: 3 } });
    await grid.cut();
    grid.goTo('B2');
    await grid.paste();
    expect(raw('0:1')).toBe('');
    expect(grid.getData().get('1:1')).toMatchObject({ rawValue: '=A1', displayValue: '7' });
    expect(raw('0:3')).toBe('=B1');

    grid.goTo('B3');
    await grid.paste();
    expect(raw('2:1')).toBe('=A3');
    grid.undo();
    grid.undo();
    expect([raw('0:1'), raw('1:1')]).toEqual(['', '']);
    grid.undo();
    expect(raw('0:1')).toBe('=A1');
  });

  it('preserves mixed and absolute references verbatim, but adjusts a copy', async () => {
    const formula = '=A1 + $A1 + A$1 + $A$1';
    grid.fromCSV(formula, { start: { row: 0, col: 1 } });
    await grid.cut();
    grid.goTo('C2');
    await grid.paste();
    expect(raw('1:2')).toBe(formula);
    await grid.copy();
    grid.goTo('D3');
    await grid.paste();
    expect(raw('2:3')).toBe('=B2 + $A2 + B$1 + $A$1');
  });

  it('only moves formulas cleared from a partially protected selection', async () => {
    grid.goTo('B1:C1');
    grid.setCellsUnlocked({ start: { row: 0, col: 1 }, end: { row: 1, col: 1 } }, true);
    grid.setCellsUnlocked({ start: { row: 1, col: 2 }, end: { row: 1, col: 2 } }, true);
    grid.setSheetProtection(grid.activeSheet, {});
    await grid.cut();
    expect([raw('0:1'), raw('0:2')]).toEqual(['', '=A1']);
    grid.goTo('B2');
    await grid.paste();
    expect([raw('1:1'), raw('1:2')]).toEqual(['=A1', '=A2']);
  });

  it('treats a host rewrite of the clear as a copy', async () => {
    grid.goTo('B1:C1');
    grid.addEventListener('before-change', (event) => {
      (event as CustomEvent<BeforeChangeDetail>).detail.changes[0].value = 'kept';
    }, { once: true });
    await grid.cut();
    grid.goTo('B2');
    await grid.paste();
    expect([raw('0:1'), raw('1:1'), raw('1:2')]).toEqual(['kept', '=A2', '=A1']);
  });

  it('pastes as a copy after a vetoed cut', async () => {
    grid.addEventListener('before-change', (event) => event.preventDefault(), { once: true });
    await grid.cut();
    grid.goTo('B2');
    await grid.paste();
    expect([raw('0:1'), raw('1:1')]).toEqual(['=A1', '=A2']);
  });

  it('waits for a cut that is still writing the clipboard when paste starts', async () => {
    const cut = grid.cut();
    grid.goTo('B2');
    await Promise.all([cut, grid.paste()]);
    expect([raw('0:1'), raw('1:1')]).toEqual(['', '=A1']);
  });

  it('consumes the move even if the destination already contains the same formula', async () => {
    grid.fromCSV('=A1', { start: { row: 1, col: 1 } });
    await grid.cut();
    grid.goTo('B2');
    await grid.paste();
    grid.goTo('B3');
    await grid.paste();
    expect(raw('2:1')).toBe('=A3');
  });

  it('allows a retry after a vetoed paste', async () => {
    await grid.cut();
    grid.goTo('B2');
    grid.addEventListener('before-change', (event) => event.preventDefault(), { once: true });
    await grid.paste();
    expect(raw('1:1')).toBe('');
    await grid.paste();
    expect(raw('1:1')).toBe('=A1');
  });

  it('moves only once when two paste reads finish together', async () => {
    await grid.cut();
    grid.goTo('B2');
    const first = grid.paste();
    grid.goTo('B3');
    await Promise.all([first, grid.paste()]);
    expect([raw('1:1'), raw('2:1')]).toEqual(['=A1', '=A3']);
  });

  it.each(['undo', 'edit', 'switch sheets', 'escape', 'copy'] as const)('pastes as a copy after %s', async (action) => {
    await grid.cut();
    switch (action) {
      case 'undo': grid.undo(); break;
      case 'edit': grid.fromCSV('new', { start: { row: 0, col: 1 } }); break;
      case 'switch sheets': grid.addSheet('Other', { activate: true }); break;
      case 'escape':
        grid.shadowRoot!.querySelector('[role="grid"]')!.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape' }));
        break;
      case 'copy':
        grid.goTo('C1');
        await grid.copy(); // Same clipboard text, different source
        break;
    }
    grid.goTo(action === 'copy' ? 'C2' : 'B2');
    await grid.paste();
    expect(raw(action === 'copy' ? '1:2' : '1:1')).toBe('=A2');
  });

  it('drops the old snapshot permanently when an external paste replaces it', async () => {
    await grid.cut();
    text = 'outside';
    grid.goTo('B2');
    await grid.paste();
    expect(raw('1:1')).toBe('outside');
    text = '7';
    await grid.paste();
    expect(raw('1:1')).toBe('7');
  });

  it.each([
    [{ mode: 'values' }, '7'],
    [{ mode: 'formats' }, ''],
    [{ transpose: true }, '=A2'],
  ] as const)('keeps Paste Special behavior and consumes the move on %o', async (options, expected) => {
    grid.setCellFormat('0:1', { bold: true });
    await grid.cut();
    grid.goTo('B2');
    await grid.paste(options);
    expect(raw('1:1')).toBe(expected);
    if ('mode' in options && options.mode === 'formats') expect(grid.getData().get('1:1')?.format?.bold).toBe(true);
    grid.goTo('B3');
    await grid.paste();
    expect(raw('2:1')).toBe('=A3');
  });

  it('checks for edits to the source while waiting for the clipboard read', async () => {
    await grid.cut();
    grid.goTo('B2');
    let resolve!: (value: string) => void;
    navigator.clipboard.readText = () => new Promise((done) => { resolve = done; });
    const paste = grid.paste();
    grid.fromCSV('new', { start: { row: 0, col: 1 } });
    resolve(text);
    await paste;
    expect([raw('0:1'), raw('1:1')]).toEqual(['new', '=A2']);
  });

  it('does not rearm the move after a listener edits the source during cut', async () => {
    grid.addEventListener('data-change', () => grid.fromCSV('new', { start: { row: 0, col: 1 } }), { once: true });
    await grid.cut();
    grid.goTo('B2');
    await grid.paste();
    expect([raw('0:1'), raw('1:1')]).toEqual(['new', '=A2']);
  });

  it('does not clear a source when a new copy supersedes a pending cut', async () => {
    let release!: () => void;
    const write = navigator.clipboard.writeText;
    navigator.clipboard.writeText = () => new Promise((done) => { release = done; });
    const cut = grid.cut();
    navigator.clipboard.writeText = write;
    grid.goTo('C1');
    await grid.copy();
    release();
    await cut;
    expect(raw('0:1')).toBe('=A1');
  });

  it('does not clear the source when every clipboard write fails', async () => {
    const warning = vi.spyOn(console, 'warn').mockImplementation(() => {});
    navigator.clipboard.writeText = async () => { throw new Error('denied'); };
    try {
      await grid.cut();
      expect(raw('0:1')).toBe('=A1');
    } finally {
      warning.mockRestore();
    }
  });
});
