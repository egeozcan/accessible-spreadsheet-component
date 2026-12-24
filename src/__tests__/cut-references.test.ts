// @vitest-environment jsdom
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import type { BeforeChangeDetail, OperationDetail } from '../types.js';
import type { Operation } from '../collab/operations.js';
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

  describe('while others edit', () => {
    let n = 0;
    const sheetId = (name = 'Sheet1') => {
      const book = grid.getWorkbook();
      return book.sheets.find((sheet) => sheet.name === name)!.id;
    };
    const remote = (...ops: Operation[]) => grid.applyRemote({ id: `bo:${++n}`, ops, sequenced: ops.some((op) => op.type !== 'setCells'), source: 'user', applied: true });
    const write = (key: string, value: string, name?: string) => remote({ type: 'setCells', sheet: sheetId(name), cells: [{ key, value }] });
    const rows = (kind: 'insert' | 'delete', index: number, name?: string) => remote({ type: 'structure', sheet: sheetId(name), axis: 'row', kind, index, count: 1 });

    it('a write elsewhere, on this sheet or another, leaves the cut a move', async () => {
      grid.addSheet('Other', { rows: 5, cols: 5 });
      await grid.cut();
      write('4:4', 'x');
      write('0:0', 'y', 'Other');
      grid.goTo('B2');
      await grid.paste();
      expect(raw('1:1')).toBe('=A1');
    });

    it('a write into the cut cells makes it a copy', async () => {
      await grid.cut();
      write('0:1', 'x');
      grid.goTo('B2');
      await grid.paste();
      expect([raw('0:1'), raw('1:1')]).toEqual(['x', '=A2']);
    });

    it('what the formulas refer to moves, and they follow it', async () => {
      grid.addSheet('Other', { rows: 5, cols: 5 });
      grid.fromCSV('=A1+Other!A1', { start: { row: 0, col: 1 } });
      await grid.cut();
      rows('insert', 0);
      rows('insert', 0, 'Other');
      const sheet = sheetId('Other');
      remote({ type: 'renameSheet', sheet, name: 'Data' }, { type: 'structure', sheet, axis: 'row', kind: 'insert', index: 0, count: 1 });
      // The cut cell is in row 2 now: this one is not it
      write('0:1', 'x');
      grid.goTo('B4');
      await grid.paste();
      expect(raw('3:1')).toBe('=A2+Data!A3');
    });

    it('its row deleted, there is nothing left to touch', async () => {
      await grid.cut();
      rows('delete', 0);
      write('0:1', 'x');
      grid.goTo('B4');
      await grid.paste();
      expect(raw('3:1')).toBe('=#REF!');
    });

    it('a write while the clipboard is written does not stop the cut; one into its cells does', async () => {
      const cut = grid.cut();
      write('4:4', 'x');
      await cut;
      expect(raw('0:1')).toBe('');
      grid.goTo('C1');
      const second = grid.cut();
      write('0:2', 'y');
      await second;
      expect(raw('0:2')).toBe('y');
    });

    it('a comment goes along with the cells it was cut with', async () => {
      const id = grid.addComment({ row: 0, col: 1 }, 'Hm', { author: { name: 'Ann' } });
      await grid.cut();
      rows('insert', 0);
      write('5:5', 'x');
      grid.goTo('B4');
      await grid.paste();
      expect(grid.getComments().map((c) => [c.id, c.cell])).toEqual([[id, { row: 3, col: 1 }]]);
    });

    it('merged cells are moved, not left behind where the rows moved them', async () => {
      grid.mergeCells({ start: { row: 1, col: 3 }, end: { row: 2, col: 4 } });
      grid.goTo('D2');
      await grid.cut();
      rows('insert', 0);
      grid.goTo('B6');
      await grid.paste();
      expect(grid.getMergedRanges()).toEqual([{ start: { row: 5, col: 1 }, end: { row: 6, col: 2 } }]);
    });

    it('goes on over an own insertion that is confirmed, but not over a change the user makes', async () => {
      grid.collaborative = true;
      let sent = '';
      grid.addEventListener('operation', (e) => { const { transaction } = (e as CustomEvent<OperationDetail>).detail; if (!transaction.applied) sent = transaction.id; });
      grid.goTo('A1');
      grid.insertRowsAtSelection('above');
      grid.goTo('B1');
      await grid.cut();
      grid.confirmTransaction(sent);
      grid.goTo('B4');
      await grid.paste();
      expect(raw('3:1')).toBe('=A2');
      grid.goTo('C2');
      await grid.cut();
      grid.fromCSV('mine', { start: { row: 6, col: 5 } });
      grid.goTo('C3');
      await grid.paste();
      expect(raw('2:2')).toBe('=A3');
    });
  });
});
