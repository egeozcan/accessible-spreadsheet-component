// @vitest-environment jsdom
/**
 * Undo while others edit (stale-checked undo and redo, the history following
 * a co-editor's row changes and sorts, undo of a row change sent as the
 * inverse plus what it puts back) and collaborative mode (sequenced user
 * actions as proposals, confirmed, proposed again or dropped; refused cell
 * changes rolled back).
 */
import { afterEach, describe, expect, it, vi } from 'vitest';
import type { OperationDetail } from '../types.js';
import type { Y11nSpreadsheet } from '../y11n-spreadsheet.js';
import '../y11n-spreadsheet.js';
import type { Workbook } from '../engine/workbook.js';
import { applyOperations } from '../collab/apply.js';
import type { Transaction } from '../collab/operations.js';

// Several grids each: slow on a loaded machine, not wrong
vi.setConfig({ testTimeout: 30_000 });

const INITIAL: Workbook = {
  format: 'y11n-workbook',
  version: 1,
  sheets: [
    {
      id: 'm',
      name: 'Main',
      rows: 20,
      cols: 6,
      cells: {
        '0:0': { rawValue: 'Item' },
        '0:1': { rawValue: 'Qty' },
        '1:0': { rawValue: 'Pen' },
        '1:1': { rawValue: '12' },
        '2:0': { rawValue: 'Ink' },
        '2:1': { rawValue: '30' },
        '3:0': { rawValue: 'Cap' },
        '3:1': { rawValue: '7' },
        '6:1': { rawValue: '=B3*2' },
        '7:1': { rawValue: '=SUM(B2:B4)' },
      },
      colWidths: { '2': 90 },
    },
    { id: 'o', name: 'Other', rows: 10, cols: 4, cells: { '0:0': { rawValue: '=Main!B3' } } },
  ],
};

type Internals = {
  _selection: { moveTo(row: number, col: number, extend?: boolean): void };
  _undo(): boolean;
  _redo(): boolean;
  _modeAnnouncement: string;
  _handleSheetAdd(): void;
};
const internals = (el: Y11nSpreadsheet) => el as unknown as Internals;

const emitted = new WeakMap<Y11nSpreadsheet, OperationDetail[]>();

async function mount(options: { collaborative?: boolean; locale?: string } = {}): Promise<Y11nSpreadsheet> {
  const el = document.createElement('y11n-spreadsheet') as Y11nSpreadsheet;
  if (options.locale) el.setAttribute('locale', options.locale);
  document.body.appendChild(el);
  await el.updateComplete;
  el.loadWorkbook(INITIAL);
  if (options.collaborative) el.collaborative = true;
  await el.updateComplete;
  const log: OperationDetail[] = [];
  emitted.set(el, log);
  el.addEventListener('operation', (e) => log.push((e as CustomEvent<OperationDetail>).detail));
  return el;
}

function drain(el: Y11nSpreadsheet): Transaction[] {
  return emitted.get(el)!.splice(0).map((d) => d.transaction);
}

/** Relay what `from` emitted to `to`, as a server would. */
async function relay(from: Y11nSpreadsheet, to: Y11nSpreadsheet, author: string, log?: Transaction[]): Promise<Transaction[]> {
  const txs = drain(from);
  for (const tx of txs) to.applyRemote(JSON.parse(JSON.stringify(tx)) as Transaction, { author });
  log?.push(...txs);
  await to.updateComplete;
  return txs;
}

async function select(el: Y11nSpreadsheet, r1: number, c1: number, r2 = r1, c2 = c1): Promise<void> {
  internals(el)._selection.moveTo(r1, c1);
  internals(el)._selection.moveTo(r2, c2, true);
  el.requestUpdate();
  await el.updateComplete;
}

/** A user edit of one cell (Delete on a selection is the simplest user batch; this types). */
async function type(el: Y11nSpreadsheet, row: number, col: number, text: string): Promise<void> {
  await select(el, row, col);
  const grid = el.shadowRoot!.querySelector('.ls-grid') as HTMLElement;
  grid.dispatchEvent(new KeyboardEvent('keydown', { key: 'F2', bubbles: true, composed: true }));
  await el.updateComplete;
  const editor = el.shadowRoot!.querySelector('#editor') as HTMLInputElement;
  editor.value = text;
  editor.dispatchEvent(new Event('input', { bubbles: true }));
  await el.updateComplete;
  editor.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true, composed: true }));
  await el.updateComplete;
}

const raw = (el: Y11nSpreadsheet, sheet: string, key: string) => el.getSheetData(sheet).get(key)?.rawValue ?? '';
const fmt = (el: Y11nSpreadsheet, key: string) => el.getSheetData('Main').get(key)?.format;
const said = (el: Y11nSpreadsheet) => internals(el)._modeAnnouncement;

afterEach(() => {
  document.body.innerHTML = '';
});

describe('undo and redo while others edit', () => {
  it('undoes nothing a co-editor changed since, and says who', async () => {
    const a = await mount();
    const b = await mount();
    await type(a, 10, 2, 'mine');
    await relay(a, b, 'Me');
    await type(b, 10, 2, 'theirs');
    await relay(b, a, 'Ana');
    expect(internals(a)._undo()).toBe(false);
    expect(raw(a, 'Main', '10:2')).toBe('theirs');
    expect(said(a)).toBe('Nothing undone: Ana changed those cells since');
    expect(a.canRedo).toBe(false);
    expect(drain(a)).toEqual([]);
  });

  it('says it in Turkish too', async () => {
    const a = await mount({ locale: 'tr-TR' });
    const b = await mount();
    await type(a, 10, 2, 'benim');
    await relay(a, b, 'Ben');
    b.setCellFormat('10:2', { bold: true });
    await type(b, 10, 2, 'onun');
    await relay(b, a, 'Ana');
    expect(internals(a)._undo()).toBe(false);
    expect(said(a)).toBe('Hiçbir şey geri alınmadı: Ana bu hücreleri sonradan değiştirdi');
  });

  it('undoes the cells still as the change left them, and redo holds only those', async () => {
    const a = await mount();
    const b = await mount();
    await select(a, 12, 0, 12, 1);
    a.formatSelection({ bold: true });
    await relay(a, b, 'Me');
    b.setCellFormat('12:1', { italic: true });
    await relay(b, a, 'Ana');
    expect(internals(a)._undo()).toBe(true);
    expect(fmt(a, '12:0')).toBeUndefined();
    expect(fmt(a, '12:1')).toEqual({ bold: true, italic: true });
    expect(said(a)).toBe('Undone, except 1 cell Ana changed since');
    await relay(a, b, 'Me');
    expect(b.getWorkbook()).toEqual(a.getWorkbook());
    // Redo puts back only what was undone
    b.setCellFormat('12:1', { underline: true });
    await relay(b, a, 'Ana');
    expect(internals(a)._redo()).toBe(true);
    expect(fmt(a, '12:0')).toEqual({ bold: true });
    expect(fmt(a, '12:1')).toEqual({ bold: true, italic: true, underline: true });
  });

  it('checks each field on its own: a format undo is not stopped by a new value', async () => {
    const a = await mount();
    const b = await mount();
    await select(a, 1, 0);
    a.formatSelection({ bold: true });
    await relay(a, b, 'Me');
    await type(b, 1, 0, 'Pencil');
    await relay(b, a, 'Ana');
    expect(internals(a)._undo()).toBe(true);
    expect(fmt(a, '1:0')).toBeUndefined();
    expect(raw(a, 'Main', '1:0')).toBe('Pencil');
  });

  it('leaves a column width a co-editor changed since', async () => {
    const a = await mount();
    const b = await mount();
    a.setColumnWidths({ 0: 50, 1: 60 });
    await relay(a, b, 'Me');
    b.setColumnWidths({ 1: 70 });
    await relay(b, a, 'Ana');
    expect(internals(a)._undo()).toBe(true);
    const widths = a.getWorkbook().sheets[0].colWidths;
    expect(widths).toEqual({ '1': 70, '2': 90 });
  });

  it('moves the history with the cells through a co-editor\'s row insertion', async () => {
    const a = await mount();
    const b = await mount();
    await type(a, 10, 2, '=B3+1');
    await relay(a, b, 'Me');
    b.insertRows(0, 2);
    await relay(b, a, 'Ana');
    expect(raw(a, 'Main', '12:2')).toBe('=B5+1');
    expect(internals(a)._undo()).toBe(true);
    expect(raw(a, 'Main', '12:2')).toBe('');
    await relay(a, b, 'Me');
    expect(b.getWorkbook()).toEqual(a.getWorkbook());
  });

  it('drops what a deleted row held, and the history from the newest own row change down', async () => {
    const a = await mount();
    const b = await mount();
    await type(a, 15, 3, 'old'); // before the own row change: dropped
    a.insertRows(18, 1);
    await type(a, 11, 3, 'kept');
    await type(a, 5, 3, 'gone'); // its row is deleted
    await relay(a, b, 'Me');
    internals(a)._undo(); // 'gone' undone, then redone below: the redo stack is cleared by the remote change
    internals(a)._redo();
    expect(a.canRedo).toBe(false);
    internals(a)._undo();
    expect(a.canRedo).toBe(true);
    await relay(a, b, 'Me');
    b.deleteRows(5, 1);
    await relay(b, a, 'Ana');
    expect(a.canRedo).toBe(false);
    expect(internals(a)._undo()).toBe(true);
    expect(raw(a, 'Main', '10:3')).toBe('');
    // The own row insertion and everything before it went
    expect(a.canUndo).toBe(false);
  });

  it('rewrites formulas in other sheets\' history that refer to the changed sheet', async () => {
    const a = await mount();
    const b = await mount();
    a.activateSheet('Other');
    await type(a, 2, 0, '=Main!B4');
    await relay(a, b, 'Me');
    b.insertRows(0, 1);
    await relay(b, a, 'Ana');
    expect(raw(a, 'Other', '2:0')).toBe('=Main!B5');
    expect(internals(a)._undo()).toBe(true);
    expect(raw(a, 'Other', '2:0')).toBe('');
  });

  it('undoes a row deletion as the inverse plus what it destroyed, leaving what a co-editor wrote since', async () => {
    const a = await mount();
    const b = await mount();
    const log: Transaction[] = [];
    a.deleteRows(2, 1); // Ink: B7 (=B3*2) becomes #REF!, Other!A1 too
    await relay(a, b, 'Me', log);
    expect(raw(a, 'Main', '5:1')).toBe('=#REF!*2');
    // Ana writes in a row below, and over one #REF! cell
    await type(b, 8, 4, 'Ana was here');
    await type(b, 6, 1, '=1');
    await relay(b, a, 'Ana', log);
    expect(internals(a)._undo()).toBe(true);
    const [undo] = await relay(a, b, 'Me', log);
    expect(undo.ops[0]).toEqual({ type: 'structure', sheet: 'm', axis: 'row', kind: 'insert', index: 2, count: 1 });
    expect(undo.ops.slice(1).every((op) => op.type === 'setCells')).toBe(true);
    // The deleted row is back, Other!A1 too; Ana's cells moved down with their rows and were kept
    expect(raw(a, 'Main', '2:0')).toBe('Ink');
    expect(raw(a, 'Other', '0:0')).toBe('=Main!B3');
    expect(raw(a, 'Main', '9:4')).toBe('Ana was here');
    expect(raw(a, 'Main', '7:1')).toBe('=1');
    expect(raw(a, 'Main', '6:1')).toBe('=B3*2');
    expect(b.getWorkbook()).toEqual(a.getWorkbook());
    expect(applyOperations(INITIAL, log)).toEqual(a.getWorkbook());
  });

  it('undoes a sort as the way back, keeping a co-editor\'s write in a moved row', async () => {
    const a = await mount();
    const b = await mount();
    const log: Transaction[] = [];
    a.sort({ start: { row: 1, col: 0 }, end: { row: 3, col: 1 } }, { col: 1 });
    await relay(a, b, 'Me', log);
    expect(raw(a, 'Main', '1:0')).toBe('Cap');
    await type(b, 1, 1, '8');
    await relay(b, a, 'Ana', log);
    expect(internals(a)._undo()).toBe(true);
    await relay(a, b, 'Me', log);
    expect(raw(a, 'Main', '3:0')).toBe('Cap');
    expect(raw(a, 'Main', '3:1')).toBe('8');
    expect(b.getWorkbook()).toEqual(a.getWorkbook());
    expect(applyOperations(INITIAL, log)).toEqual(a.getWorkbook());
  });
});

describe('remote announcements in the grid\'s language', () => {
  it('says co-editors\' changes in Turkish', async () => {
    const a = await mount({ locale: 'tr-TR' });
    const b = await mount();
    await select(a, 1, 1);
    const region = () => a.shadowRoot!.querySelector('[data-remote-announcements]')!.textContent!.trim();
    await type(b, 1, 1, '5');
    await relay(b, a, 'Ana');
    await a.updateComplete;
    expect(region()).toBe('B2, Ana tarafından değiştirildi');
    b.insertRows(4, 2);
    b.deleteColumns(5, 1);
    b.renameSheet('Main', 'Ana sayfa');
    await relay(b, a, 'Ana');
    await new Promise((r) => setTimeout(r, 1050));
    await a.updateComplete;
    expect(region()).toBe(
      'Ana, 5. satırın üstüne 2 satır ekledi. Ana, F sütununu sildi. Ana, Main sayfasının adını Ana sayfa olarak değiştirdi'
    );
  });
});

describe('collaborative mode', () => {
  it('proposes a row insertion and makes it when the server confirms it', async () => {
    const a = await mount({ collaborative: true });
    await select(a, 4, 0);
    expect(a.insertRowsAtSelection('above')).toBe(true);
    const [proposal] = drain(a);
    expect(proposal).toMatchObject({ applied: false, sequenced: true, source: 'user' });
    expect(proposal.ops).toEqual([{ type: 'structure', sheet: 'm', axis: 'row', kind: 'insert', index: 4, count: 1 }]);
    expect(a.rows).toBe(20);
    expect(a.pendingProposal).toBe(proposal.id);
    expect(a.confirmTransaction(proposal.id)).toBe(true);
    expect(a.rows).toBe(21);
    expect(a.canUndo).toBe(true);
    expect(said(a)).toBe('Inserted row 5');
    // Its operations already went out
    expect(drain(a)).toEqual([]);
    expect(a.pendingProposal).toBeNull();
  });

  it('queues a sequenced action behind the one proposed', async () => {
    const a = await mount({ collaborative: true });
    a.sortSelection();
    await select(a, 4, 0);
    a.insertRowsAtSelection('above');
    a.deleteSelectedRows();
    const [first] = drain(a);
    expect(first.ops[0].type).toBe('sort');
    expect(drain(a)).toEqual([]);
    a.confirmTransaction(first.id);
    const [insert] = drain(a);
    expect(insert.ops[0]).toMatchObject({ type: 'structure', kind: 'insert', index: 4 });
    a.confirmTransaction(insert.id);
    const [second] = drain(a);
    expect(second.ops).toEqual([{ type: 'structure', sheet: 'm', axis: 'row', kind: 'delete', index: 4, count: 1 }]);
    expect(second.applied).toBe(false);
  });

  it('proposes again, moved, after a co-editor\'s change; drops what no longer fits', async () => {
    const a = await mount({ collaborative: true });
    const b = await mount();
    await select(a, 4, 0);
    a.insertRowsAtSelection('above');
    const [first] = drain(a);
    b.insertRows(0, 2);
    await relay(b, a, 'Ana');
    expect(a.rejectTransaction(first.id, { reason: 'stale' })).toBe(true);
    const [again] = drain(a);
    expect(again.id).not.toBe(first.id);
    expect(again.ops).toEqual([{ type: 'structure', sheet: 'm', axis: 'row', kind: 'insert', index: 6, count: 1 }]);

    // A deletion of a row a co-editor deleted first
    a.confirmTransaction(again.id);
    await select(a, 10, 0);
    a.deleteSelectedRows();
    const [del] = drain(a);
    b.deleteRows(9, 3);
    await relay(b, a, 'Ana');
    a.rejectTransaction(del.id, { reason: 'stale' });
    expect(drain(a)).toEqual([]);
    expect(said(a)).toBe('Inserting or deleting rows or columns: not done, the workbook changed in a way that rules it out');
  });

  it('drops a refused proposal, and says so', async () => {
    const a = await mount({ collaborative: true });
    await select(a, 0, 0);
    a.deleteSelectedRows();
    const [p] = drain(a);
    a.rejectTransaction(p.id, { reason: 'denied' });
    expect(a.rows).toBe(20);
    expect(said(a)).toBe('Inserting or deleting rows or columns: not done, the server refused it');
    expect(a.pendingProposal).toBeNull();
  });

  it('applies programmatic sequenced calls and cell edits at once', async () => {
    const a = await mount({ collaborative: true });
    a.insertRows(0, 1);
    await type(a, 0, 0, 'x');
    const txs = drain(a);
    expect(txs.map((t) => [t.applied, t.sequenced])).toEqual([
      [true, true],
      [true, false],
    ]);
    expect(raw(a, 'Main', '0:0')).toBe('x');
  });

  it('rolls back a refused cell change and takes it out of the history', async () => {
    const a = await mount({ collaborative: true });
    await type(a, 1, 0, 'Pencil');
    const [tx] = drain(a);
    expect(a.rejectTransaction(tx.id, { reason: 'denied' })).toBe(true);
    expect(raw(a, 'Main', '1:0')).toBe('Pen');
    expect(a.canUndo).toBe(false);
    expect(said(a)).toBe('The server refused your change to 1 cell; it is put back');
    expect(drain(a)).toEqual([]);
  });

  it('proposes the undo of a row change, and redo after it is made', async () => {
    const a = await mount({ collaborative: true });
    const b = await mount();
    const log: Transaction[] = [];
    await select(a, 2, 0);
    a.deleteSelectedRows();
    let [p] = drain(a);
    a.confirmTransaction(p.id);
    b.applyRemote({ ...p, applied: true });
    log.push(p);
    expect(internals(a)._undo()).toBe(true);
    [p] = drain(a);
    expect(p).toMatchObject({ applied: false, source: 'undo' });
    expect(raw(a, 'Main', '2:0')).toBe('Cap');
    a.confirmTransaction(p.id);
    b.applyRemote({ ...p, applied: true });
    log.push(p);
    expect(raw(a, 'Main', '2:0')).toBe('Ink');
    expect(b.getWorkbook()).toEqual(a.getWorkbook());
    expect(applyOperations(INITIAL, log)).toEqual(a.getWorkbook());
    expect(a.canRedo).toBe(true);
    internals(a)._redo();
    [p] = drain(a);
    expect(p.source).toBe('redo');
    a.confirmTransaction(p.id);
    expect(raw(a, 'Main', '2:0')).toBe('Cap');
  });

  it('proposes a sort, sheet and name changes', async () => {
    const a = await mount({ collaborative: true });
    await select(a, 1, 1, 3, 1);
    a.sortSelection('descending');
    let [p] = drain(a);
    expect(p.ops[0].type).toBe('sort');
    expect(raw(a, 'Main', '1:0')).toBe('Pen');
    a.confirmTransaction(p.id);
    expect(raw(a, 'Main', '1:0')).toBe('Ink');

    internals(a)._handleSheetAdd();
    [p] = drain(a);
    expect(p.ops[0]).toMatchObject({ type: 'addSheet', name: 'Sheet3' });
    expect(a.sheets).toEqual(['Main', 'Other']);
    a.confirmTransaction(p.id);
    expect(a.sheets).toEqual(['Main', 'Other', 'Sheet3']);
    expect(a.getSheetId('Sheet3')).toBe((p.ops[0] as { sheet: string }).sheet);
  });
});
