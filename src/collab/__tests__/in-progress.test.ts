// @vitest-environment jsdom
/**
 * What the server says while the grid is in the middle of something: an open
 * edit, a paste applied over several frames, a reload, changes made at once
 * by code. Nothing typed is lost or sent for another cell, and everyone ends
 * with the same workbook. Random histories of the same are in
 * `mixed-convergence.test.ts`.
 */
import { afterEach, describe, expect, it, vi } from 'vitest';
import type { Workbook } from '../../engine/workbook.js';
import type { Y11nSpreadsheet } from '../../y11n-spreadsheet.js';
import { type World, converged, world } from './harness.js';

// Several grids each: slow on a loaded machine, not wrong
vi.setConfig({ testTimeout: 30_000 });

const INITIAL: Workbook = {
  format: 'y11n-workbook',
  version: 1,
  sheets: [
    {
      id: 'm',
      name: 'Main',
      rows: 40,
      cols: 30,
      cells: {
        '0:0': { rawValue: 'Item' },
        '0:1': { rawValue: 'Qty' },
        '1:0': { rawValue: 'Pen' },
        '1:1': { rawValue: '30' },
        '2:0': { rawValue: 'Ink' },
        '2:1': { rawValue: '12' },
        '3:0': { rawValue: 'Cap' },
        '3:1': { rawValue: '7' },
      },
    },
    { id: 'o', name: 'Other', rows: 10, cols: 5, cells: { '0:0': { rawValue: '=Main!B3' } } },
  ],
};

type Internals = {
  _selection: { moveTo(row: number, col: number, extend?: boolean): void };
  _isEditing: boolean;
  _editValue: string;
  _editingCellKey: string | null;
  _modeAnnouncement: string;
  _pasteInProgress: boolean;
  _undo(): boolean;
  _handlePaste(): Promise<void>;
};
const inner = (g: Y11nSpreadsheet) => g as unknown as Internals;
const raw = (w: World, i: number, key: string, sheet = 'Main') => w.clients[i].grid.getSheetData(sheet).get(key)?.rawValue ?? '';
const said = (w: World, i: number) => inner(w.clients[i].grid)._modeAnnouncement;

async function select(g: Y11nSpreadsheet, r1: number, c1: number, r2 = r1, c2 = c1): Promise<void> {
  inner(g)._selection.moveTo(r1, c1);
  inner(g)._selection.moveTo(r2, c2, true);
  g.requestUpdate();
  await g.updateComplete;
}

const editor = (g: Y11nSpreadsheet) => g.shadowRoot!.querySelector<HTMLTextAreaElement>('#editor')!;

/** Start typing over a cell, and leave the editor open. */
async function startTyping(g: Y11nSpreadsheet, row: number, col: number, text: string): Promise<void> {
  await select(g, row, col);
  g.focus();
  const cell = g.shadowRoot!.activeElement ?? g.shadowRoot!.querySelector('.ls-grid')!;
  cell.dispatchEvent(new KeyboardEvent('keydown', { key: text[0], bubbles: true, composed: true }));
  await g.updateComplete;
  editor(g).value = text;
  editor(g).dispatchEvent(new Event('input', { bubbles: true }));
  await g.updateComplete;
}

async function press(g: Y11nSpreadsheet, key: string): Promise<void> {
  editor(g).dispatchEvent(new KeyboardEvent('keydown', { key, bubbles: true, composed: true }));
  await g.updateComplete;
}

const settled = (g: Y11nSpreadsheet) => g.updateComplete.then(() => new Promise((r) => setTimeout(r, 0)));

/** 625 cells, which a paste writes over two frames. */
const LARGE = Array.from({ length: 25 }, (_, r) => Array.from({ length: 25 }, (_, c) => `p${r}.${c}`).join('\t')).join('\n');

/** Start pasting; `done` waits for its end (in an object, so that awaiting the start doesn't). */
async function startPaste(g: Y11nSpreadsheet, row: number, col: number, text = LARGE): Promise<{ done: Promise<void> }> {
  Object.defineProperty(navigator, 'clipboard', { configurable: true, value: { readText: () => Promise.resolve(text) } });
  await select(g, row, col);
  const done = inner(g)._handlePaste();
  for (let i = 0; i < 50 && !inner(g)._pasteInProgress; i++) await Promise.resolve();
  expect(inner(g)._pasteInProgress).toBe(true);
  return { done };
}

afterEach(() => {
  document.body.innerHTML = '';
});

describe('an edit open while an own change is confirmed', () => {
  it('goes on and follows its cell when an own insertion is confirmed', async () => {
    const w = await world(INITIAL, ['Ana', 'Bo']);
    const [a] = w.clients;
    await select(a.grid, 10, 0);
    a.grid.insertRowsAtSelection('above');
    await startTyping(a.grid, 13, 1, 'half');
    await w.settle();
    await settled(a.grid);
    expect(w.sequencer.log).toHaveLength(1);
    expect(inner(a.grid)._isEditing).toBe(true);
    expect(inner(a.grid)._editValue).toBe('half');
    expect(inner(a.grid)._editingCellKey).toBe('14:1');
    expect(a.grid.getSelection().activeCell).toEqual({ row: 14, col: 1 });
    await press(a.grid, 'Enter');
    await w.settle();
    expect([raw(w, 0, '14:1'), raw(w, 1, '14:1')]).toEqual(['half', 'half']);
    expect(raw(w, 1, '13:1')).toBe('');
    converged(w, INITIAL);
  });

  it('follows its row through an own sort, and through that of a co-editor', async () => {
    for (const sorter of [0, 1]) {
      const w = await world(INITIAL, ['Ana', 'Bo']);
      const [a] = w.clients;
      await select(w.clients[sorter].grid, 1, 1);
      w.clients[sorter].grid.sortSelection('ascending');
      // Pen, 30: goes from row 2 to row 4
      await startTyping(a.grid, 1, 1, '31');
      await w.settle();
      expect(inner(a.grid)._editingCellKey).toBe('3:1');
      expect(a.grid.getSelection().activeCell).toEqual({ row: 3, col: 1 });
      await press(a.grid, 'Enter');
      await w.settle();
      expect([raw(w, 1, '3:0'), raw(w, 1, '3:1'), raw(w, 1, '1:1')]).toEqual(['Pen', '31', '7']);
      converged(w, INITIAL);
      document.body.innerHTML = '';
    }
  });

  it('ends, and says so, when the confirmed change deletes its row', async () => {
    const w = await world(INITIAL, ['Ana', 'Bo']);
    const [a] = w.clients;
    await select(a.grid, 13, 0);
    a.grid.deleteSelectedRows();
    await startTyping(a.grid, 13, 1, 'gone');
    await w.settle();
    expect(inner(a.grid)._isEditing).toBe(false);
    expect(said(w, 0)).toBe('Edit of B14 cancelled: Deleted row 14. What you type is ignored until you press an arrow key, Enter, F2 or Escape');
    expect(w.sequencer.log).toHaveLength(1);
    converged(w, INITIAL);
  });

  it('goes on while the sheet it is not on changes, without that sheet being shown', async () => {
    const w = await world(INITIAL, ['Ana', 'Bo']);
    const [a] = w.clients;
    await select(a.grid, 1, 0);
    a.grid.insertRowsAtSelection('above');
    a.grid.activateSheet('Other');
    await startTyping(a.grid, 4, 2, 'here');
    await w.settle();
    expect(a.grid.activeSheet).toBe('Other');
    expect([inner(a.grid)._isEditing, inner(a.grid)._editValue]).toEqual([true, 'here']);
    await press(a.grid, 'Enter');
    await w.settle();
    expect(raw(w, 1, '4:2', 'Other')).toBe('here');
    expect(raw(w, 0, '0:0', 'Other')).toBe('=Main!B4');
    a.grid.undo();
    a.grid.undo();
    await w.settle();
    expect(raw(w, 1, '2:0')).toBe('Ink');
    converged(w, INITIAL);
  });

  it('goes on while a reference is picked on the sheet that changes', async () => {
    const w = await world(INITIAL, ['Ana', 'Bo']);
    const [a] = w.clients;
    await select(a.grid, 10, 0);
    a.grid.insertRowsAtSelection('above');
    await startTyping(a.grid, 13, 1, '=');
    await press(a.grid, 'ArrowUp');
    expect(inner(a.grid)._editValue).toBe('=B13');
    await w.settle();
    expect(inner(a.grid)._editingCellKey).toBe('14:1');
    // The cell picked moved too, and the next arrow goes on from it
    expect(inner(a.grid)._editValue).toBe('=B14');
    await press(a.grid, 'ArrowUp');
    expect(inner(a.grid)._editValue).toBe('=B13');
    await press(a.grid, 'Enter');
    await w.settle();
    expect(raw(w, 1, '14:1')).toBe('=B13');
    converged(w, INITIAL);
  });

  it('goes on when an own sheet or table change is confirmed', async () => {
    const w = await world(INITIAL, ['Ana', 'Bo']);
    const [a] = w.clients;
    a.grid.addTable({ start: { row: 0, col: 0 }, end: { row: 3, col: 1 } });
    await w.settle();
    (a.grid as unknown as { _handleSheetAdd(): void })._handleSheetAdd();
    // Taking the table away again waits behind the sheet
    a.grid.undo();
    await startTyping(a.grid, 6, 1, 'on');
    await w.settle();
    expect([a.grid.activeSheet, inner(a.grid)._isEditing, inner(a.grid)._editValue]).toEqual(['Main', true, 'on']);
    expect([a.grid.sheets.length, a.grid.getTables().length]).toEqual([3, 0]);
    await press(a.grid, 'Enter');
    await w.settle();
    expect(raw(w, 1, '6:1')).toBe('on');
    converged(w, INITIAL);
  });

  it('has its references moved while it is only half a formula', async () => {
    const w = await world(INITIAL, ['Ana', 'Bo']);
    const [a, b] = w.clients;
    await startTyping(a.grid, 6, 3, '=B3&Other!A1&"');
    editor(a.grid).setSelectionRange(3, 3);
    b.grid.insertRows(1);
    b.grid.renameSheet('Other', 'Prices');
    await w.settle();
    await settled(a.grid);
    expect(inner(a.grid)._editValue).toBe('=B4&Prices!A1&"');
    expect(editor(a.grid).selectionStart).toBe(3);
    editor(a.grid).value += 'x"';
    editor(a.grid).dispatchEvent(new Event('input', { bubbles: true }));
    await press(a.grid, 'Enter');
    await w.settle();
    expect(raw(w, 1, '7:3')).toBe('=B4&Prices!A1&"x"');
    converged(w, INITIAL);
  });

  it('keeps what is typed in the formula bar, for the cell it was typed for', async () => {
    const w = await world(INITIAL, ['Ana', 'Bo']);
    const [a, b] = w.clients;
    const bar = a.grid.shadowRoot!.querySelector('y11n-formula-bar')!;
    const field = bar.shadowRoot!.querySelector<HTMLTextAreaElement>('.formula-input')!;
    await select(a.grid, 10, 0);
    a.grid.insertRowsAtSelection('above');
    await select(a.grid, 13, 1);
    field.focus();
    field.value = 'bar';
    field.dispatchEvent(new Event('input', { bubbles: true }));
    await w.settle();
    await settled(a.grid);
    expect(field.value).toBe('bar');
    // A co-editor's write to the cell and row above it leave the text alone too
    b.grid.fromCSV('theirs', { start: { row: 14, col: 1 } });
    b.grid.insertRows(0, 1);
    await w.settle();
    await settled(a.grid);
    expect(field.value).toBe('bar');
    field.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true, composed: true }));
    await w.settle();
    expect(raw(w, 1, '15:1')).toBe('bar');
    expect(raw(w, 1, '13:1')).toBe('');
    converged(w, INITIAL);
  });
});

describe('a paste applied over several frames', () => {
  it('goes out before what arrives meanwhile, and follows it', async () => {
    const w = await world(INITIAL, ['Ana', 'Bo']);
    const [a, b] = w.clients;
    b.grid.insertRows(2, 1);
    b.grid.fromCSV('Bo', { start: { row: 29, col: 24 } });
    w.sequencer.process();
    const { done } = await startPaste(a.grid, 5, 0);
    a.connection.deliver(1);
    // Finished at once, so that the row can be inserted into it
    expect(inner(a.grid)._pasteInProgress).toBe(false);
    expect(a.session.head).toBe(1);
    await done;
    await w.settle();
    for (const i of [0, 1]) expect([raw(w, i, '6:0'), raw(w, i, '30:24')]).toEqual(['p0.0', 'p24.24']);
    converged(w, INITIAL);
    expect(inner(a.grid)._undo()).toBe(true);
    await w.settle();
    expect(raw(w, 1, '6:0')).toBe('');
    converged(w, INITIAL);
  });

  it('is finished before an own insertion is confirmed or refused', async () => {
    for (const reason of [undefined, 'DENIED', 'STALE_BASE']) {
      const w = await world(INITIAL, ['Ana', 'Bo']);
      const [a] = w.clients;
      await select(a.grid, 2, 0);
      a.grid.insertRowsAtSelection('above');
      if (reason) w.sequencer.rejectNext(reason);
      w.sequencer.process();
      const { done } = await startPaste(a.grid, 5, 0);
      a.connection.deliver();
      await done;
      await w.settle();
      expect(raw(w, 1, reason === 'DENIED' ? '29:24' : '30:24')).toBe('p24.24');
      converged(w, INITIAL);
      document.body.innerHTML = '';
    }
  });

  it('is finished before a refused change is put back, and before a reload', async () => {
    const w = await world(INITIAL, ['Ana', 'Bo']);
    const [a] = w.clients;
    a.grid.fromCSV('no', { start: { row: 5, col: 0 } });
    w.sequencer.rejectNext('DENIED');
    w.sequencer.process();
    let { done } = await startPaste(a.grid, 5, 0);
    a.connection.deliver();
    await done;
    await w.settle();
    expect(raw(w, 1, '5:0')).toBe('p0.0');
    converged(w, INITIAL);
    ({ done } = await startPaste(a.grid, 6, 1));
    a.session.receive({ type: 'resync' });
    a.session.resync(w.sequencer.snapshot());
    await done;
    await w.settle();
    expect(raw(w, 1, '6:1')).toBe('p0.0');
    converged(w, INITIAL);
  });
});

describe('someone who goes on during a paste', () => {
  it('keeps the formats and names that code gives meanwhile', async () => {
    const w = await world(INITIAL, ['Ana', 'Bo']);
    const { grid } = w.clients[0];
    // With a formula in it, a paste shows its cells only when all of them are there
    const { done } = await startPaste(grid, 10, 0, LARGE.replace('p0.0', '=Other!A1'));
    grid.setCellFormat('10:1', { bold: true });
    grid.renameSheet('Other', 'Ref');
    await done;
    await w.settle();
    expect(grid.getSheetData('Main').get('10:1')).toMatchObject({ rawValue: 'p0.1', format: { bold: true } });
    expect(raw(w, 0, '10:0')).toBe('=Ref!A1');
    converged(w, INITIAL);
  });

  it('keeps the selection and what is typed in the formula bar when it ends', async () => {
    const w = await world(INITIAL, ['Ana', 'Bo']);
    const { grid } = w.clients[0];
    const { done } = await startPaste(grid, 10, 0);
    await select(grid, 5, 1);
    const bar = grid.shadowRoot!.querySelector('y11n-formula-bar')!;
    const field = bar.shadowRoot!.querySelector<HTMLTextAreaElement>('.formula-input')!;
    field.focus();
    field.value = 'bar';
    field.dispatchEvent(new Event('input', { bubbles: true }));
    await done;
    await settled(grid);
    expect([inner(grid)._editingCellKey ?? bar.cellRef, field.value, raw(w, 0, '5:1'), raw(w, 0, '10:0')]).toEqual(['B6', 'bar', '', 'p0.0']);
    expect(bar.shadowRoot!.activeElement).toBe(field);
    await w.settle();
    converged(w, INITIAL);
  });

  it('keeps what is typed in the formula bar for a cell the paste writes', async () => {
    for (const text of [LARGE, LARGE.replace('p0.0', '=Other!A1')]) {
      const w = await world(INITIAL, ['Ana', 'Bo']);
      const { grid } = w.clients[0];
      const { done } = await startPaste(grid, 10, 0, text);
      await select(grid, 34, 1);
      const field = grid.shadowRoot!.querySelector('y11n-formula-bar')!.shadowRoot!.querySelector<HTMLTextAreaElement>('.formula-input')!;
      field.focus();
      field.value = '15%';
      field.dispatchEvent(new Event('input', { bubbles: true }));
      await done;
      await settled(grid);
      expect([field.value, raw(w, 0, '34:1')]).toEqual(['15%', 'p24.1']);
      field.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true, composed: true }));
      await settled(grid);
      expect([field.value, raw(w, 0, '34:1')]).toEqual(['15%', '0.15']);
      await w.settle();
      converged(w, INITIAL);
      document.body.innerHTML = '';
    }
  });
});

describe('a reload while a change is on its way', () => {
  it('moves the change with rows inserted at once by code', async () => {
    for (const reason of [undefined, 'DENIED']) {
      const w = await world(INITIAL, ['Ana', 'Bo']);
      const [a] = w.clients;
      a.grid.fromCSV('late', { start: { row: 13, col: 1 } });
      a.session.receive({ type: 'resync' });
      a.session.resync(w.sequencer.snapshot());
      expect(raw(w, 0, '13:1')).toBe('late');
      a.grid.insertRows(5, 2);
      if (reason) w.sequencer.rejectNext(reason);
      w.sequencer.process(1);
      if (reason) w.sequencer.rejectNext(reason);
      await w.settle();
      expect([raw(w, 0, '15:1'), raw(w, 1, '15:1')]).toEqual(reason ? ['', ''] : ['late', 'late']);
      converged(w, INITIAL);
      document.body.innerHTML = '';
    }
  });

  it('keeps what is being typed, unless its cell may have moved unseen', async () => {
    const w = await world(INITIAL, ['Ana', 'Bo']);
    const [a, b] = w.clients;
    await startTyping(a.grid, 6, 1, 'on');
    a.session.receive({ type: 'resync' });
    a.session.resync(w.sequencer.snapshot());
    expect([inner(a.grid)._isEditing, inner(a.grid)._editValue, inner(a.grid)._editingCellKey]).toEqual([true, 'on', '6:1']);
    b.grid.insertRows(2, 1);
    w.sequencer.process();
    a.session.receive({ type: 'resync' });
    a.session.resync(w.sequencer.snapshot());
    expect(inner(a.grid)._isEditing).toBe(false);
    expect(said(w, 0)).toBe('Edit of B7 cancelled: the workbook was reloaded. What you type is ignored until you press an arrow key, Enter, F2 or Escape');
    await w.settle();
    converged(w, INITIAL);
  });

  it('leaves whoever is in the formula bar there when nothing was typed', async () => {
    const w = await world(INITIAL, ['Ana']);
    const { grid } = w.clients[0];
    await select(grid, 6, 1);
    const bar = grid.shadowRoot!.querySelector<HTMLElement>('y11n-formula-bar')!;
    const field = bar.shadowRoot!.querySelector<HTMLTextAreaElement>('.formula-input')!;
    for (const options of [{}, { preserveView: true }, { preserveView: true, preserveEdit: true }]) {
      field.focus();
      const before = said(w, 0);
      grid.loadWorkbook(INITIAL, options);
      await settled(grid);
      expect([grid.shadowRoot!.activeElement, bar.shadowRoot!.activeElement, said(w, 0)]).toEqual([bar, field, before]);
      // What is typed now is for the cell the bar shows
      field.value = '55';
      field.dispatchEvent(new Event('input', { bubbles: true }));
      field.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true, composed: true }));
      await settled(grid);
      const { row, col } = 'preserveView' in options ? { row: 6, col: 1 } : { row: 0, col: 0 };
      expect(raw(w, 0, `${row}:${col}`)).toBe('55');
      await select(grid, 6, 1);
    }
  });

  it('puts back what the server has when a change made after the reload is refused', async () => {
    const w = await world(INITIAL, ['Ana', 'Bo']);
    const [a, b] = w.clients;
    b.grid.fromCSV('Bo', { start: { row: 1, col: 0 } });
    w.sequencer.process();
    b.connection.deliver();
    a.grid.fromCSV('one', { start: { row: 1, col: 0 } });
    a.session.receive({ type: 'resync' });
    a.session.resync(w.sequencer.snapshot());
    // Typed over the change that is still on its way, which is then taken
    a.grid.fromCSV('two', { start: { row: 1, col: 0 } });
    w.sequencer.process(1);
    a.connection.deliver();
    w.sequencer.rejectNext('DENIED', a.connection.connectionId);
    await w.settle();
    expect(w.sequencer.workbook().sheets[0].cells['1:0'].rawValue).toBe('one');
    expect(raw(w, 0, '1:0')).toBe('one');
    converged(w, INITIAL);
  });
});

describe('a listener that writes while a reload is under way', () => {
  it('has its change after the ones made again, for everyone', async () => {
    for (const taken of [false, true]) {
      const w = await world(INITIAL, ['Ana', 'Bo']);
      const [a] = w.clients;
      a.grid.fromCSV('abc', { start: { row: 6, col: 0 } });
      if (taken) w.sequencer.process();
      a.grid.addEventListener('data-change', () => {
        if (raw(w, 0, '6:0') === 'abc') a.grid.fromCSV('ABC', { start: { row: 6, col: 0 } });
      });
      a.session.receive({ type: 'resync' });
      a.session.resync(w.sequencer.snapshot());
      expect(raw(w, 0, '6:0')).toBe('ABC');
      a.grid.fromCSV('next', { start: { row: 7, col: 0 } });
      await w.settle();
      expect([raw(w, 0, '6:0'), raw(w, 1, '6:0'), raw(w, 0, '7:0'), raw(w, 1, '7:0')]).toEqual(['ABC', 'ABC', 'next', 'next']);
      converged(w, INITIAL);
      document.body.innerHTML = '';
    }
  });

  it('may insert rows then', async () => {
    const w = await world(INITIAL, ['Ana', 'Bo']);
    const [a] = w.clients;
    a.grid.fromCSV('mine', { start: { row: 6, col: 0 } });
    a.grid.addEventListener('data-change', () => a.grid.insertRows(2, 1), { once: true });
    a.session.receive({ type: 'resync' });
    a.session.resync(w.sequencer.snapshot());
    expect(raw(w, 0, '7:0')).toBe('mine');
    await w.settle();
    expect(raw(w, 1, '7:0')).toBe('mine');
    converged(w, INITIAL);
  });

  it('sends nothing else under a txId that was sent', async () => {
    const w = await world(INITIAL, ['Ana', 'Bo']);
    const [a, b] = w.clients;
    const sent = new Map<string, Set<string>>();
    const submit = a.connection.submit.bind(a.connection);
    a.connection.submit = (s) => {
      sent.set(s.txId, (sent.get(s.txId) ?? new Set()).add(JSON.stringify([s.base, s.ops])));
      submit(s);
    };
    a.grid.fromCSV('one', { start: { row: 6, col: 0 } });
    a.session.receive({ type: 'resync' });
    a.grid.fromCSV('two', { start: { row: 7, col: 0 } });
    a.session.resync(w.sequencer.snapshot());
    a.grid.fromCSV('three', { start: { row: 8, col: 0 } });
    // A second reload after the rows moved: what was sent is not what waits now
    await select(b.grid, 1, 0);
    b.grid.insertRowsAtSelection('above');
    w.sequencer.process();
    a.session.receive({ type: 'resync' });
    a.session.resync(w.sequencer.snapshot());
    await w.settle();
    for (const [id, contents] of sent) expect([id, contents.size]).toEqual([id, 1]);
    expect([raw(w, 1, '7:0'), raw(w, 1, '8:0'), raw(w, 1, '9:0')]).toEqual(['one', 'two', 'three']);
    converged(w, INITIAL);
  });
});

describe('what the server says while a snapshot is fetched', () => {
  it('is applied on the snapshot, as in the example of the README', async () => {
    const w = await world(INITIAL, ['Ana', 'Bo']);
    const [a, b] = w.clients;
    a.session.receive({ type: 'resync' });
    // The snapshot is made, and on its way
    const snapshot = w.sequencer.snapshot();
    b.grid.fromCSV('meanwhile', { start: { row: 6, col: 0 } });
    w.sequencer.process();
    b.connection.deliver();
    b.grid.insertRows(1, 1);
    w.sequencer.process();
    a.connection.deliver();
    expect(a.session.head).toBe(0);
    const resyncs = a.resyncs;
    a.session.resync(snapshot);
    expect(a.session.head).toBe(w.sequencer.head);
    expect(raw(w, 0, '7:0')).toBe('meanwhile');
    expect(a.resyncs).toBe(resyncs);
    await w.settle();
    converged(w, INITIAL);
  });

  it('is not lost with a snapshot older than what the grid shows', async () => {
    const w = await world(INITIAL, ['Ana', 'Bo']);
    const [a, b] = w.clients;
    const snapshot = w.sequencer.snapshot();
    b.grid.fromCSV('early', { start: { row: 6, col: 0 } });
    w.sequencer.process();
    b.connection.deliver();
    b.grid.insertRows(1, 1);
    w.sequencer.process();
    a.connection.deliver();
    a.grid.fromCSV('mine', { start: { row: 12, col: 0 } });
    // A page that fetches one of its own accord
    a.session.resync(snapshot);
    expect([a.session.head, raw(w, 0, '7:0'), raw(w, 0, '12:0')]).toEqual([2, 'early', 'mine']);
    await w.settle();
    converged(w, INITIAL);
  });
});

describe('a snapshot that comes late', () => {
  it('changes nothing after a newer one, whose transactions the session never saw', async () => {
    const w = await world(INITIAL, ['Ana', 'Bo']);
    const [a, b] = w.clients;
    const early = w.sequencer.snapshot();
    b.grid.fromCSV('one', { start: { row: 6, col: 0 } });
    w.sequencer.process();
    // Both fetched by the page: the one asked for last is there first
    a.session.resync(w.sequencer.snapshot());
    a.session.resync(early);
    expect([a.session.head, raw(w, 0, '6:0')]).toEqual([1, 'one']);
    await w.settle();
    converged(w, INITIAL);
  });

  it('is brought forward also after an earlier one was', async () => {
    const w = await world(INITIAL, ['Ana', 'Bo']);
    const [a, b] = w.clients;
    const early = w.sequencer.snapshot();
    b.grid.fromCSV('one', { start: { row: 6, col: 0 } });
    w.sequencer.process();
    a.connection.deliver();
    a.session.resync(early);
    a.session.resync(early);
    expect([a.session.head, raw(w, 0, '6:0')]).toEqual([1, 'one']);
  });

  it('is asked for again when it is needed, and loaded when there is no other', async () => {
    const w = await world(INITIAL, ['Ana', 'Bo'], { lateSnapshots: true });
    const [a, b] = w.clients;
    const early = w.sequencer.snapshot();
    b.grid.fromCSV('one', { start: { row: 6, col: 0 } });
    w.sequencer.process();
    a.session.resync(w.sequencer.snapshot());
    w.sequencer.requestResync(a.connection.connectionId);
    a.connection.deliver();
    expect(a.session.resyncing).toBe(true);
    a.session.resync(early);
    expect([a.resyncs, a.session.resyncing, raw(w, 0, '6:0')]).toEqual([2, true, 'one']);
    // A server that was put back to it
    a.session.resync(early);
    expect([a.session.head, a.session.resyncing, raw(w, 0, '6:0')]).toEqual([0, false, '']);
  });
});

describe('what the page changes', () => {
  it('leaves an open edit and the formula bar alone when it formats a cell', async () => {
    const w = await world(INITIAL, ['Ana']);
    const { grid } = w.clients[0];
    await startTyping(grid, 6, 1, 'half');
    grid.setCellFormat('0:0', { bold: true });
    await settled(grid);
    expect([inner(grid)._isEditing, inner(grid)._editValue, raw(w, 0, '6:1')]).toEqual([true, 'half', '']);
  });

  it('can add a sheet with the name that a proposal waits with', async () => {
    const w = await world(INITIAL, ['Ana', 'Bo']);
    const [a] = w.clients;
    (a.grid as unknown as { _handleSheetAdd(): void })._handleSheetAdd();
    a.grid.addSheet();
    await w.settle();
    expect(a.grid.sheets).toEqual(['Main', 'Other', 'Sheet3']);
    converged(w, INITIAL);
  });
});

describe('what a listener changes', () => {
  it('is sent after the change it listened to, whatever event told it', async () => {
    for (const type of ['selection-change', 'data-change', 'recalculate', 'structure-change']) {
      const w = await world(INITIAL, ['Ana', 'Bo']);
      const [a, b] = w.clients;
      let left = 1;
      a.grid.addEventListener(type, () => {
        if (left-- === 1) a.grid.setCellFormat('4:1', { bold: true });
      });
      await select(a.grid, 2, 0);
      left = 1;
      a.grid.insertRowsAtSelection('above');
      await w.settle();
      left = 1;
      b.grid.insertRows(1, 1);
      await w.settle();
      converged(w, INITIAL);
      left = 1;
      a.grid.insertRows(1, 1);
      await w.settle();
      converged(w, INITIAL);
      document.body.innerHTML = '';
    }
  });
});

describe('a transaction the session cannot read', () => {
  const unknown = { type: 'tx', seq: 1, base: 0, txId: 'new:1', sequenced: false, author: 'Bo', ops: [{ type: 'setSparkle', sheet: 'm' }] } as never;

  it('stops the session, which says so, until it is given a snapshot', async () => {
    const errors: Error[] = [];
    const w = await world(INITIAL, ['Ana', 'Bo'], { onError: (e) => void errors.push(e) });
    const [a] = w.clients;
    a.session.receive(unknown);
    expect(errors).toHaveLength(1);
    expect(a.session.error).toBe(errors[0]);
    expect(errors[0].message).toContain('is not a known operation');
    // Not acknowledged, and nothing goes out on a workbook the session doesn't know
    expect(a.session.head).toBe(0);
    a.grid.fromCSV('mine', { start: { row: 6, col: 0 } });
    expect(w.sequencer.process()).toBe(0);
    a.session.receive({ type: 'tx', seq: 2, base: 1, txId: 'x:1', sequenced: false, author: 'Bo', ops: [{ type: 'setCells', sheet: 'm', cells: [{ key: '0:0', value: 'x' }] }] });
    expect(raw(w, 0, '0:0')).toBe('Item');
    a.session.resync(w.sequencer.snapshot());
    expect(a.session.error).toBeNull();
    await w.settle();
    expect(raw(w, 1, '6:0')).toBe('mine');
    converged(w, INITIAL);
  });

  it('throws what is wrong for a host that does not listen for errors', async () => {
    const w = await world(INITIAL, ['Ana']);
    const [a] = w.clients;
    expect(() => a.session.receive(unknown)).toThrow(/is not a known operation/);
    expect(a.session.error).not.toBeNull();
    expect(() => a.session.resync({ workbook: { ...INITIAL, version: 99 as never }, head: 1, lastStructuralSeq: 0 })).toThrow();
    expect(a.session.error).not.toBeNull();
    expect(a.session.head).toBe(0);
  });
});

