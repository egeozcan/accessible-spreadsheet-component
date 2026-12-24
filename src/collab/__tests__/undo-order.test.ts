// @vitest-environment jsdom
/**
 * Undo and redo in collaborative mode while the server has not answered yet:
 * steps are taken in the order they were asked for, one that waits for
 * another that is refused is not taken, and what a confirmed step changes is
 * what was sent for it.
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
      rows: 20,
      cols: 10,
      cells: {
        '0:0': { rawValue: 'Item' },
        '1:0': { rawValue: 'Pen' },
        '1:1': { rawValue: '30' },
        '1:7': { rawValue: 'far' },
        '2:0': { rawValue: 'Ink' },
        '2:1': { rawValue: '12' },
        '3:1': { rawValue: '7' },
        '6:2': { rawValue: '=B2*2' },
      },
    },
    { id: 'o', name: 'Other', rows: 10, cols: 5, cells: { '0:0': { rawValue: 'x' } } },
  ],
};

type Internals = {
  _selection: { moveTo(row: number, col: number): void };
  _isEditing: boolean;
  _editValue: string;
  _editingCellKey: string;
  _modeAnnouncement: string;
};
const inner = (g: Y11nSpreadsheet) => g as unknown as Internals;
const raw = (w: World, i: number, key: string) => w.clients[i].grid.getSheetData('Main').get(key)?.rawValue ?? '';
const both = (w: World, key: string) => [raw(w, 0, key), raw(w, 1, key)];
const said = (w: World) => inner(w.clients[0].grid)._modeAnnouncement;

async function select(g: Y11nSpreadsheet, row: number, col: number): Promise<void> {
  inner(g)._selection.moveTo(row, col);
  g.requestUpdate();
  await g.updateComplete;
}
const write = (g: Y11nSpreadsheet, row: number, col: number, text: string) => g.fromCSV(text || '""', { start: { row, col } });
const start = async () => {
  const w = await world(INITIAL, ['Ana', 'Bo']);
  return { w, g: w.clients[0].grid, me: w.clients[0] };
};

afterEach(() => {
  document.body.innerHTML = '';
});

describe('undo pressed again before the server answered', () => {
  it('puts a cell back where it was, after the deleted row above it is back', async () => {
    const { w, g } = await start();
    write(g, 3, 1, '');
    await select(g, 1, 0);
    g.deleteSelectedRows();
    await w.settle();
    expect(both(w, '1:1')).toEqual(['12', '12']);
    expect([g.undo(), g.undo()]).toEqual([true, true]);
    await w.settle();
    expect([both(w, '1:1'), both(w, '3:1'), both(w, '4:1')]).toEqual([['30', '30'], ['7', '7'], ['', '']]);
    converged(w, INITIAL);
    expect(g.canUndo).toBe(false);
  });

  it('does so with columns', async () => {
    const { w, g } = await start();
    write(g, 1, 7, '');
    await select(g, 0, 0);
    g.deleteSelectedColumns();
    await w.settle();
    g.undo();
    g.undo();
    await w.settle();
    expect([both(w, '1:7'), both(w, '1:0')]).toEqual([['far', 'far'], ['Pen', 'Pen']]);
    converged(w, INITIAL);
  });

  it('redoes in order too, and ends when nothing is left', async () => {
    const { w, g } = await start();
    write(g, 3, 1, 'new');
    await select(g, 1, 0);
    g.deleteSelectedRows();
    write(g, 5, 5, 'after');
    await w.settle();
    let steps = 0;
    while (g.canUndo && steps < 20) steps += Number(g.undo());
    expect(steps).toBe(3);
    expect([g.canUndo, g.canRedo]).toEqual([false, true]);
    await w.settle();
    expect([both(w, '3:1'), both(w, '1:1'), both(w, '5:5')]).toEqual([['7', '7'], ['30', '30'], ['', '']]);
    while (g.canRedo && steps < 20) steps += Number(g.redo());
    expect(steps).toBe(6);
    await w.settle();
    expect([both(w, '2:1'), both(w, '1:1')]).toEqual([['new', 'new'], ['12', '12']]);
    converged(w, INITIAL);
  });

  it('undoes an own insertion that still waits, not the edit before it', async () => {
    const { w, g } = await start();
    write(g, 3, 1, 'mine');
    await w.settle();
    await select(g, 1, 0);
    g.insertRowsAtSelection('above');
    expect(g.undo()).toBe(true);
    expect(raw(w, 0, '3:1')).toBe('mine');
    await w.settle();
    expect(both(w, '3:1')).toEqual(['mine', 'mine']);
    expect(g.rows).toBe(20);
    // An edit made after it is undone at once
    g.insertRowsAtSelection('above');
    write(g, 8, 1, 'later');
    g.undo();
    expect(raw(w, 0, '8:1')).toBe('');
    await w.settle();
    expect([g.rows, both(w, '4:1')]).toEqual([21, ['mine', 'mine']]);
    converged(w, INITIAL);
  });

  it('takes no step after one that is refused, and says so', async () => {
    const { w, g } = await start();
    write(g, 3, 1, 'mine');
    await select(g, 1, 0);
    g.deleteSelectedRows();
    await w.settle();
    w.sequencer.rejectNext('DENIED');
    g.undo();
    g.undo();
    await w.settle();
    expect(both(w, '2:1')).toEqual(['mine', 'mine']);
    expect(said(w)).toBe('Undo: not done, the server refused it. What was to be undone or redone after it was left as it is');
    // It can be tried again
    g.undo();
    await w.settle();
    expect(both(w, '1:1')).toEqual(['30', '30']);
    // An insertion that is refused has nothing to undo
    w.sequencer.rejectNext('DENIED');
    g.insertRowsAtSelection('above');
    g.undo();
    await w.settle();
    expect(both(w, '3:1')).toEqual(['mine', 'mine']);
    converged(w, INITIAL);
  });

  it('takes the next step under an open edit, which goes on', async () => {
    const { w, g } = await start();
    write(g, 3, 1, 'mine');
    await select(g, 1, 0);
    g.deleteSelectedRows();
    await w.settle();
    g.undo();
    g.undo();
    await select(g, 8, 1);
    g.shadowRoot!.querySelector('.ls-grid')!.dispatchEvent(new KeyboardEvent('keydown', { key: 't', bubbles: true, composed: true }));
    await g.updateComplete;
    await w.settle();
    expect([inner(g)._isEditing, inner(g)._editValue, inner(g)._editingCellKey]).toEqual([true, 't', '9:1']);
    expect(both(w, '3:1')).toEqual(['7', '7']);
    converged(w, INITIAL);
  });

  it('undoes a table in its turn', async () => {
    const { w, g } = await start();
    write(g, 3, 1, 'mine');
    g.addTable({ start: { row: 10, col: 0 }, end: { row: 12, col: 1 } }, { headers: 'insert' } as never);
    await w.settle();
    await select(g, 1, 0);
    g.deleteSelectedRows();
    await w.settle();
    for (let i = 0; i < 3; i++) g.undo();
    await w.settle();
    expect([g.getTables().length, w.clients[1].grid.getTables().length]).toEqual([0, 0]);
    expect(both(w, '3:1')).toEqual(['7', '7']);
    converged(w, INITIAL);
  });
});

describe('what a confirmed step changes', () => {
  it('is what was sent, whatever was typed meanwhile', async () => {
    const { w, g } = await start();
    await select(g, 1, 0);
    g.deleteSelectedRows();
    await w.settle();
    const broken = raw(w, 0, '5:2');
    expect(broken).toContain('#REF!');
    g.undo();
    // Typed over and put back while the undo waits: later than it, for everyone
    write(g, 5, 2, 'x');
    write(g, 5, 2, broken);
    await w.settle();
    expect(both(w, '6:2')).toEqual([broken, broken]);
    converged(w, INITIAL);
  });

  it('leaves out only the fields written since', async () => {
    const { w, g } = await start();
    await select(g, 1, 0);
    g.deleteSelectedRows();
    await w.settle();
    g.undo();
    write(g, 4, 4, 'since');
    await w.settle();
    expect([both(w, '6:2'), both(w, '5:4'), both(w, '1:0')]).toEqual([['=B2*2', '=B2*2'], ['since', 'since'], ['Pen', 'Pen']]);
    g.undo();
    await w.settle();
    expect(both(w, '5:4')).toEqual(['', '']);
    converged(w, INITIAL);
  });
});

describe('a proposal that nobody answers', () => {
  /** An edit, and an insertion that waits. */
  const waiting = async () => {
    const world_ = await start();
    write(world_.g, 3, 1, 'mine');
    await world_.w.settle();
    await select(world_.g, 1, 0);
    world_.g.insertRowsAtSelection('above');
    expect([world_.g.rows, world_.g.pendingProposal === null]).toEqual([20, false]);
    return world_;
  };

  it('is made at once when `collaborative` is turned off, and undone like any other change', async () => {
    const { w, g, me } = await waiting();
    me.session.dispose();
    const sent: boolean[] = [];
    g.onOperation(({ transaction }) => sent.push(transaction.applied));
    g.collaborative = false;
    expect([g.rows, g.pendingProposal, sent]).toEqual([21, null, [true]]);
    expect([raw(w, 0, '2:0'), raw(w, 0, '4:1')]).toEqual(['Pen', 'mine']);
    expect(said(w)).toBe('Inserted row 2');
    expect([g.undo(), g.rows, raw(w, 0, '3:1')]).toEqual([true, 20, 'mine']);
    expect([g.undo(), raw(w, 0, '3:1')]).toEqual([true, '7']);
    expect([g.canUndo, g.redo(), g.redo(), g.rows]).toEqual([false, true, true, 21]);
  });

  it('is followed by the steps that wait behind it', async () => {
    const { w, g, me } = await waiting();
    g.undo();
    expect(said(w)).toBe('Undo: waits until the server has answered to the change before it');
    g.undo();
    me.session.dispose();
    g.collaborative = false;
    expect([g.rows, raw(w, 0, '3:1'), g.pendingProposal, g.canUndo]).toEqual([20, '7', null, false]);
  });

  it('is made once for everyone when the session goes on', async () => {
    for (const answer of ['taken', 'refused'] as const) {
      const { w, g } = await waiting();
      if (answer === 'refused') w.sequencer.rejectNext('DENIED');
      g.collaborative = false;
      await w.settle();
      expect([g.rows, w.clients[1].grid.rows]).toEqual([21, 21]);
      converged(w, INITIAL);
      document.body.innerHTML = '';
    }
  });

  it('is refused by a session that stopped, with a word, and nothing waits behind it', async () => {
    const w = await world(INITIAL, ['Ana'], { onError: () => {} });
    const { grid: g, session } = w.clients[0];
    write(g, 3, 1, 'mine');
    await w.settle();
    await select(g, 1, 0);
    g.insertRowsAtSelection('above');
    g.undo();
    session.receive({ type: 'tx', seq: session.head + 1, base: 0, txId: 'z', sequenced: false, ops: [{ type: 'nonsense' }] as never, author: 'x' });
    expect(session.error).not.toBeNull();
    expect([g.pendingProposal, said(w)]).toEqual([null, 'Inserting or deleting rows or columns: not done, the server could not take it in time. What was to be undone or redone after it was left as it is']);
    expect([g.undo(), raw(w, 0, '3:1')]).toEqual([true, '7']);
    // So is one made now
    g.insertRowsAtSelection('above');
    expect([g.pendingProposal, g.rows]).toEqual([null, 20]);
    expect(said(w)).toContain('not done');
    session.resync(w.sequencer.snapshot());
    g.insertRowsAtSelection('above');
    await w.settle();
    // The first one had reached the server: it is there after all, with the workbook as the server has it
    expect(g.rows).toBe(22);
    converged(w, INITIAL);
  });
});
