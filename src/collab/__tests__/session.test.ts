// @vitest-environment jsdom
/**
 * CollabSession against the memory sequencer: grids in jsdom, submissions and
 * deliveries held so each test decides the interleaving.
 */
import { afterEach, describe, expect, it, vi } from 'vitest';
import type { Workbook } from '../../engine/workbook.js';
import { applyOperations } from '../apply.js';
import type { Transaction } from '../operations.js';
import { type World, shared, world } from './harness.js';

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
      cols: 5,
      cells: {
        '0:0': { rawValue: 'Item' },
        '1:0': { rawValue: 'Pen' },
        '1:1': { rawValue: '12' },
        '2:0': { rawValue: 'Ink' },
        '2:1': { rawValue: '30' },
        '5:1': { rawValue: '=SUM(B2:B3)' },
      },
    },
  ],
};

const raw = (w: World, i: number, key: string) => w.clients[i].grid.getSheetData('Main').get(key)?.rawValue ?? '';
const said = (w: World, i: number) => (w.clients[i].grid as unknown as { _modeAnnouncement: string })._modeAnnouncement;

/** Everyone stores the same, and it is the log replayed on the initial workbook. */
function converged(w: World): void {
  const log: Transaction[] = w.sequencer.log.map((t) => ({ id: `seq:${t.seq}`, ops: t.ops, sequenced: t.sequenced, source: 'remote', applied: true }));
  const expected = shared(applyOperations(INITIAL, log));
  for (const c of w.clients) expect(shared(c.grid.getWorkbook())).toEqual(expected);
}

afterEach(() => {
  document.body.innerHTML = '';
});

describe('CollabSession', () => {
  it('sends a change, applies it on the others, and takes its own back as the confirmation', async () => {
    const w = await world(INITIAL, ['Ana', 'Bo']);
    const [a] = w.clients;
    a.grid.fromCSV('x', { start: { row: 3, col: 2 } });
    expect(a.session.pending).toBe(1);
    await w.settle();
    expect(raw(w, 1, '3:2')).toBe('x');
    expect(a.session.head).toBe(1);
    converged(w);
  });

  it('keeps one change in flight and sends the cell changes made meanwhile together', async () => {
    const w = await world(INITIAL, ['Ana', 'Bo']);
    const [a] = w.clients;
    const submitted: number[] = [];
    const submit = a.connection.submit.bind(a.connection);
    a.connection.submit = (s) => {
      submitted.push(s.ops.length);
      submit(s);
    };
    a.grid.fromCSV('1', { start: { row: 10, col: 0 } });
    a.grid.fromCSV('2', { start: { row: 11, col: 0 } });
    a.grid.fromCSV('3', { start: { row: 12, col: 0 } });
    expect(submitted).toEqual([1]);
    await w.settle();
    expect(submitted).toEqual([1, 2]);
    converged(w);
  });

  it('resends a cell change moved over a structural change that came first', async () => {
    const w = await world(INITIAL, ['Ana', 'Bo']);
    const [a, b] = w.clients;
    b.grid.insertRows(0, 2); // programmatic: applied at once
    a.grid.fromCSV('late', { start: { row: 2, col: 3 } });
    // Bo's insertion reaches the server first: Ana's write is refused as stale and resent
    w.sequencer.process();
    await w.settle();
    expect(raw(w, 0, '4:3')).toBe('late');
    expect(raw(w, 1, '4:3')).toBe('late');
    expect(w.sequencer.log.map((t) => t.sequenced)).toEqual([true, false]);
    converged(w);
  });

  it('holds back a co-editor\'s write to a field it is about to overwrite', async () => {
    const w = await world(INITIAL, ['Ana', 'Bo']);
    const [a, b] = w.clients;
    b.grid.fromCSV('Bo', { start: { row: 1, col: 0 } });
    a.grid.fromCSV('Ana', { start: { row: 1, col: 0 } });
    // Bo's write is sequenced first; Ana's after it (it wins)
    w.sequencer.process();
    a.connection.deliver(1); // Bo's write reaches Ana while hers is in flight
    expect(raw(w, 0, '1:0')).toBe('Ana');
    await w.settle();
    expect(raw(w, 0, '1:0')).toBe('Ana');
    expect(raw(w, 1, '1:0')).toBe('Ana');
    converged(w);
  });

  it('rolls back a refused change to what a co-editor wrote meanwhile', async () => {
    const w = await world(INITIAL, ['Ana', 'Bo']);
    const [a, b] = w.clients;
    b.grid.fromCSV('Bo', { start: { row: 1, col: 0 } });
    w.sequencer.process();
    w.sequencer.rejectNext('NOT_ALLOWED', a.connection.connectionId);
    a.grid.fromCSV('Ana', { start: { row: 1, col: 0 } });
    a.grid.fromCSV('kept', { start: { row: 9, col: 0 } });
    await w.settle();
    expect(raw(w, 0, '1:0')).toBe('Bo');
    expect(raw(w, 0, '9:0')).toBe('kept');
    expect(said(w, 0)).toBe('The server refused your change to 1 cell; it is put back');
    expect(a.grid.canUndo).toBe(true); // the second change, accepted
    converged(w);
  });

  it('gives up after the retry cap, rolls back and says so', async () => {
    const w = await world(INITIAL, ['Ana'], { maxRetries: 1 });
    const [a] = w.clients;
    w.sequencer.rejectNext('STALE_BASE');
    w.sequencer.rejectNext('STALE_BASE');
    a.grid.fromCSV('never', { start: { row: 1, col: 0 } });
    await w.settle();
    expect(raw(w, 0, '1:0')).toBe('Pen');
    expect(said(w, 0)).toBe('Your change to 1 cell could not be saved and is put back');
    converged(w);
  });

  it('confirms a proposal through the stream, and proposes again after a stale refusal', async () => {
    const w = await world(INITIAL, ['Ana', 'Bo']);
    const [a, b] = w.clients;
    // Bo's programmatic insertion reaches the server before Ana's proposal (a deletion of row 1)
    b.grid.insertRows(0, 1);
    a.grid.deleteSelectedRows();
    w.sequencer.process();
    await w.settle();
    expect(w.sequencer.log.map((t) => t.ops[0].type)).toEqual(['structure', 'structure']);
    // Ana's deletion still deleted the row it meant ("Item"), moved below Bo's
    expect(raw(w, 1, '0:0')).toBe('');
    expect(raw(w, 1, '1:0')).toBe('Pen');
    converged(w);
  });

  it('reloads on resync, making waiting changes again on the snapshot', async () => {
    const w = await world(INITIAL, ['Ana', 'Bo']);
    const [a, b] = w.clients;
    b.grid.fromCSV('Bo', { start: { row: 8, col: 0 } });
    w.sequencer.process();
    b.connection.deliver();
    a.grid.fromCSV('Ana', { start: { row: 9, col: 0 } });
    // Ana misses Bo's change: the server asks her to resync
    a.connection.close();
    a.connection = w.sequencer.connect({ author: 'Ana', manual: true, onMessage: (m) => a.session.receive(m) });
    a.session.resync(w.sequencer.snapshot());
    expect(raw(w, 0, '8:0')).toBe('Bo');
    // The change that was in flight may be in the snapshot already: it is made here once the server answers
    await w.settle();
    expect(raw(w, 0, '9:0')).toBe('Ana');
    expect(raw(w, 1, '9:0')).toBe('Ana');
    converged(w);
  });

  it('drops waiting changes it cannot move over structural changes it never saw, and says so', async () => {
    const w = await world(INITIAL, ['Ana', 'Bo']);
    const [a, b] = w.clients;
    b.grid.insertRows(0, 1);
    w.sequencer.process();
    a.grid.fromCSV('lost', { start: { row: 3, col: 3 } });
    a.session.resync(w.sequencer.snapshot());
    expect(said(w, 0)).toBe('The workbook was reloaded; your change to 1 cell could not be kept');
    expect(raw(w, 0, '0:0')).toBe('');
    expect(raw(w, 0, '4:3')).toBe('');
  });

  it('has one merge in effect for everyone when two people merge over each other, and undo of the other', async () => {
    const w = await world(INITIAL, ['Ana', 'Bo']);
    const [a, b] = w.clients;
    const at = (r1: number, c1: number, r2: number, c2: number) => ({ start: { row: r1, col: c1 }, end: { row: r2, col: c2 } });
    a.grid.mergeCells(at(10, 0, 10, 2));
    b.grid.mergeCells(at(10, 1, 12, 1));
    await w.settle();
    converged(w);
    expect(a.grid.getWorkbook().sheets[0].merges).toHaveLength(2);
    const [[only], [same]] = w.clients.map((c) => c.grid.getMergedRanges());
    expect(same).toEqual(only);
    expect(a.grid.getMergedRanges()).toHaveLength(1);
    // The one that lost is in effect once the other is taken back
    const [winner, loser] = only.end.row === 10 ? [a, b] : [b, a];
    expect(winner.grid.undo()).toBe(true);
    await w.settle();
    converged(w);
    expect(loser.grid.getMergedRanges()).toHaveLength(1);
    expect(loser.grid.getMergedRanges()).not.toEqual([only]);
    expect(winner.grid.getMergedRanges()).toEqual(loser.grid.getMergedRanges());
  });

  it('keeps what a co-editor writes under a merge, and says so', async () => {
    const w = await world(INITIAL, ['Ana', 'Bo']);
    const [a, b] = w.clients;
    b.grid.fromCSV('late', { start: { row: 1, col: 1 } });
    a.grid.mergeCells({ start: { row: 1, col: 0 }, end: { row: 1, col: 1 } });
    w.sequencer.process();
    await w.settle();
    converged(w);
    // Ana's clearing was sent last
    expect(raw(w, 0, '1:1')).toBe('');
    b.grid.fromCSV('again', { start: { row: 1, col: 1 } });
    await w.settle();
    expect(raw(w, 0, '1:0')).toBe('Pen');
    expect(raw(w, 0, '1:1')).toBe('again');
    expect(a.grid.describeCell({ row: 1, col: 0 })).toContain('hides 1 value');
    converged(w);
  });
});
