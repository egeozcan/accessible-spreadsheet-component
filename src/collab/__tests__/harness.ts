/**
 * Grids co-editing through `CollabSession` and the memory sequencer, for the
 * session tests and the convergence property test (jsdom).
 */
import { expect } from 'vitest';
import type { Y11nSpreadsheet } from '../../y11n-spreadsheet.js';
import '../../y11n-spreadsheet.js';
import { type Workbook, requiredVersion } from '../../engine/workbook.js';
import { applyOperations } from '../apply.js';
import type { Transaction } from '../operations.js';
import { CollabSession } from '../session.js';
import { type MemoryConnection, type MemorySequencer, type MemorySequencerOptions, createMemorySequencer } from '../memory-sequencer.js';

export interface Client {
  name: string;
  grid: Y11nSpreadsheet;
  session: CollabSession;
  connection: MemoryConnection;
  resyncs: number;
  /** Snapshots on their way (`lateSnapshots`): what hands them over */
  fetches: Array<() => void>;
}

export interface World {
  sequencer: MemorySequencer;
  clients: Client[];
  /** Deliver and process until nothing moves (bounded) */
  settle(): Promise<void>;
}

export async function world(
  initial: Workbook,
  names: string[],
  options: { manual?: boolean; collaborative?: boolean; maxRetries?: number; lateSnapshots?: boolean; authorize?: MemorySequencerOptions['authorize']; onError?: (error: Error) => void } = {}
): Promise<World> {
  const manual = options.manual ?? true;
  const sequencer = createMemorySequencer(initial, { manual, authorize: options.authorize });
  const clients: Client[] = [];
  for (const name of names) {
    const grid = document.createElement('y11n-spreadsheet') as Y11nSpreadsheet;
    grid.setAttribute('grid-label', name);
    document.body.appendChild(grid);
    await grid.updateComplete;
    grid.loadWorkbook(initial);
    grid.collaborative = options.collaborative ?? true;
    await grid.updateComplete;
    const client = { name, grid, resyncs: 0, fetches: [] as Array<() => void> } as Client;
    client.connection = sequencer.connect({
      author: name,
      manual,
      onMessage: (message) => client.session.receive(message),
    });
    client.session = new CollabSession(grid, {
      connectionId: client.connection.connectionId,
      head: 0,
      lastStructuralSeq: 0,
      submit: (submission) => client.connection.submit(submission),
      maxRetries: options.maxRetries,
      onError: options.onError,
      onResyncNeeded: () => {
        client.resyncs++;
        if (options.lateSnapshots) {
          const snapshot = sequencer.snapshot();
          return void client.fetches.push(() => client.session.resync(snapshot));
        }
        // As a host would: fetch the snapshot, then hand it over
        queueMicrotask(() => client.session.resync(sequencer.snapshot()));
      },
    });
    clients.push(client);
  }
  const settle = async () => {
    for (let round = 0; round < 200; round++) {
      let moved = sequencer.process();
      for (const c of clients) {
        moved += c.connection.deliver();
        for (const handOver of c.fetches.splice(0)) handOver();
      }
      await new Promise((r) => setTimeout(r, 0));
      const busy = clients.some((c) => c.grid.busy || c.session.pending > 0 || c.connection.waiting > 0 || c.session.resyncing);
      if (!moved && !busy && sequencer.queued === 0) return;
    }
    throw new Error('the world did not settle');
  };
  return { sequencer, clients, settle };
}

/** Everyone stores the same, and it is the log replayed on the initial workbook. */
export function converged(w: World, initial: Workbook): void {
  const log: Transaction[] = w.sequencer.log.map((t) => ({ id: `seq:${t.seq}`, ops: t.ops, sequenced: t.sequenced, source: 'remote', applied: true }));
  const expected = shared(applyOperations(initial, log));
  for (const c of w.clients) expect(shared(c.grid.getWorkbook()), c.name).toEqual(expected);
}

type Drawn = {
  _isEditing: boolean;
  _selection: { activeCell: { row: number; col: number } };
  _rowAxis: { isHidden(i: number): boolean };
  _colAxis: { isHidden(i: number): boolean };
};

/**
 * What is wrong with where the keyboard is in a grid that is drawn: its active
 * cell is shown, and the one tab stop its cells have; and focus that was in
 * the grid (`had`) still is.
 */
export function focusProblems(grid: Y11nSpreadsheet, had: boolean): string[] {
  const { _isEditing: editing, _selection: selection, _rowAxis: rows, _colAxis: cols } = grid as unknown as Drawn;
  const { row, col } = selection.activeCell;
  const out: string[] = [];
  if (!editing && (rows.isHidden(row) || cols.isHidden(col))) out.push(`the active cell ${row}:${col} is hidden`);
  const stops = [...grid.shadowRoot!.querySelectorAll<HTMLElement>('.ls-cell[tabindex="0"]')].map((el) => `${el.dataset.row}:${el.dataset.col}`);
  if (stops.length !== 1 || stops[0] !== `${row}:${col}`) out.push(`tab stops: ${stops.join(', ') || 'none'}, active: ${row}:${col}`);
  // Not when it is in another grid: a dialog of a co-editor's opened late, on what is a page of its own really
  if (had && (document.activeElement ?? document.body) === document.body) out.push('the focus left the grid');
  return out;
}

/** A workbook without what is each reader's own: filters, protection, read-only and unlocked flags. */
export function shared(workbook: Workbook): Workbook {
  const copy = JSON.parse(JSON.stringify(workbook)) as Workbook;
  for (const sheet of copy.sheets) {
    delete sheet.filter;
    delete sheet.tableFilters;
    delete sheet.protection;
    for (const cell of Object.values(sheet.cells)) {
      delete (cell as { readOnly?: boolean }).readOnly;
      delete (cell as { unlocked?: boolean }).unlocked;
    }
  }
  delete (copy as { protection?: unknown }).protection;
  // Which may be all that took a newer version
  copy.version = requiredVersion(copy.sheets);
  return copy;
}
