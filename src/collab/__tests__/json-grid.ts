/**
 * A `CollabGrid` that is only workbook JSON: what `CollabSession` drives when
 * no component is there. Everything goes through the modules the real grid
 * uses (commands, `applyOperations()`, the batches of `batch.ts`), so
 * co-editing of what a sheet stores is tested without a DOM.
 */
import type { Workbook } from '../../engine/workbook.js';
import type { Command } from '../../objects/command.js';
import { workbookView } from '../../objects/__tests__/view.js';
import type { OperationDetail, RejectTransactionOptions } from '../../types.js';
import { applyOperations } from '../apply.js';
import { type OperationsBatch, followBatch, freshOperations, invertOperations } from '../batch.js';
import { type MemoryConnection, type MemorySequencer, createMemorySequencer } from '../memory-sequencer.js';
import { type Operation, type Transaction, type TransactionSource, isSequenced } from '../operations.js';
import { type CollabGrid, CollabSession } from '../session.js';

type Plan = (workbook: Workbook) => Operation[] | null;

export class JsonGrid implements CollabGrid {
  private _listeners = new Set<(detail: OperationDetail) => void>();
  private _count = 0;
  private _undo: Array<OperationsBatch & { txIds: string[] }> = [];
  private _redo: Array<OperationsBatch & { txIds: string[] }> = [];
  private _proposal: { id: string; plan: Plan; ops: Operation[] } | null = null;

  constructor(
    readonly clientId: string,
    public workbook: Workbook
  ) {}

  get sheets(): string[] {
    return this.workbook.sheets.map((s) => s.name);
  }

  getSheetId(name: string): string {
    return this.workbook.sheets.find((s) => s.name === name)!.id;
  }

  onOperation(listener: (detail: OperationDetail) => void): () => void {
    this._listeners.add(listener);
    return () => this._listeners.delete(listener);
  }

  // ─── What a user does ───────────────────────────────

  /** A change anyone may make at once: cells, sizes, objects. */
  change(ops: Operation[] | null, source: TransactionSource = 'user'): boolean {
    if (!ops || ops.length === 0) return false;
    if (ops.some(isSequenced)) throw new Error('a sequenced change is proposed');
    const inverse = invertOperations(ops, workbookView(this.workbook));
    const id = this._emitted(ops, true, source, inverse);
    if (source === 'user') {
      this._undo.push({ next: inverse, left: ops, txIds: [id] });
      this._redo = [];
    }
    return true;
  }

  command(command: Command): boolean {
    return this.change(command.plan(workbookView(this.workbook)));
  }

  /** A change that has to be made in the order the server gives: rows, sorts, tables. One at a time. */
  propose(plan: Plan): void {
    if (this._proposal) return;
    const ops = plan(this.workbook);
    if (!ops || ops.length === 0) return;
    const id = `${this.clientId}:${++this._count}`;
    this._proposal = { id, plan, ops };
    this._emit({ transaction: { id, ops, sequenced: true, source: 'user', applied: false } });
  }

  undo(): void {
    this._step(this._undo, this._redo, 'undo');
  }

  redo(): void {
    this._step(this._redo, this._undo, 'redo');
  }

  private _step(from: typeof this._undo, to: typeof this._undo, source: 'undo' | 'redo'): void {
    const batch = from.pop();
    if (!batch) return;
    const { ops } = freshOperations(batch, workbookView(this.workbook));
    if (ops.length === 0) return;
    const inverse = invertOperations(ops, workbookView(this.workbook));
    to.push({ next: inverse, left: ops, txIds: [this._emitted(ops, true, source, inverse)] });
  }

  private _emitted(ops: Operation[], applied: boolean, source: TransactionSource, inverse: Operation[]): string {
    const transaction: Transaction = { id: `${this.clientId}:${++this._count}`, ops, sequenced: false, source, applied };
    this.workbook = applyOperations(this.workbook, transaction);
    this._emit({ transaction, inverse });
    return transaction.id;
  }

  private _emit(detail: OperationDetail): void {
    for (const listener of this._listeners) listener(JSON.parse(JSON.stringify(detail)) as OperationDetail);
  }

  // ─── What the session asks for ──────────────────────

  applyRemote(transaction: Transaction): boolean {
    for (const op of transaction.ops) this._apply(op);
    return true;
  }

  private _apply(op: Operation): void {
    const over = op.type === 'structure' ? { sheet: op.sheet, change: op } : op.type === 'sort' ? op : null;
    if (over) {
      const names = new Map(this.workbook.sheets.map((s) => [s.id, s.name]));
      const context = { sheetName: (id: string) => names.get(id) };
      const follow = (batch: (typeof this._undo)[number]) => {
        const moved = followBatch(batch, over, context);
        return moved ? [{ ...moved, txIds: batch.txIds }] : [];
      };
      this._undo = this._undo.flatMap(follow);
      this._redo = this._redo.flatMap(follow);
    }
    this.workbook = applyOperations(this.workbook, { id: 'r:1', ops: [op], sequenced: isSequenced(op), source: 'remote', applied: true });
  }

  confirmTransaction(id: string): boolean {
    if (this._proposal?.id !== id) return false;
    const { ops } = this._proposal;
    this._proposal = null;
    for (const op of ops) this._apply(op);
    return true;
  }

  rejectTransaction(id: string | string[], { reason, restore }: RejectTransactionOptions = {}): boolean {
    const ids = [id].flat();
    if (this._proposal && ids.includes(this._proposal.id)) {
      const { plan } = this._proposal;
      this._proposal = null;
      if (reason === 'stale') this.propose(plan);
      return true;
    }
    for (const op of restore ?? []) this._apply(op);
    const stays = (batch: { txIds: string[] }) => !batch.txIds.some((t) => ids.includes(t));
    this._undo = this._undo.filter(stays);
    this._redo = this._redo.filter(stays);
    return true;
  }

  loadWorkbook(workbook: Workbook): void {
    this.workbook = workbook;
    this._undo = [];
    this._redo = [];
    this._proposal = null;
  }
}

export interface JsonClient {
  name: string;
  grid: JsonGrid;
  session: CollabSession;
  connection: MemoryConnection;
}

export interface JsonWorld {
  sequencer: MemorySequencer;
  clients: JsonClient[];
  /** Deliver and process until nothing moves */
  settle(): void;
}

export function jsonWorld(initial: Workbook, names: string[]): JsonWorld {
  const sequencer = createMemorySequencer(initial, { manual: true });
  const resync = new Set<CollabSession>();
  const clients = names.map((name): JsonClient => {
    const client = { name, grid: new JsonGrid(name, initial) } as JsonClient;
    client.connection = sequencer.connect({ author: name, manual: true, onMessage: (message) => client.session.receive(message) });
    client.session = new CollabSession(client.grid, {
      connectionId: client.connection.connectionId,
      head: 0,
      lastStructuralSeq: 0,
      submit: (submission) => client.connection.submit(submission),
      onResyncNeeded: () => void resync.add(client.session),
    });
    return client;
  });
  const settle = () => {
    for (let round = 0; round < 500; round++) {
      let moved = sequencer.process();
      for (const session of resync) {
        resync.delete(session);
        session.resync(sequencer.snapshot());
        moved++;
      }
      for (const c of clients) moved += c.connection.deliver();
      if (!moved) {
        if (clients.some((c) => c.session.pending > 0 || c.session.resyncing)) throw new Error('a change waits for nothing');
        return;
      }
    }
    throw new Error('the world did not settle');
  };
  return { sequencer, clients, settle };
}
