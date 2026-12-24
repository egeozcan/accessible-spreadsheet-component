/**
 * `CollabSession`: one grid co-editing through a server that orders
 * transactions (ERP ADR-0089 and ADR-0091 describe the protocol):
 *
 * - The client submits `{ connectionId, txId, base, sequenced, ops }`, one
 *   transaction in flight at a time. The server refuses it when `base > head`,
 *   when `base < lastStructuralSeq` (its coordinates are stale) or when it is
 *   sequenced and `base < head`; otherwise it gets `seq = head + 1`.
 * - Every accepted transaction comes back on the stream as `tx` (one's own
 *   included: that is its confirmation), in order; a refusal (`reject`) only
 *   to its submitter, after every lower-numbered `tx`. `resync` asks for a
 *   snapshot.
 *
 * The grid shows the workbook at `head` with this client's waiting changes
 * made on it, one after the other: one in flight, the others queued behind it
 * (consecutive cell changes are sent together). Each is kept in the
 * coordinates it is sent in, those of `head` with the changes before it:
 *
 * - What comes in goes under them (`_rebase()`): they move over it, and a
 *   write to a field that one of them writes is not shown but becomes what
 *   that change goes back to (`Entry.inverse`).
 * - What a refused change goes back to goes over the ones behind it
 *   (`_withdraw()`): to the next that writes the field, or past the rows and
 *   columns they moved. A refusal for being stale resends the change, a few
 *   times at most.
 * - `head` moves on once a transaction is applied. One that can't be read or
 *   applied stops the session (`error`) until it gets a snapshot.
 *
 * Transport-agnostic and DOM-free: it drives a grid through `CollabGrid`
 * (which `<y11n-spreadsheet>` implements) and hands submissions to `submit`.
 */
import type { Workbook } from '../engine/workbook.js';
import type { OperationDetail, RejectTransactionOptions } from '../types.js';
import { jsonClone, jsonEqual } from '../utils/json.js';
import {
  type LwwOperation,
  type Operation,
  type Transaction,
  entityKeyOf,
  isSequenced,
  operationFieldEntries,
  operationFields,
} from './operation-types.js';
import { parseOperations, readBack, sheetReader, transformOperation } from './operations.js';
import { applyOperations } from './apply.js';
import { compactOperations, headerWrite, writtenFields } from './batch.js';

// Moved to operation-types.ts; kept here so existing imports keep working
export { operationFields };

/** What the session needs of a grid (`<y11n-spreadsheet>` has all of it). */
export interface CollabGrid {
  /** Prefix of the grid's transaction ids, and of the session's */
  readonly clientId: string;
  /** Sheet names in tab order */
  readonly sheets: string[];
  getSheetId(name: string): string;
  /** Listen to the grid's `operation` events; returns what stops listening */
  onOperation(listener: (detail: OperationDetail) => void): () => void;
  applyRemote(transaction: Transaction, options?: { author?: string }): boolean;
  confirmTransaction(id: string): boolean;
  rejectTransaction(id: string | string[], options?: RejectTransactionOptions): boolean;
  loadWorkbook(workbook: Workbook, options?: { preserveView?: boolean; preserveEdit?: boolean }): void;
  announceCollaboration?(notice: 'dropped', count: number): void;
  /** Finish a change that is applied over several frames, so that it is emitted before what the server says is applied */
  flush?(): void;
}

/** What the session sends to the server. */
export interface Submission {
  connectionId: string;
  /** The session's id for it; a resend after a resync keeps it, so a server can answer it was taken */
  txId: string;
  /** The head the transaction was made on */
  base: number;
  sequenced: boolean;
  ops: Operation[];
}

/** An accepted transaction, as the stream carries it. */
export interface SequencedTransaction {
  seq: number;
  base: number;
  txId: string;
  sequenced: boolean;
  ops: Operation[];
  /** Who made it (the host's id for them: `authorName` turns it into what is announced) */
  author: string;
}

/** What the server sends that the session handles. */
export type SequencerMessage =
  | ({ type: 'tx' } & SequencedTransaction)
  | { type: 'reject'; txId: string; reason: string; head: number; lastStructuralSeq: number }
  | { type: 'resync' };

/** A snapshot to resync from: the workbook at `head`. */
export interface SessionSnapshot {
  workbook: Workbook;
  head: number;
  lastStructuralSeq: number;
}

export interface CollabSessionOptions {
  /** This connection's id, sent with each submission */
  connectionId: string;
  /** The head and last structural seq of the workbook the grid holds (from the load) */
  head: number;
  lastStructuralSeq: number;
  /** Send a submission to the server; its outcome comes back through `receive()` */
  submit(submission: Submission): void;
  /** The name announced for an author ("B3 changed by Ana") */
  authorName?(author: string): string | undefined;
  /** The session needs a snapshot (`resync()`): a gap in the stream, `resync`, or a change it cannot resend */
  onResyncNeeded?(): void;
  /**
   * The session stopped (`CollabSession.error`): a transaction or a snapshot
   * could not be read, because a newer version made it for one, or not be
   * applied. Without this, `receive()` and `resync()` throw the error
   */
  onError?(error: Error): void;
  /** Whether a refusal reason means "made on an older workbook": resent. Default: `STALE_BASE`, `STALE_STRUCTURE` */
  isRetriable?(reason: string): boolean;
  /** Resends of one change before giving up on it (announced, rolled back). Default 5 */
  maxRetries?: number;
  /** Custom function names the grids register (see `transformContext()`) */
  functions?: Iterable<string>;
}

/** A change waiting to be accepted: one grid transaction, or several cell transactions sent together. */
interface Entry {
  ops: Operation[];
  /** The grid's transaction ids it holds */
  gridIds: string[];
  sequenced: boolean;
  /** A proposal (`applied: false`): made by the grid only when confirmed */
  proposal: boolean;
  /** Sheet names by id, where it was made */
  names: Map<string, string>;
  /** What each field it writes goes back to when it is refused: the field at `head`, with the waiting changes before this one */
  inverse: Map<string, LwwOperation>;
  retries: number;
  /** As it was sent: sent again after a resync it is the same to the letter, since the server may have it */
  sent?: Submission;
  /** To be sent again */
  resend?: boolean;
}

const DEFAULT_RETRIABLE = new Set(['STALE_BASE', 'STALE_STRUCTURE']);
/** What the server accepted is applied, however large */
const UNLIMITED = { operations: Number.MAX_SAFE_INTEGER, cellEntries: Number.MAX_SAFE_INTEGER };

/** Transactions applied, to bring forward a snapshot older than they are, and messages kept for the snapshot asked for */
const REMEMBERED = 1000;

/** One co-editing session of one grid. */
export class CollabSession {
  private _head: number;
  private _lastStructural: number;
  private _inFlight: Entry | null = null;
  private _queue: Entry[] = [];
  private _count = 0;
  private _resyncing = false;
  private _error: Error | null = null;
  /** What came in while the session waited for a snapshot: it may not be in it */
  private _held: SequencerMessage[] = [];
  /** The last transactions applied */
  private _applied: SequencedTransaction[] = [];
  /** Head of a snapshot that was too old and is asked for again: the same again is all there is */
  private _tooOld: number | null = null;
  /** While what the server said is applied: what the grid's listeners change then is sent after it */
  private _applying = false;
  private _retryOf: number | null = null;
  private readonly _unsubscribe: () => void;
  private readonly _retriable: (reason: string) => boolean;
  private readonly _maxRetries: number;

  constructor(
    readonly grid: CollabGrid,
    private readonly _options: CollabSessionOptions
  ) {
    this._head = _options.head;
    this._lastStructural = _options.lastStructuralSeq;
    this._retriable = _options.isRetriable ?? ((reason) => DEFAULT_RETRIABLE.has(reason));
    this._maxRetries = _options.maxRetries ?? 5;
    this._unsubscribe = grid.onOperation((detail) => this._local(detail));
  }

  /** The last sequence number applied. */
  get head(): number {
    return this._head;
  }

  /** The sequence number of the last sequenced transaction applied. */
  get lastStructuralSeq(): number {
    return this._lastStructural;
  }

  /** Changes not yet accepted: the one in flight and those waiting. */
  get pending(): number {
    return this._waiting().length;
  }

  /** Waiting for a snapshot (`resync()`). */
  get resyncing(): boolean {
    return this._resyncing;
  }

  /**
   * Why the session stopped, or null. A stopped session applies nothing it
   * receives and sends nothing (changes made meanwhile wait, and proposals
   * are refused with `'gave-up'`), until `resync()` gives it a snapshot it
   * can read.
   */
  get error(): Error | null {
    return this._error;
  }

  /** Stop listening to the grid. */
  dispose(): void {
    this._unsubscribe();
  }

  /** A message from the server's stream. */
  receive(message: SequencerMessage): void {
    if (this._resyncing || this._error) {
      // One is asked for already
      if (message.type !== 'resync') this._held.push(message);
      if (this._held.length > REMEMBERED) this._held.shift();
      return;
    }
    this._apply(() => this._handle(message));
  }

  private _handle(message: SequencerMessage): void {
    switch (message.type) {
      case 'tx':
        return this._transaction(message);
      case 'reject':
        return this._reject(message);
      case 'resync':
        return this._needResync();
    }
  }

  /**
   * Load a snapshot the server gave after a gap, `resync` or an error: the
   * grid shows it (`loadWorkbook(…, { preserveView: true })`), and the changes
   * still waiting are made on it again and resent (the one in flight under its
   * `txId`, so that a server which has it doesn't take it twice); if
   * structural changes happened that the session never saw, waiting cell
   * changes cannot be moved over them and are dropped (announced). A proposal
   * waiting is dropped by the load, and what is being typed is kept unless
   * there were such changes. What came in since the snapshot was made is
   * applied after it. One older than what the grid shows gets what it lacks
   * from the transactions that came in; where they are not known any more it
   * is ignored, and asked for again when one is needed. A snapshot the grid
   * can't read changes nothing and stops the session.
   */
  resync(snapshot: SessionSnapshot): void {
    const needed = this._resyncing || this._error !== null;
    const newest = this._forward(snapshot);
    if (newest.head < this._head && !(needed && this._tooOld === newest.head)) {
      if (!needed) return;
      this._tooOld = newest.head;
      this._error = null;
      this._resyncing = true;
      this._options.onResyncNeeded?.();
      return;
    }
    this._tooOld = null;
    this._error = null;
    this._apply(() => {
      this._load(newest);
      while (this._held.length > 0 && !this._resyncing) this._handle(this._held.shift()!);
    });
  }

  /** Do to the grid what the server said, and then send what waits. An error stops the session. */
  private _apply(work: () => void): void {
    const outer = this._applying;
    this._applying = true;
    try {
      // What the grid is in the middle of was made before this came in
      this.grid.flush?.();
      work();
    } catch (error) {
      this._error = error instanceof Error ? error : new Error(String(error));
    } finally {
      this._applying = outer;
    }
    if (!this._error) this._pump();
    else this._refuseProposals();
    if (!this._error) return;
    if (this._options.onError) this._options.onError(this._error);
    else throw this._error;
  }

  /**
   * Nothing is sent while the session is stopped, and a snapshot drops what
   * was proposed: the grid makes none of it and says so, instead of letting
   * all that comes after wait.
   */
  private _refuseProposals(): void {
    const waiting = this._waiting().filter((e) => e.proposal);
    this._queue = this._queue.filter((e) => !e.proposal);
    // The one in flight is known until it is answered: a resync leaves it out
    for (const entry of waiting) this.grid.rejectTransaction(entry.gridIds[0], { reason: 'gave-up' });
  }

  /** A snapshot made before transactions that the grid has, with them, as far as they are remembered. */
  private _forward(snapshot: SessionSnapshot): SessionSnapshot {
    const since = this._applied.filter((tx) => tx.seq > snapshot.head);
    if (since.length === 0 || since[0].seq !== snapshot.head + 1) return snapshot;
    const workbook = applyOperations(
      snapshot.workbook,
      since.map((tx) => remote(`seq:${tx.seq}`, tx.ops, tx.sequenced))
    );
    return { workbook, head: this._head, lastStructuralSeq: this._lastStructural };
  }

  private _load(snapshot: SessionSnapshot): void {
    // Structural changes the session never saw, or that the snapshot is without: what waits cannot be moved over them
    const unseen = snapshot.lastStructuralSeq > this._head || this._lastStructural > snapshot.head;
    const preserveEdit = !unseen && !this._hasLocalStructure();
    const inFlight = this._inFlight;
    const queue = this._queue;
    this._inFlight = null;
    this._queue = [];
    try {
      this.grid.loadWorkbook(snapshot.workbook, { preserveView: true, preserveEdit });
    } catch (error) {
      this._inFlight = inFlight;
      this._queue = [...queue, ...this._queue];
      throw error;
    }
    // What a listener of the load changed: it is on the snapshot without what waits
    const made = this._queue;
    const waiting = this._waiting(inFlight, queue).filter((e) => !e.proposal);
    // A structural change applied here but not taken by the server is lost with the reload, and
    // what was made after it was made on it: those go too
    const firstSequenced = waiting.findIndex((e) => e.sequenced);
    let kept = firstSequenced < 0 ? waiting : waiting.slice(0, firstSequenced);
    let lost = firstSequenced < 0 ? [] : waiting.slice(firstSequenced + 1);
    if (unseen) {
      lost = [...kept, ...lost];
      kept = [];
    }
    const dropped = new Set<string>();
    for (const e of lost) {
      for (const op of e.ops) if (!isSequenced(op)) for (const [id] of operationFieldEntries(op)) dropped.add(entityKeyOf(id));
    }
    this._head = snapshot.head;
    this._lastStructural = snapshot.lastStructuralSeq;
    // Those before it are still what an older snapshot lacks
    if (this._applied[this._applied.length - 1]?.seq !== snapshot.head) this._applied = [];
    this._resyncing = false;
    if (dropped.size > 0) this.grid.announceCollaboration?.('dropped', dropped.size);
    if (kept.length === 0) return;
    this._invertOn(kept, snapshot.workbook);
    // They come first, and the listener's after them, as what it changes when they are made again
    const names = new Map(snapshot.workbook.sheets.map((s) => [s.id, s.name]));
    const ops = this._under(made, kept.flatMap((e) => e.ops), names);
    if (kept[0] === inFlight) this._inFlight = { ...kept.shift()!, resend: true };
    this._queue = [...kept, ...made];
    this._count++;
    if (ops.length > 0) this.grid.applyRemote(remote(`resync:${this._count}`, ops));
    this._reproposeWaiting();
  }

  /** Put changes under ones the grid has already: returns them moved over those, which lose the fields that they write. */
  private _under(made: readonly Entry[], ops: Operation[], names: Map<string, string>): Operation[] {
    let under = ops.filter((op): op is LwwOperation => !isSequenced(op));
    for (const e of made) {
      if (e.proposal) continue;
      const written = writtenFields(under);
      e.ops = e.ops.flatMap((op): Operation[] => {
        if (!isSequenced(op)) return compactOperations(operationFields(op).flatMap(([f, single]) => (written.has(f) ? [] : [single])));
        under = under.flatMap((mine) => this._move(mine, op, names));
        followNames(op, names);
        return [op];
      });
    }
    return under;
  }

  /** Waiting changes made again on a snapshot: refused, each puts back what is there, or what the one before it wrote. */
  private _invertOn(entries: readonly Entry[], workbook: Workbook): void {
    const sheets = new Map(workbook.sheets.map((s) => [s.id, sheetReader(s)]));
    const now = new Map<string, LwwOperation>();
    for (const entry of entries) {
      entry.names = new Map(workbook.sheets.map((s) => [s.id, s.name]));
      entry.inverse.clear();
      for (const [f, single] of writtenFields(entry.ops)) {
        const sheet = sheets.get(single.sheet);
        if (sheet) entry.inverse.set(f, now.get(f) ?? readBack(single, sheet));
        now.set(f, single);
      }
    }
  }

  private _needResync(): void {
    if (this._resyncing) return;
    this._resyncing = true;
    this._options.onResyncNeeded?.();
  }

  // ─── The grid's own changes ─────────────────────────

  private _local({ transaction, inverse }: OperationDetail): void {
    if (transaction.source === 'remote') return;
    const ops = transaction.ops.map((op) => jsonClone(op));
    const fields = new Map<string, LwwOperation>();
    for (const op of inverse ?? []) {
      if (isSequenced(op)) continue;
      for (const [f, fop] of operationFields(op)) if (!fields.has(f)) fields.set(f, fop);
    }
    const last = this._queue[this._queue.length - 1];
    if (!transaction.sequenced && transaction.applied && last && !last.sequenced && !last.proposal) {
      last.ops.push(...ops);
      last.gridIds.push(transaction.id);
      for (const [f, fop] of fields) if (!last.inverse.has(f)) last.inverse.set(f, fop);
    } else {
      this._queue.push({
        ops,
        gridIds: [transaction.id],
        sequenced: transaction.sequenced,
        proposal: !transaction.applied,
        names: this._names(),
        inverse: fields,
        retries: transaction.applied ? 0 : (this._retryOf ?? 0),
      });
    }
    if (this._error) this._refuseProposals();
    else this._pump();
  }

  private _pump(): void {
    while (!this._applying && !this._resyncing && !this._error) {
      const again = this._inFlight;
      if (again) {
        if (!again.resend || !again.sent) return;
        again.resend = false;
        this._options.submit(jsonClone(again.sent));
        continue;
      }
      const entry = this._queue.shift();
      if (!entry) return;
      if (entry.ops.length === 0) continue;
      entry.sent = {
        connectionId: this._options.connectionId,
        txId: `${this.grid.clientId}.s${++this._count}`,
        base: this._head,
        sequenced: entry.sequenced,
        ops: jsonClone(entry.ops),
      };
      entry.resend = false;
      this._inFlight = entry;
      this._options.submit(jsonClone(entry.sent));
    }
  }

  // ─── What the server says ───────────────────────────

  private _transaction(tx: SequencedTransaction): void {
    const own = this._inFlight?.sent?.txId === tx.txId ? this._inFlight : null;
    if (tx.seq <= this._head) {
      if (!own) return;
      // A resent change the server had already: the snapshot was made with it, and with what came after it
      this._inFlight = null;
      const ops = this._withdraw(own, true);
      if (ops.length > 0) this.grid.applyRemote(remote(`seq:${this._head}`, ops));
      return;
    }
    if (tx.seq !== this._head + 1) return this._needResync();
    if (own) {
      this._inFlight = null;
      if (own.proposal) {
        // What was changed since was changed on the workbook without it
        this._rebase(this._queue, own.ops, this._names());
        this.grid.confirmTransaction(own.gridIds[0]);
      }
    } else {
      // A structural change made here at once (a programmatic call) and not yet taken: what others
      // did came first, so the server will not take it as made. The workbook is reloaded instead.
      if (this._hasLocalStructure()) return this._needResync();
      const { ops } = parseOperations(remote(`seq:${tx.seq}`, tx.ops, tx.sequenced), UNLIMITED);
      const shown = this._rebase(this._waiting(), ops, this._names());
      if (shown.length > 0) {
        this.grid.applyRemote(remote(`seq:${tx.seq}`, shown), { author: this._options.authorName?.(tx.author) ?? tx.author });
      }
    }
    this._head = tx.seq;
    this._applied.push(tx);
    if (this._applied.length > REMEMBERED) this._applied.shift();
    if (tx.sequenced) this._lastStructural = tx.seq;
    if (!own) this._reproposeWaiting();
    // A structural change made here at once after the proposal was made without it: reload
    else if (own.proposal && this._hasLocalStructure()) this._needResync();
  }

  /**
   * A proposal not sent yet was made on the workbook as it was before: the
   * grid makes it again on the workbook as it is now (its operations must be
   * made on the head it is sent at).
   */
  private _reproposeWaiting(): void {
    const waiting = this._queue.filter((e) => e.proposal);
    this._queue = this._queue.filter((e) => !e.proposal);
    for (const entry of waiting) this._repropose(entry, entry.retries);
  }

  private _repropose(entry: Entry, retries: number): void {
    this._retryOf = retries;
    try {
      this.grid.rejectTransaction(entry.gridIds[0], { reason: 'stale' });
    } finally {
      this._retryOf = null;
    }
  }

  private _reject(message: { txId: string; reason: string }): void {
    const entry = this._inFlight;
    if (!entry || entry.sent?.txId !== message.txId) return;
    const retriable = this._retriable(message.reason);
    const again = retriable && entry.retries < this._maxRetries;
    const reason = retriable ? 'gave-up' : 'denied';
    if (entry.sequenced && !entry.proposal) {
      // Applied at once (a programmatic call): it cannot be moved, so the workbook is reloaded
      this._needResync();
      return;
    }
    this._inFlight = null;
    if (entry.proposal) {
      if (again) this._repropose(entry, entry.retries + 1);
      else this.grid.rejectTransaction(entry.gridIds[0], { reason });
    } else if (again) {
      entry.retries++;
      this._queue.unshift(entry);
    } else {
      this.grid.rejectTransaction(entry.gridIds, { reason, restore: this._withdraw(entry) });
      this._reproposeWaiting();
    }
  }

  // ─── Between the server and the grid ────────────────

  /** The changes made here that the server hasn't taken, in the order they were made. */
  private _waiting(inFlight = this._inFlight, queue = this._queue): Entry[] {
    return inFlight ? [inFlight, ...queue] : queue;
  }

  /** Whether a structural change applied here at once (not a proposal) waits for the server. */
  private _hasLocalStructure(): boolean {
    return this._waiting().some((e) => e.sequenced && !e.proposal);
  }

  /**
   * Put operations of `head` under changes made here before they came in:
   * those move over them, and go back to them. Returns what of the operations
   * the grid shows.
   */
  private _rebase(entries: readonly Entry[], ops: readonly Operation[], names: Map<string, string>): Operation[] {
    const waiting = entries.filter((e) => !e.proposal && !e.sequenced);
    if (waiting.length === 0) return [...ops];
    let writes = firstWrites(waiting);
    /** What of a write no waiting change writes over */
    const under = (op: LwwOperation): LwwOperation[] => {
      const shown: LwwOperation[] = [];
      for (const [f, single] of operationFields(op)) {
        const over = writes.get(f);
        if (over) over.inverse.set(f, single);
        else shown.push(single);
      }
      return compactOperations(shown);
    };
    const out: Operation[] = [];
    for (const op of ops) {
      if (!isSequenced(op)) {
        out.push(...under(op));
        continue;
      }
      for (const e of waiting) {
        e.ops = e.ops.flatMap((mine) => (isSequenced(mine) ? [] : this._move(mine, op, names)));
        e.inverse = this._moveFields(e.inverse, op, names);
        followNames(op, e.names);
      }
      followNames(op, names);
      writes = firstWrites(waiting);
      out.push(op);
      // A column rename writes its header cell: one written here meanwhile wins, and is put back over it
      const header = headerWrite(op);
      if (header && under(header).length === 0) {
        const [f] = operationFields(header)[0];
        const mine = waiting.flatMap((e) => writtenFields(e.ops).get(f) ?? []).pop();
        if (mine) out.push(mine);
      }
    }
    return out;
  }

  /**
   * Take a waiting change out: what the grid has to write so that its fields
   * are as if it had not been made (with `changed`, only those that differ).
   * A field that a later change writes stays, and is then what that one goes
   * back to.
   */
  private _withdraw(entry: Entry, changed = false): LwwOperation[] {
    let back = new Map<string, LwwOperation>();
    for (const [f, mine] of writtenFields(entry.ops)) {
      const value = entry.inverse.get(f);
      if (value && !(changed && jsonEqual(value, mine))) back.set(f, value);
    }
    const names = new Map(entry.names);
    for (const later of this._queue) {
      if (later.proposal) continue;
      for (const op of later.sequenced ? later.ops : []) {
        if (isSequenced(op)) {
          back = this._moveFields(back, op, names);
          followNames(op, names);
        }
        for (const f of writtenFields([op]).keys()) back.delete(f);
      }
      if (later.sequenced) continue;
      for (const f of writtenFields(later.ops).keys()) {
        const value = back.get(f);
        if (value) later.inverse.set(f, value);
        back.delete(f);
      }
    }
    return compactOperations(back.values());
  }

  /** An operation made before `over`, to be applied after it: as none when nothing of it is left. */
  private _move(op: LwwOperation, over: Operation, names: Map<string, string>): LwwOperation[] {
    const moved = transformOperation(op, over, { sheetName: (id) => names.get(id), functions: this._options.functions });
    return moved ? [moved] : [];
  }

  private _moveFields(fields: Map<string, LwwOperation>, over: Operation, names: Map<string, string>): Map<string, LwwOperation> {
    return new Map([...fields.values()].flatMap((op) => this._move(op, over, names)).flatMap((op) => operationFields(op)));
  }

  /** Sheet names by id, as the grid has them now. */
  private _names(): Map<string, string> {
    return new Map(this.grid.sheets.map((name) => [this.grid.getSheetId(name), name]));
  }
}

/** Operations as the grid and `applyOperations()` take what others did. */
function remote(id: string, ops: Operation[], sequenced = ops.some(isSequenced)): Transaction {
  return { id, ops, sequenced, source: 'remote', applied: true };
}

/** The first of the waiting changes that writes each field: the one that goes back to what the server has. */
function firstWrites(entries: readonly Entry[]): Map<string, Entry> {
  const out = new Map<string, Entry>();
  for (const e of entries) for (const f of writtenFields(e.ops).keys()) if (!out.has(f)) out.set(f, e);
  return out;
}

/** Sheet names after a sequenced operation, for the next one's context. */
function followNames(op: Operation, names: Map<string, string>): void {
  if (op.type === 'addSheet') names.set(op.sheet, op.name);
  else if (op.type === 'renameSheet' && names.has(op.sheet)) names.set(op.sheet, op.name);
  else if (op.type === 'removeSheet') names.delete(op.sheet);
}
