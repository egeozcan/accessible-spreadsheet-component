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
 * The session keeps the grid's changes waiting while one is in flight
 * (consecutive cell changes are sent together), holds back co-editors' writes
 * to fields a waiting change also writes (they would be overwritten by it, and
 * are what a refused change gives way to), moves waiting changes, their
 * inverses and the held-back writes over each structural change received, and
 * resends a refused change moved over what came in, a few times at most.
 *
 * Transport-agnostic and DOM-free: it drives a grid through `CollabGrid`
 * (which `<y11n-spreadsheet>` implements) and hands submissions to `submit`.
 */
import type { Workbook } from '../engine/workbook.js';
import type { OperationDetail, RejectTransactionOptions } from '../types.js';
import { jsonClone } from '../utils/json.js';
import { type CellWrite, type LwwOperation, type Operation, type Transaction, isSequenced, transformOperation } from './operations.js';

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
  loadWorkbook(workbook: Workbook, options?: { preserveView?: boolean }): void;
  announceCollaboration?(notice: 'dropped', count: number): void;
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
  /** Field -> the single-field operation that puts back what the entry overwrote (earliest wins) */
  inverse: Map<string, LwwOperation>;
  retries: number;
  txId?: string;
  /** Resent after a resync: keeps its txId */
  resend?: boolean;
  /**
   * Sent before a resync and not known to be taken: not made on the snapshot
   * (the server may hold it already). Made here once it is taken anew.
   */
  unapplied?: boolean;
}

const DEFAULT_RETRIABLE = new Set(['STALE_BASE', 'STALE_STRUCTURE']);

type FieldId =
  | { kind: 'cell'; sheet: string; key: string; part: 'v' | 'f' }
  | { kind: 'width'; sheet: string; col: number }
  | { kind: 'frozen'; sheet: string }
  | { kind: 'cf'; sheet: string }
  | { kind: 'meta'; sheet: string };

function encodeFieldId(id: FieldId): string {
  switch (id.kind) {
    case 'cell':
      return `c|${id.sheet}|${id.key}|${id.part}`;
    case 'width':
      return `w|${id.sheet}|${id.col}`;
    case 'frozen':
      return `z|${id.sheet}`;
    case 'cf':
      return `r|${id.sheet}`;
    case 'meta':
      return `m|${id.sheet}`;
  }
}

function entityKeyOf(id: FieldId): string {
  switch (id.kind) {
    case 'cell':
      return `c|${id.sheet}|${id.key}`;
    case 'width':
      return `w|${id.sheet}|${id.col}`;
    case 'frozen':
      return `z|${id.sheet}`;
    case 'cf':
      return `r|${id.sheet}`;
    case 'meta':
      return `m|${id.sheet}`;
  }
}

function operationFieldEntries(op: LwwOperation): Array<[FieldId, LwwOperation]> {
  switch (op.type) {
    case 'setCells': {
      const out: Array<[FieldId, LwwOperation]> = [];
      for (const w of op.cells) {
        if (w.value !== undefined)
          out.push([{ kind: 'cell', sheet: op.sheet, key: w.key, part: 'v' }, { type: 'setCells', sheet: op.sheet, cells: [{ key: w.key, value: w.value }] }]);
        if (w.format !== undefined)
          out.push([{ kind: 'cell', sheet: op.sheet, key: w.key, part: 'f' }, { type: 'setCells', sheet: op.sheet, cells: [{ key: w.key, format: w.format }] }]);
      }
      return out;
    }
    case 'setColumnWidths':
      return op.columns.map((c) => [{ kind: 'width', sheet: op.sheet, col: c.col }, { type: 'setColumnWidths', sheet: op.sheet, columns: [{ ...c }] }]);
    case 'setFrozen':
      return [[{ kind: 'frozen', sheet: op.sheet }, op]];
    case 'setConditionalFormats':
      return [[{ kind: 'cf', sheet: op.sheet }, op]];
    case 'setSheetMeta':
      return [[{ kind: 'meta', sheet: op.sheet }, op]];
  }
}

/** The fields an LWW operation writes, each as an operation writing only it. */
export function operationFields(op: LwwOperation): Array<[string, LwwOperation]> {
  return operationFieldEntries(op).map(([id, single]) => [encodeFieldId(id), single]);
}

/** Single-field operations as few operations: one `setCells` / `setColumnWidths` per sheet. */
function compact(ops: Iterable<LwwOperation>): Operation[] {
  const cells = new Map<string, Map<string, CellWrite>>();
  const widths = new Map<string, Map<number, number | null>>();
  const rest: Operation[] = [];
  for (const op of ops) {
    if (op.type === 'setCells') {
      const sheet = cells.get(op.sheet) ?? new Map<string, CellWrite>();
      cells.set(op.sheet, sheet);
      for (const w of op.cells) sheet.set(w.key, { ...sheet.get(w.key), ...w });
    } else if (op.type === 'setColumnWidths') {
      const sheet = widths.get(op.sheet) ?? new Map<number, number | null>();
      widths.set(op.sheet, sheet);
      for (const c of op.columns) sheet.set(c.col, c.width);
    } else {
      rest.push(op);
    }
  }
  const out: Operation[] = [];
  for (const [sheet, writes] of cells) out.push({ type: 'setCells', sheet, cells: [...writes.values()] });
  for (const [sheet, cols] of widths) out.push({ type: 'setColumnWidths', sheet, columns: [...cols].map(([col, width]) => ({ col, width })) });
  return [...out, ...rest];
}

/** One co-editing session of one grid. */
export class CollabSession {
  private _head: number;
  private _lastStructural: number;
  private _inFlight: Entry | null = null;
  private _queue: Entry[] = [];
  /** Co-editors' writes held back because a waiting change writes the same field */
  private _shadows = new Map<string, LwwOperation>();
  private _count = 0;
  private _resyncing = false;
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
    return this._queue.length + (this._inFlight ? 1 : 0);
  }

  /** Waiting for a snapshot (`resync()`). */
  get resyncing(): boolean {
    return this._resyncing;
  }

  /** Stop listening to the grid. */
  dispose(): void {
    this._unsubscribe();
  }

  /** A message from the server's stream. */
  receive(message: SequencerMessage): void {
    if (this._resyncing) return;
    switch (message.type) {
      case 'tx':
        this._transaction(message);
        return;
      case 'reject':
        this._reject(message);
        return;
      case 'resync':
        this._needResync();
        return;
    }
  }

  /**
   * Load a snapshot the server gave after a gap or `resync`: the grid shows it
   * (`loadWorkbook(…, { preserveView: true })`), and the changes still waiting
   * are made on it again and resent; if structural changes happened that the
   * session never saw, waiting cell changes cannot be moved over them and are
   * dropped (announced). A proposal waiting is dropped by the load.
   */
  resync(snapshot: SessionSnapshot): void {
    const waiting = [...(this._inFlight ? [{ ...this._inFlight, resend: true, unapplied: true }] : []), ...this._queue].filter((e) => !e.proposal);
    this._inFlight = null;
    this._queue = [];
    this._shadows.clear();
    // A structural change applied here but not taken by the server is lost with the reload, and
    // what was made after it was made on it: those go too
    const firstSequenced = waiting.findIndex((e) => e.sequenced);
    let kept = firstSequenced < 0 ? waiting : waiting.slice(0, firstSequenced);
    let lost = firstSequenced < 0 ? [] : waiting.slice(firstSequenced + 1);
    // Structural changes the session never saw: what waits cannot be moved over them
    if (snapshot.lastStructuralSeq > this._head) {
      lost = [...kept, ...lost];
      kept = [];
    }
    const dropped = new Set<string>();
    for (const e of lost) {
      for (const op of e.ops) if (!isSequenced(op)) for (const [id] of operationFieldEntries(op as LwwOperation)) dropped.add(entityKeyOf(id));
    }
    this._head = snapshot.head;
    this._lastStructural = snapshot.lastStructuralSeq;
    this._resyncing = false;
    this.grid.loadWorkbook(snapshot.workbook, { preserveView: true });
    if (dropped.size > 0) this.grid.announceCollaboration?.('dropped', dropped.size);
    const ops = kept.filter((e) => !e.unapplied).flatMap((e) => e.ops);
    if (ops.length > 0) {
      this._count++;
      this.grid.applyRemote({ id: `resync:${this._count}`, ops, sequenced: false, source: 'remote', applied: true });
    }
    this._queue = kept;
    this._pump();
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
      for (const [f, fop] of operationFields(op as LwwOperation)) if (!fields.has(f)) fields.set(f, fop);
    }
    const last = this._queue[this._queue.length - 1];
    if (!transaction.sequenced && transaction.applied && last && !last.sequenced && !last.proposal) {
      last.ops.push(...ops);
      last.gridIds.push(transaction.id);
      for (const [f, fop] of fields) if (!last.inverse.has(f)) last.inverse.set(f, fop);
    } else {
      const retries = !transaction.applied && this._retryOf !== null ? this._retryOf : 0;
      this._queue.push({
        ops,
        gridIds: [transaction.id],
        sequenced: transaction.sequenced,
        proposal: !transaction.applied,
        inverse: fields,
        retries,
      });
    }
    this._pump();
  }

  private _pump(): void {
    while (!this._inFlight && !this._resyncing && this._queue.length > 0) {
      const entry = this._queue.shift()!;
      if (entry.ops.length === 0) continue;
      if (!entry.resend || !entry.txId) entry.txId = `${this.grid.clientId}.s${++this._count}`;
      entry.resend = false;
      this._inFlight = entry;
      this._options.submit({
        connectionId: this._options.connectionId,
        txId: entry.txId,
        base: this._head,
        sequenced: entry.sequenced,
        ops: entry.ops.map((op) => jsonClone(op)),
      });
    }
  }

  // ─── What the server says ───────────────────────────

  private _transaction(tx: SequencedTransaction): void {
    if (tx.seq <= this._head) {
      // A resent change the server had taken already: the snapshot holds it
      if (this._inFlight && tx.txId === this._inFlight.txId) {
        const entry = this._inFlight;
        this._inFlight = null;
        // What co-editors wrote after it, held back for it, now stands
        const waiting = this._waitingFields();
        const release: LwwOperation[] = [];
        for (const op of entry.ops) {
          if (isSequenced(op)) continue;
          for (const [f] of operationFields(op as LwwOperation)) {
            const shadow = this._shadows.get(f);
            if (!shadow || waiting.has(f)) continue;
            this._shadows.delete(f);
            release.push(shadow);
          }
        }
        if (release.length > 0) {
          this.grid.applyRemote({ id: `seq:${this._head}`, ops: compact(release), sequenced: false, source: 'remote', applied: true });
        }
        this._pump();
      }
      return;
    }
    if (tx.seq !== this._head + 1) {
      this._needResync();
      return;
    }
    const own = this._inFlight && tx.txId === this._inFlight.txId ? this._inFlight : null;
    if (own) {
      this._inFlight = null;
      this._head = tx.seq;
      if (own.unapplied) {
        // Taken only now: made here now, over what came in before it, but under the changes made after it
        const later = this._waitingFields();
        const ops = compact(
          own.ops.flatMap((op) => (isSequenced(op) ? [] : operationFields(op as LwwOperation).filter(([f]) => !later.has(f)).map(([, fop]) => fop)))
        );
        if (ops.length > 0) this.grid.applyRemote({ id: `seq:${tx.seq}`, ops, sequenced: false, source: 'remote', applied: true });
      }
      if (tx.sequenced) this._lastStructural = tx.seq;
      // What the entry wrote now stands after what was held back
      for (const op of own.ops) if (!isSequenced(op)) for (const [f] of operationFields(op as LwwOperation)) this._shadows.delete(f);
      if (own.proposal) {
        // Changes made since were made on the workbook before it: they move over it
        const names = this._names();
        for (const op of own.ops) {
          if (!isSequenced(op)) continue;
          this._transformWaiting(op, names);
          this._followNames(op, names);
        }
        this.grid.confirmTransaction(own.gridIds[0]);
        // A structural change made here at once after it was made without it: reload
        if (this._hasLocalStructure()) {
          this._needResync();
          return;
        }
      }
      this._pump();
      return;
    }

    // A structural change made here at once (a programmatic call) and not yet taken: what others
    // did came first, so the server will not take it as made. The workbook is reloaded instead.
    if (this._hasLocalStructure()) {
      this._needResync();
      return;
    }
    const names = this._names();
    const apply: Operation[] = [];
    for (const op of tx.ops) {
      if (isSequenced(op)) {
        this._transformWaiting(op, names);
        this._followNames(op, names);
        apply.push(op);
        continue;
      }
      const kept = this._holdBack(op as LwwOperation);
      if (kept) apply.push(kept);
    }
    this._head = tx.seq;
    if (tx.sequenced) this._lastStructural = tx.seq;
    if (apply.length > 0) {
      const author = this._options.authorName?.(tx.author) ?? tx.author;
      this.grid.applyRemote(
        { id: `seq:${tx.seq}`, ops: apply, sequenced: apply.some(isSequenced), source: 'remote', applied: true },
        { author }
      );
    }
    this._reproposeWaiting();
    this._pump();
  }

  /**
   * A proposal not sent yet was made on the workbook before the transaction
   * just applied: the grid makes it again on the workbook as it is now (its
   * operations must be made on the head it is sent at).
   */
  private _reproposeWaiting(): void {
    const waiting = this._queue.filter((e) => e.proposal);
    if (waiting.length === 0) return;
    this._queue = this._queue.filter((e) => !e.proposal);
    for (const entry of waiting) {
      this._retryOf = entry.retries;
      try {
        this.grid.rejectTransaction(entry.gridIds[0], { reason: 'stale' });
      } finally {
        this._retryOf = null;
      }
    }
  }

  private _reject(message: { txId: string; reason: string }): void {
    const entry = this._inFlight;
    if (!entry || entry.txId !== message.txId) return;
    this._inFlight = null;
    const retriable = this._retriable(message.reason);
    const again = retriable && entry.retries < this._maxRetries;
    if (entry.proposal) {
      if (again) {
        this._retryOf = entry.retries + 1;
        try {
          this.grid.rejectTransaction(entry.gridIds[0], { reason: 'stale' });
        } finally {
          this._retryOf = null;
        }
      } else {
        this.grid.rejectTransaction(entry.gridIds[0], { reason: retriable ? 'gave-up' : 'denied' });
      }
    } else if (entry.sequenced) {
      // Applied at once (a programmatic call): it cannot be moved, so the workbook is reloaded
      this._needResync();
      return;
    } else if (again) {
      entry.retries++;
      this._queue.unshift(entry);
    } else {
      this._rollBack(entry, retriable ? 'gave-up' : 'denied');
    }
    this._pump();
  }

  /** Put back what a refused cell change overwrote: what co-editors wrote meanwhile, else its inverse. */
  private _rollBack(entry: Entry, reason: 'denied' | 'gave-up'): void {
    const restore = new Map<string, LwwOperation>();
    const written = new Set<string>();
    for (const op of entry.ops) if (!isSequenced(op)) for (const [f] of operationFields(op as LwwOperation)) written.add(f);
    for (const f of written) {
      const value = this._shadows.get(f) ?? (entry.unapplied ? undefined : entry.inverse.get(f));
      if (!value) continue;
      // A later waiting change writes it too: it stays, and its own inverse is what this one restores
      const later = this._queue.find((e) => !e.proposal && e.ops.some((op) => !isSequenced(op) && operationFields(op as LwwOperation).some(([g]) => g === f)));
      if (later) {
        if (later.inverse.has(f)) later.inverse.set(f, value);
        continue;
      }
      this._shadows.delete(f);
      restore.set(f, value);
    }
    // Structural changes made here after it (applied at once, not yet taken) moved what it restores
    let ops: LwwOperation[] = [...restore.values()];
    const names = this._names();
    for (const later of this._queue) {
      if (!later.sequenced || later.proposal) continue;
      for (const over of later.ops) {
        if (!isSequenced(over)) continue;
        const context = { sheetName: (id: string) => names.get(id), functions: this._options.functions };
        ops = ops.flatMap((op) => {
          const moved = transformOperation(op, over, context);
          return moved ? [moved] : [];
        });
      }
    }
    this.grid.rejectTransaction(entry.gridIds, { reason, restore: compact(ops) });
  }

  /** Whether a structural change applied here at once (not a proposal) waits for the server. */
  private _hasLocalStructure(): boolean {
    return [...(this._inFlight ? [this._inFlight] : []), ...this._queue].some((e) => e.sequenced && !e.proposal);
  }

  /** A co-editor's LWW operation without the fields a waiting change writes (those are held back). */
  private _holdBack(op: LwwOperation): Operation | null {
    const waiting = this._waitingFields();
    if (waiting.size === 0) return op;
    const kept: LwwOperation[] = [];
    let held = false;
    for (const [f, fop] of operationFields(op)) {
      if (waiting.has(f)) {
        this._shadows.set(f, fop);
        held = true;
      } else {
        kept.push(fop);
      }
    }
    if (!held) return op;
    const ops = compact(kept);
    return ops.length > 0 ? ops[0] : null;
  }

  /** The fields the waiting cell changes write. */
  private _waitingFields(): Set<string> {
    const out = new Set<string>();
    for (const e of [...(this._inFlight ? [this._inFlight] : []), ...this._queue]) {
      if (e.proposal || e.sequenced) continue;
      for (const op of e.ops) for (const [f] of operationFields(op as LwwOperation)) out.add(f);
    }
    return out;
  }

  /** Move the waiting cell changes, their inverses and what is held back over a structural operation. */
  private _transformWaiting(over: Operation, names: Map<string, string>): void {
    const context = { sheetName: (id: string) => names.get(id), functions: this._options.functions };
    const move = (op: LwwOperation) => transformOperation(op, over, context);
    const moveFields = (fields: Map<string, LwwOperation>) => {
      const out = new Map<string, LwwOperation>();
      for (const fop of fields.values()) {
        const moved = move(fop);
        if (!moved) continue;
        for (const [f, single] of operationFields(moved)) out.set(f, single);
      }
      return out;
    };
    for (const e of [...(this._inFlight ? [this._inFlight] : []), ...this._queue]) {
      if (e.proposal || e.sequenced) continue;
      e.ops = e.ops.flatMap((op) => {
        const moved = move(op as LwwOperation);
        return moved ? [moved] : [];
      });
      e.inverse = moveFields(e.inverse);
    }
    this._shadows = moveFields(this._shadows);
  }

  /** Sheet names by id, as the grid has them now. */
  private _names(): Map<string, string> {
    return new Map(this.grid.sheets.map((name) => [this.grid.getSheetId(name), name]));
  }

  /** Sheet names after a sequenced operation, for the next one's context. */
  private _followNames(op: Operation, names: Map<string, string>): void {
    if (op.type === 'addSheet') names.set(op.sheet, op.name);
    else if (op.type === 'renameSheet' && names.has(op.sheet)) names.set(op.sheet, op.name);
    else if (op.type === 'removeSheet') names.delete(op.sheet);
  }
}
