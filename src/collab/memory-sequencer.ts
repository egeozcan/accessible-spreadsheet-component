/**
 * `createMemorySequencer`: the server side of co-editing, in memory, for
 * tests, demos and hosts that relay between grids on one page. It applies
 * the rules a real server applies (ERP ADR-0089):
 *
 * - a submission is refused with `INVALID_BASE` when `base > head`, with
 *   `STALE_STRUCTURE` when `base < lastStructuralSeq` (its coordinates are
 *   stale), with `STALE_BASE` when it is sequenced and `base < head`, or with
 *   whatever `authorize` (or `rejectNext()`) says; otherwise it gets
 *   `seq = head + 1` and goes into the log;
 * - every accepted transaction is sent to every connection (its submitter
 *   included: that is the confirmation), a refusal only to the submitter, each
 *   connection's messages in order;
 * - a submission whose `txId` was already taken (resent after a resync) is
 *   answered with that transaction again, to its submitter only.
 *
 * Delivery and processing can be held (`manual`) so a test decides when
 * submissions reach the server and when messages reach each client.
 * DOM-free.
 */
import type { Workbook } from '../engine/workbook.js';
import { applyOperations } from './apply.js';
import { type Operation, type Transaction, parseOperations } from './operations.js';
import type { SequencedTransaction, SequencerMessage, Submission } from './session.js';

export interface MemorySequencerOptions {
  /** Hold submissions until `process()` (default: processed as they arrive) */
  manual?: boolean;
  /** A reason to refuse a submission (not allowed), or null to let the rules decide */
  authorize?(submission: Submission, connection: MemoryConnection): string | null;
}

export interface MemoryConnectOptions {
  /** Who submits through it (`SequencedTransaction.author`) */
  author: string;
  /** Called with each message, when it is delivered */
  onMessage(message: SequencerMessage): void;
  /** Hold messages until `deliver()` (default: delivered in a microtask) */
  manual?: boolean;
}

export interface MemoryConnection {
  readonly connectionId: string;
  readonly author: string;
  /** Send a submission to the sequencer */
  submit(submission: Submission): void;
  /** Deliver up to `count` waiting messages (default: all); returns how many were */
  deliver(count?: number): number;
  /** Messages waiting to be delivered */
  readonly waiting: number;
  close(): void;
}

export interface MemorySequencer {
  readonly head: number;
  readonly lastStructuralSeq: number;
  /** The accepted transactions, in order */
  readonly log: readonly SequencedTransaction[];
  connect(options: MemoryConnectOptions): MemoryConnection;
  /** Process up to `count` held submissions (default: all), in arrival order; returns how many were */
  process(count?: number): number;
  /** Submissions held (`manual`) */
  readonly queued: number;
  /** Refuse the next submission (from one connection, or any) with `reason` (default `DENIED`) */
  rejectNext(reason?: string, connectionId?: string): void;
  /** The workbook at the head: the initial one with the log applied */
  workbook(): Workbook;
  /** What a client resyncs from */
  snapshot(): { workbook: Workbook; head: number; lastStructuralSeq: number };
  /** Ask a connection to resync (as after a gap the server cannot fill) */
  requestResync(connectionId: string): void;
}

/** A sequencer over `initial` (the workbook at head 0). */
export function createMemorySequencer(initial: Workbook, options: MemorySequencerOptions = {}): MemorySequencer {
  const log: SequencedTransaction[] = [];
  let head = 0;
  let lastStructural = 0;
  let nextConnection = 0;
  const connections = new Map<string, Connection>();
  const inbox: Array<{ submission: Submission; connection: Connection }> = [];
  const forced: Array<{ reason: string; connectionId?: string }> = [];
  let cache: { head: number; workbook: Workbook } = { head: 0, workbook: initial };

  class Connection implements MemoryConnection {
    readonly connectionId = `mem${++nextConnection}`;
    readonly outbox: SequencerMessage[] = [];
    closed = false;
    private scheduled = false;
    constructor(private readonly opts: MemoryConnectOptions) {}
    get author(): string {
      return this.opts.author;
    }
    get waiting(): number {
      return this.outbox.length;
    }
    submit(submission: Submission): void {
      if (this.closed) return;
      inbox.push({ submission: JSON.parse(JSON.stringify(submission)) as Submission, connection: this });
      if (!options.manual) sequencer.process();
    }
    send(message: SequencerMessage): void {
      if (this.closed) return;
      this.outbox.push(JSON.parse(JSON.stringify(message)) as SequencerMessage);
      if (this.opts.manual || this.scheduled) return;
      this.scheduled = true;
      void Promise.resolve().then(() => {
        this.scheduled = false;
        this.deliver();
      });
    }
    deliver(count = Infinity): number {
      let n = 0;
      while (n < count && this.outbox.length > 0 && !this.closed) {
        const message = this.outbox.shift()!;
        n++;
        this.opts.onMessage(message);
      }
      return n;
    }
    close(): void {
      this.closed = true;
      connections.delete(this.connectionId);
    }
  }

  function handle(submission: Submission, connection: Connection): void {
    const refuse = (reason: string) =>
      connection.send({ type: 'reject', txId: submission.txId, reason, head, lastStructuralSeq: lastStructural });
    // A resend of one already taken (after a resync): its outcome again, not a second copy
    const taken = log.find((t) => t.txId === submission.txId);
    if (taken) {
      connection.send({ type: 'tx', ...taken });
      return;
    }
    let ops: Operation[];
    try {
      const tx = parseOperations({ id: 'submitted:0', ops: submission.ops, sequenced: submission.sequenced, source: 'user', applied: true });
      ops = tx.ops;
      if (tx.sequenced !== submission.sequenced) return refuse('INVALID_SEQUENCED');
    } catch {
      return refuse('INVALID_OPERATIONS');
    }
    const forcedAt = forced.findIndex((f) => f.connectionId === undefined || f.connectionId === connection.connectionId);
    if (forcedAt >= 0) return refuse(forced.splice(forcedAt, 1)[0].reason);
    if (submission.base > head) return refuse('INVALID_BASE');
    if (submission.base < lastStructural) return refuse('STALE_STRUCTURE');
    if (submission.sequenced && submission.base < head) return refuse('STALE_BASE');
    const denied = options.authorize?.(submission, connection);
    if (denied) return refuse(denied);
    const seq = ++head;
    if (submission.sequenced) lastStructural = seq;
    const entry: SequencedTransaction = {
      seq,
      base: submission.base,
      txId: submission.txId,
      sequenced: submission.sequenced,
      ops,
      author: connection.author,
    };
    log.push(entry);
    for (const c of connections.values()) c.send({ type: 'tx', ...entry });
  }

  const sequencer: MemorySequencer = {
    get head() {
      return head;
    },
    get lastStructuralSeq() {
      return lastStructural;
    },
    get log() {
      return log;
    },
    get queued() {
      return inbox.length;
    },
    connect(opts) {
      const connection = new Connection(opts);
      connections.set(connection.connectionId, connection);
      return connection;
    },
    process(count = Infinity) {
      let n = 0;
      while (n < count && inbox.length > 0) {
        const { submission, connection } = inbox.shift()!;
        n++;
        if (!connection.closed) handle(submission, connection);
      }
      return n;
    },
    rejectNext(reason = 'DENIED', connectionId) {
      forced.push({ reason, connectionId });
    },
    workbook() {
      if (cache.head !== head) {
        const txs: Transaction[] = log
          .slice(cache.head)
          .map((t) => ({ id: `seq:${t.seq}`, ops: t.ops, sequenced: t.sequenced, source: 'remote', applied: true }));
        cache = { head, workbook: applyOperations(cache.workbook, txs) };
      }
      return cache.workbook;
    },
    snapshot() {
      return { workbook: sequencer.workbook(), head, lastStructuralSeq: lastStructural };
    },
    requestResync(connectionId) {
      connections.get(connectionId)?.send({ type: 'resync' });
    },
  };
  return sequencer;
}
