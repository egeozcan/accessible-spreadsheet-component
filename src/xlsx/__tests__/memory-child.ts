/**
 * The program `memory.test.ts` runs for each file, with little memory:
 * reads it, writes what it read, and does both again with an abort in the
 * middle. Says what became of each, or runs out of memory, which can't be
 * caught and takes the program along.
 */
import { type ReadXlsxOptions, type WriteXlsxOptions, XlsxError, readXlsx, writeXlsx } from '../../xlsx.js';
import type { Workbook } from '../../engine/workbook.js';

export interface Task {
  file: string;
  options: ReadXlsxOptions;
  /** Write what was read, too */
  write?: boolean;
  /** When to abort, as shares of the time it took; for reading, and for writing */
  aborts?: number[];
}

export interface Outcome {
  /** The code of the error, with what it is about */
  code?: string;
  detail?: string;
  limit?: string;
  /** The codes of the report */
  report?: string[];
  /** Milliseconds, and the most that others had to wait for a turn */
  took: number;
  waited: number;
  /** That while computing, which is one step */
  computing?: number;
  /** Milliseconds until each abort was heard; -1 where it was over before */
  heard: number[];
  /** What came of an abort instead of its reason */
  wrong?: string;
  bytes?: number;
}
export interface Answer {
  read: Outcome;
  write?: Outcome;
}

interface Process {
  argv: string[];
  getBuiltinModule(name: 'node:fs'): { readFileSync(path: string): Uint8Array; writeSync(fd: number, text: string): void };
}
const { process } = globalThis as unknown as { process: Process };

type Options = Pick<ReadXlsxOptions & WriteXlsxOptions, 'signal' | 'onProgress'>;
type Result = { report: ReadonlyArray<{ code: string }>; bytes?: Uint8Array; workbook?: Workbook };

/** Between which progress each computes: before writing, and at the end of reading, for filters */
const COMPUTES = { read: [0.94, 1], write: [0.05, 0.3] } as const;
type Kind = keyof typeof COMPUTES;

/** How long others have to wait while something runs. */
async function watched<T>(kind: Kind, work: (onProgress: (done: number) => void) => Promise<T>): Promise<{ result: T; took: number; waited: number; computing: number }> {
  const start = performance.now();
  const [from, to] = COMPUTES[kind];
  let last = start;
  let done = 0;
  let waited = 0;
  let computing = 0;
  const turn = () => {
    const now = performance.now();
    if (done >= from && done < to) computing = Math.max(computing, now - last);
    else waited = Math.max(waited, now - last);
    last = now;
  };
  const timer = setInterval(turn, 5);
  const result = await work((now) => {
    turn();
    done = now;
  });
  turn();
  clearInterval(timer);
  return { result, took: Math.round(performance.now() - start), waited: Math.round(waited), computing: Math.round(computing) };
}

async function run(kind: Kind, work: (options: Options) => Promise<Result>, aborts: readonly number[]): Promise<{ outcome: Outcome; result?: Result }> {
  let result: Result | undefined;
  const { result: said, ...times } = await watched(kind, (onProgress) =>
    work({ onProgress }).then(
      (r) => {
        result = r;
        return { report: r.report.map((e) => e.code), bytes: r.bytes?.length };
      },
      (error: unknown) => (error instanceof XlsxError ? { code: error.code, detail: error.detail, limit: error.limit?.name } : { code: `unexpected: ${String(error)}` })
    )
  );
  const outcome: Outcome = { ...said, ...times, heard: [] };
  for (const share of aborts) {
    const stop = new AbortController();
    const reason = new Error('Stop');
    let at = -1;
    const timer = setTimeout(() => {
      at = performance.now();
      stop.abort(reason);
    }, share * times.took);
    const wrong = await work({ signal: stop.signal }).then(() => (at < 0 ? '' : 'done'), (error: unknown) => (error === reason ? '' : at < 0 ? '' : String(error)));
    clearTimeout(timer);
    outcome.heard.push(at < 0 ? -1 : Math.round(performance.now() - at));
    // What ended while the timer was due is over
    if (wrong && wrong !== 'done') outcome.wrong = wrong;
  }
  return { outcome, result };
}

const task = JSON.parse(process.argv[2]) as Task;
const { readFileSync, writeSync } = process.getBuiltinModule('node:fs');
const bytes = readFileSync(task.file);
const { outcome, result } = await run('read', (options) => readXlsx(bytes, { ...task.options, ...options }), task.aborts ?? []);
const answer: Answer = { read: outcome };
if (task.write && result?.workbook) {
  const { workbook } = result;
  answer.write = (await run('write', (options) => writeXlsx(workbook, { ...options, limits: task.options.limits }), task.aborts ?? [])).outcome;
}
writeSync(1, JSON.stringify(answer));
