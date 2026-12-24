// @vitest-environment node
/**
 * Small files that become large: read, and written again when they can be,
 * each in a program of its own with little memory. An error that says so is
 * fine, running out of memory can't be caught and takes the program along,
 * and an abort has to be heard at any time.
 *
 * `npm test` runs a sixteenth of it (see `SCALE`). A wide run:
 * `XLSX_SCALE=1 XLSX_FILES=1000 FC_SEED=1 npx vitest run src/xlsx/__tests__/memory.test.ts`;
 * `XLSX_FILE` takes the recipe of one random file.
 */
import fc from 'fast-check';
import { build } from 'vite';
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import { DEFAULT_BUDGET } from '../budget.js';
import { type SmallFile, smallFile } from './files.js';
import { FILES, type Recipe, SCALE, cook, recipe } from './hostile-files.js';
import type { Answer, Outcome, Task } from './memory-child.js';

type Done = (error: { signal?: string } | null, stdout: string, stderr: string) => void;
interface Node {
  env: Record<string, string | undefined>;
  execPath: string;
  getBuiltinModule(name: 'node:child_process'): { execFile(file: string, args: string[], options: object, done: Done): void };
  getBuiltinModule(name: 'node:fs/promises'): { mkdtemp(prefix: string): Promise<string>; writeFile(path: string, data: string | Uint8Array): Promise<void>; rm(path: string, options: object): Promise<void> };
  getBuiltinModule(name: 'node:os'): { tmpdir(): string };
}
const { process } = globalThis as unknown as { process: Node };
const { execFile } = process.getBuiltinModule('node:child_process');
const { mkdtemp, writeFile, rm } = process.getBuiltinModule('node:fs/promises');

/** Megabytes a program has: what the budget counts, and what Node itself and the file need */
const HEAP = Math.round(150 + 850 * SCALE);
/** Milliseconds in which each has to end, and an abort to be heard; generous, for a machine that does other things too */
const TIME = Math.max(20_000, 180_000 * SCALE);
const HEARD = 3000;
const LIMITS = { ratio: 1e9, memory: DEFAULT_BUDGET.memory * SCALE, work: DEFAULT_BUDGET.work * SCALE, time: Math.max(5000, DEFAULT_BUDGET.time * SCALE) };

let folder = '';

beforeAll(async () => {
  const out = await build({
    configFile: false,
    logLevel: 'silent',
    build: {
      write: false,
      minify: false,
      target: 'es2022',
      rollupOptions: { input: new URL('./memory-child.ts', import.meta.url).pathname, external: [/^node:/], output: { format: 'es', codeSplitting: false } },
    },
  });
  const [bundle] = (Array.isArray(out) ? out : [out]) as Array<{ output: Array<{ code: string }> }>;
  folder = await mkdtemp(`${process.getBuiltinModule('node:os').tmpdir()}/xlsx-memory-`);
  await writeFile(`${folder}/child.mjs`, bundle.output[0].code);
}, 120_000);

afterAll(() => rm(folder, { recursive: true, force: true }));

/** Read a file, and write it, in a program of its own; fails when that runs out of memory or time. */
async function run(file: SmallFile, aborts: number[]): Promise<Answer> {
  await writeFile(`${folder}/file.xlsx`, await smallFile(file));
  const task: Task = { file: `${folder}/file.xlsx`, options: { limits: LIMITS }, write: true, aborts };
  return new Promise((resolve, reject) =>
    execFile(process.execPath, [`--max-old-space-size=${HEAP}`, `${folder}/child.mjs`, JSON.stringify(task)], { env: { ...process.env, NODE_OPTIONS: '' }, timeout: TIME }, (error, stdout, stderr) =>
      error ? reject(new Error(`${error.signal ?? 'stopped'}: ${/FATAL[^\n]*/.exec(stderr)?.[0] ?? stderr.slice(-500)}`)) : resolve(JSON.parse(stdout) as Answer)
    )
  );
}

/** What is asked of every file, whatever is in it: a result or that it is too large, and that an abort is heard. */
function check({ read, write }: Answer): void {
  const all: Array<[string, Outcome | undefined]> = [['read', read], ['write', write]];
  for (const [name, outcome] of all) {
    if (!outcome) continue;
    expect(outcome.wrong, `${name}: what an abort gave`).toBeUndefined();
    // Computing is one step, bounded by its own budget
    for (const heard of outcome.heard) expect(heard, `${name}: until an abort was heard`).toBeLessThan(HEARD + (outcome.computing ?? 0));
  }
}

describe('a small file of many million things', () => {
  it.each(FILES)(
    '$name',
    async ({ file, said, written }) => {
      const answer = await run(file(), written === undefined ? [] : [0.5]);
      const { read, write } = answer;
      if (said === '') expect(read).toMatchObject({ report: expect.any(Array) });
      else expect(read.code ? [read.code] : read.report, read.detail).toContain(said);
      if (written === '') expect(write).toMatchObject({ report: expect.any(Array) });
      check(answer);
    },
    3 * TIME
  );
});

describe('a random file', () => {
  const given = process.env.XLSX_FILE;
  const files = given ? [JSON.parse(given) as Recipe] : fc.sample(recipe, { seed: Number(process.env.FC_SEED ?? 20261224), numRuns: Number(process.env.XLSX_FILES ?? 8) });
  it.each(files.map((made) => ({ made, name: JSON.stringify(made) })))(
    '$name',
    async ({ made }) => {
      const answer = await run(cook(made), [0.4]);
      for (const { code, detail } of [answer.read, answer.write ?? {}]) expect([undefined, 'too-large'], detail).toContain(code);
      check(answer);
    },
    3 * TIME
  );
});
