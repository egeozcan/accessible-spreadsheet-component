/**
 * Every built-in function with arguments that make it work as long as they
 * can: what it counts (`tick()`) has to go with the time it takes, and past a
 * deadline no call may go on for long. A loop that says nothing would let a
 * formula of a few characters take minutes, whatever limits there are.
 *
 * `COST_RUNS` (calls of each function), `COST_SEED` and `COST_DEADLINE` (ms) look further.
 */
import { describe, expect, it } from 'vitest';
import { EvalTimeoutError, FormulaEngine, type GridData } from '../../engine.js';

declare const process: { env: Record<string, string | undefined> };

const RUNS = Number(process.env.COST_RUNS ?? 2);
const SEED = Number(process.env.COST_SEED ?? 7);
const DEADLINE = Number(process.env.COST_DEADLINE ?? 100);
/** Milliseconds a call may take without a word, and how many times longer than counted (0.1 µs a step) */
const SILENT = 250;
const FACTOR = 25;
/** How much longer than its deadline a call may take: "a second or so", with room for a busy machine */
const LATE = 1500;

const ROWS = 20_000;
const cell = (rawValue: string) => ({ rawValue, displayValue: rawValue, type: 'text' as const });

function sheet(): GridData {
  const data: GridData = new Map();
  for (let row = 0; row < ROWS; row++) {
    data.set(`${row}:0`, cell(String((row * 7919) % 100_003)));
    data.set(`${row}:1`, cell(`text ${row}`));
    data.set(`${row}:2`, cell(String(row % 2 ? -row - 1 : row + 1)));
  }
  const long = ['a'.repeat(32_767), '1'.repeat(32_767), '-'.repeat(32_767), `${'a'.repeat(16_000)}b`, `${'a?'.repeat(8000)}b`, `*${'a*'.repeat(8000)}b`, ' '.repeat(32_766) + 'x', '0'.repeat(250), '#,'.repeat(120), `0.${'0'.repeat(240)}`];
  long.forEach((text, row) => data.set(`${row}:3`, cell(text)));
  // The same long text over and over takes no more memory than once
  for (let row = 0; row < 2000; row++) data.set(`${row}:4`, cell(long[row % 5]));
  return data;
}

const NUMBERS = ['0', '1', '2', '3', '-1', '0.5', '0.01', '5E-324', '1000', '30000', '1000000', '999999', '4999999', '1E9', '1E15', '1E300', '45000', '2958465'];
const RANGES = ['A1:A20000', 'B1:B20000', 'C1:C20000', 'A1:C6000', 'E1:E2000', 'A1:J300', 'A1:A5', 'D1:D7', 'SEQUENCE(1000)', 'SEQUENCE(1,1000)', 'SEQUENCE(1000000)', 'C1:C20000/7'];
const OTHERS = ['D1', 'D2', 'D3', 'D4', 'D5', 'D6', 'D7', 'D8', 'D9', 'D10', '"*a*?b"', '"a"', '">5"', '"~*"', 'TRUE', 'FALSE', '""', '', 'LAMBDA(x,x)', 'LAMBDA(a,b,a+b)', 'SUM', '"0.00"', '"d"'];
const POOL = [...NUMBERS, ...NUMBERS, ...RANGES, ...OTHERS];

function* random(seed: number): Generator<number, never> {
  for (;;) {
    seed = (seed * 1_103_515_245 + 12_345) % 2_147_483_648;
    yield seed / 2_147_483_648;
  }
}

/** Calls that were slow or late before, and those a random one hardly makes */
const KNOWN = [
  'CUMIPMT(0.01,1000000,1000,1,1000000,0)', 'CUMPRINC(0.00001,5000000,1000,1,4999999,1)', 'TEXT(SEQUENCE(20000),D8)', 'TEXT(SEQUENCE(20000),D9)', 'TEXT(-1E9,D3)',
  'IRR(C1:C20000)', 'XIRR(C1:C20000,A1:A20000)', 'HYPGEOM.DIST(4999999,9999999,10000000,20000000,TRUE)', 'BINOM.INV(1E9,0.5,0.3)', 'SEARCH(D5,D1)', 'SEARCH(D6,D1)', 'FIND(D4,D1)',
  'SUBSTITUTE(D1,D4,"x",20000)', 'SUBSTITUTE(D1,"aa","x",32000)', 'TEXTSPLIT(D1,B1:B20000)', 'COUNTIF(E1:E2000,D6)', 'COUNTIF(E1:E2000,SEQUENCE(1000)&"?")', 'MATCH(D5,E1:E2000,0)', 'SORT(SEQUENCE(1000000))',
  'SORT(B1:B20000)', 'UNIQUE(E1:E2000)', 'MEDIAN(RANDARRAY(3000000))', 'MODE(SEQUENCE(3000000))', 'AGGREGATE(14,6,A1:A20000,SEQUENCE(1000))', 'MINVERSE(RANDARRAY(500,500))', 'MDETERM(RANDARRAY(600,600))',
  'MMULT(RANDARRAY(600,600),RANDARRAY(600,600))', 'CHISQ.INV(0.5,1E9)', 'BETA.INV(SEQUENCE(1000)/1001,1E5,1E5)', 'F.INV(0.3,1E9,1E9)', 'T.INV(0.3,1E9)', 'GAMMA.INV(SEQUENCE(1000)/1001,1E9,1)',
  'REDUCE("",SEQUENCE(200000),LAMBDA(a,b,a&"text"))', 'VSTACK(SEQUENCE(1000000),SEQUENCE(1,10000))', 'CHOOSEROWS(A1:C6000,SEQUENCE(1000000)^0)', 'FLATTEN(MAP(SEQUENCE(3000),LAMBDA(n,SEQUENCE(1,3000))))',
  'GROUPBY(B1:B20000,A1:A20000,SUM)', 'PIVOTBY(A1:A3000,B1:B3000,C1:C3000,SUM)', 'YEARFRAC(SEQUENCE(20000),2958465,1)', 'LOOKUP(SEQUENCE(1000),SEQUENCE(20000))', 'XLOOKUP("x"&SEQUENCE(1000),B1:B20000,A1:A20000,0,-1)',
  'NETWORKDAYS(SEQUENCE(1000),2958465,A1:A20000)', 'IF(SEQUENCE(1000000),1,2)', 'IFERROR(1/SEQUENCE(1000000),0)', 'PROPER(E1:E2000)', 'TRIM(E1:E2000)', 'EXPAND(1,1000000,10)', 'ROW(A1:A20000)*COLUMN(A1:ZZ1)',
];

function measure(engine: FormulaEngine, formula: string, deadline: number | null): { ms: number; steps: number; late: boolean } {
  const before = engine['_steps'];
  engine.setDeadline(deadline === null ? null : Date.now() + deadline);
  const start = performance.now();
  let late = false;
  try {
    engine.evaluate(`=${formula}`);
  } catch (e) {
    if (!(e instanceof EvalTimeoutError)) throw e;
    late = true;
  }
  return { ms: performance.now() - start, steps: engine['_steps'] - before, late };
}

describe('what built-in functions take', () => {
  const engine = new FormulaEngine();
  engine.setData(sheet());
  engine.recalculate();
  const rolls = random(SEED);
  const roll = () => rolls.next().value;
  const formulas = [...KNOWN];
  for (const name of engine.functionNames()) {
    for (let i = 0; i < RUNS; i++) formulas.push(`${name}(${Array.from({ length: 1 + Math.floor(roll() * 6) }, () => POOL[Math.floor(roll() * POOL.length)]).join()})`);
  }

  it('is counted, and ends at a deadline', { timeout: 100_000 * Math.max(1, RUNS) }, () => {
    const wrong: string[] = [];
    for (const formula of formulas) {
      const { ms, steps } = measure(engine, formula, DEADLINE);
      const counted = steps / 10_000;
      if (ms > SILENT + FACTOR * counted) wrong.push(`${formula}: ${Math.round(ms)} ms, ${Math.round(counted)} counted`);
      else if (ms > DEADLINE + LATE) wrong.push(`${formula}: ${Math.round(ms)} ms with a deadline of ${DEADLINE}`);
    }
    expect(wrong).toEqual([]);
  });
});
