// @vitest-environment node
/** A recalculation whose budget runs out, wherever it does: it always finishes, with `#BUSY!` where it had to give up, and the next one makes good for all of it. `FC_SEED` / `FC_RUNS` reproduce or widen a run. */
import fc from 'fast-check';
import { describe, expect, it } from 'vitest';
import { EvalTimeoutError, FormulaEngine, type GridData } from '../../engine.js';
import { cellId } from '../cell-id.js';

declare const process: { env: Record<string, string | undefined> };

/** What the tests look at that is no part of the API. */
interface Inside {
  _maxSteps: number;
  _steps: number;
  _untilLook: number;
  _wholeReaders: Map<number, unknown>;
  _closure(roots: number[]): Set<number>;
  _sheet(name: string): { id: number };
}
const inside = (engine: FormulaEngine) => engine as unknown as Inside;

const SHEETS = ['One', 'Two'];
const ROWS = 14;
/** Columns A and B of both sheets hold values; every formula has columns of its own, so that spills only meet values: of two in each other's way the first has it. */
const FORMULAS = [
  '=SEQUENCE(A1)', '=SUM(A1:A9)', '=SUM(D1#)', '=SUM(D:D)', '=SEQUENCE(A2,2)&"x"', '={SEQUENCE(A1)}', '=FILTER(A:A,A:A>1)', '=UNIQUE(Two!A:B)', '=COUNTIF(A:A,B1)', '=IFERROR(D1,0)+A1',
  '=MATCH(A3,A:A,0)', '=A1+1', '=Two!A1*2', '=SORT(Two!A1:A9)', '=TEXTJOIN(",",TRUE,D1:G6)', '=TOTAL+1', '=REDUCE(0,A1:A6,LAMBDA(a,b,a+b))', '=SUBTOTAL(9,D1:D9)', '=LEN(REPT("a",900)&B1)', '=IF(A1>2,SEQUENCE(2),"")', '=TABLE(,B1,3,1)',
  '=SUM(One!D1:H9)', '=INDEX(D:D,2)', '=TRANSPOSE(A1:A3)', '=LARGE(A1:A9,1)', '=XLOOKUP(A2,A1:A9,B1:B9,"none")',
];
const VALUES = ['', '1', '2', '3', '4', 'a', 'B', '5', 'TRUE', '="2"', '=1/0'];

type Book = Map<string, GridData>;
const cell = (rawValue: string) => ({ rawValue, displayValue: '', type: 'text' as const });

const cellsOf = fc.array(fc.constantFrom(...VALUES), { minLength: 2 * ROWS, maxLength: 2 * ROWS });
const formulasOf = fc.array(fc.constantFrom(...FORMULAS), { minLength: 1, maxLength: 5 });
const place = (i: number) => ({ row: i % 2, col: 3 + 4 * i });
const sheetOf = fc.constantFrom(...SHEETS);
const edit = fc.oneof(
  // A value, which can be in the way of a spill or replace a formula
  fc.record({ sheet: sheetOf, row: fc.nat(ROWS - 1), col: fc.nat(8), raw: fc.constantFrom(...VALUES) }),
  fc.tuple(sheetOf, fc.nat(4), fc.constantFrom(...FORMULAS)).map(([sheet, i, raw]) => ({ sheet, ...place(i), raw }))
);
interface Edit {
  sheet: string;
  row: number;
  col: number;
  raw: string;
}

function bookOf(values: readonly string[][], formulas: readonly string[][]): Book {
  return new Map(
    SHEETS.map((name, s) => {
      const data: GridData = new Map();
      values[s].forEach((raw, i) => raw && data.set(`${i % ROWS}:${Math.floor(i / ROWS)}`, cell(raw)));
      formulas[s].forEach((raw, i) => data.set(`${place(i).row}:${place(i).col}`, cell(raw)));
      return [name, data];
    })
  );
}

function engineOf(book: Book): FormulaEngine {
  const engine = new FormulaEngine();
  engine.replaceSheets(SHEETS.map((name) => ({ name, data: book.get(name)!, rows: 40, cols: 40 })), [{ name: 'TOTAL', formula: '=SUM(One!$A$1:$A$9)' }]);
  return engine;
}

/** The same cells as stored, without what was computed. */
const stored = (book: Book): Book =>
  new Map([...book].map(([name, data]) => [name, new Map([...data].flatMap(([key, { rawValue }]) => (rawValue ? [[key, cell(rawValue)] as const] : [])))]));

const change = (engine: FormulaEngine, book: Book, { sheet, row, col, raw }: Edit) => {
  const key = `${row}:${col}`;
  const data = book.get(sheet)!;
  if (raw) data.set(key, { ...data.get(key), ...cell(raw) });
  else data.delete(key);
  return () => engine.recalculateAffected([key], sheet);
};

/** Everything the sheets show. */
const shown = (book: Book) =>
  Object.fromEntries([...book].map(([name, data]) => [name, Object.fromEntries([...data].filter(([, c]) => c.rawValue || c.spilledFrom).sort(([a], [b]) => (a < b ? -1 : 1)))]));

/** That every cell is as it should be, busy, or goes by one that is. */
function checkUnfinished(engine: FormulaEngine, book: Book, right: FormulaEngine, wanted: Book): void {
  const ids = (name: string, busy: boolean) =>
    [...book.get(name)!].flatMap(([key, c]) => (!busy || c.displayValue === '#BUSY!' ? [cellId(inside(engine)._sheet(name) as { id: number }, ...(key.split(':').map(Number) as [number, number]))] : []));
  const busy = SHEETS.flatMap((name) => ids(name, true));
  const excused = new Set<number>();
  for (const e of [engine, right]) for (const id of inside(e)._closure(busy.length ? [...busy, ...inside(right)._wholeReaders.keys()] : [])) excused.add(id);
  for (const name of SHEETS) {
    const sheet = inside(engine)._sheet(name);
    for (const [key, { displayValue, type }] of wanted.get(name)!) {
      const [row, col] = key.split(':').map(Number);
      const spilled = wanted.get(name)!.get(key)!.spilledFrom;
      const by = spilled ? cellId(sheet, ...(spilled.split(':').map(Number) as [number, number])) : cellId(sheet, row, col);
      if (excused.has(by)) continue;
      expect([name, key, book.get(name)!.get(key)]).toEqual([name, key, expect.objectContaining({ displayValue, type })]);
    }
  }
}

/** Ends a recalculation after so many steps, or looks at the clock. */
const BUDGETS = {
  steps(engine: FormulaEngine, at: number, then: 'busy' | 'throw' = 'busy') {
    engine.setDeadline(null, then);
    inside(engine)._maxSteps = inside(engine)._steps + at;
  },
  clock(engine: FormulaEngine, at: number, then: 'busy' | 'throw' = 'busy') {
    let looks = 0;
    // Asked for the deadline, it makes the engine look again at its next step
    engine.setDeadline(() => {
      inside(engine)._untilLook = 0;
      return looks++ < at ? Infinity : -Infinity;
    }, then);
    inside(engine)._untilLook = 0;
  },
};
const without = (engine: FormulaEngine) => {
  engine.setDeadline(null);
  inside(engine)._maxSteps = Infinity;
};

const RUNS = Number(process.env.FC_RUNS ?? 40);
const SEED = process.env.FC_SEED ? { seed: Number(process.env.FC_SEED) } : {};

describe('a recalculation whose budget runs out', () => {
  it.each(Object.keys(BUDGETS) as Array<keyof typeof BUDGETS>)('finishes wherever it does, and the next one makes good for it (%s)', (kind) => {
    fc.assert(
      fc.property(fc.tuple(cellsOf, cellsOf), fc.tuple(formulasOf, formulasOf), fc.array(edit, { minLength: 1, maxLength: 3 }), fc.integer({ min: 0, max: 1000 }), (values, formulas, edits, offset) => {
        // How it goes with all the time there is
        const plain = bookOf(values, formulas);
        const right = engineOf(plain);
        right.recalculate();
        const before = inside(right)._steps;
        const counting = inside(right);
        counting._maxSteps = Number.MAX_SAFE_INTEGER;
        for (const e of edits.slice(0, 1)) change(right, plain, e)();
        const steps = counting._steps - before;
        const wanted = stored(plain);
        const fresh = engineOf(wanted);
        fresh.recalculate();

        const points = 12;
        for (let i = 0; i < points; i++) {
          const at = Math.floor(((i + offset / 1000) * steps) / points);
          const book = bookOf(values, formulas);
          const engine = engineOf(book);
          engine.recalculate();
          BUDGETS[kind](engine, at);
          const again = change(engine, book, edits[0]);
          expect(again).not.toThrow();
          checkUnfinished(engine, book, fresh, wanted);
          // More changes while there is no time left, and a pass over everything
          for (const e of edits.slice(1)) expect(change(engine, book, e)).not.toThrow();
          BUDGETS[kind](engine, Math.floor(at / 2));
          expect(() => engine.recalculate()).not.toThrow();
          without(engine);
          engine.recalculateAffected([]);
          const end = stored(book);
          engineOf(end).recalculate();
          expect(engine.hasBusyCells).toBe(false);
          expect(shown(book)).toEqual(shown(end));

          // One that is given up with an error, as without 'busy', leaves nothing half done either
          BUDGETS[kind](engine, at, 'throw');
          const back = change(engine, book, { ...edits[0], raw: '3' });
          let error: unknown = null;
          try {
            back();
          } catch (e) {
            error = e;
          }
          if (error !== null) expect(error).toBeInstanceOf(EvalTimeoutError);
          without(engine);
          engine.recalculateAffected([]);
          const last = stored(book);
          engineOf(last).recalculate();
          expect(shown(book)).toEqual(shown(last));
        }
      }),
      { numRuns: RUNS, ...SEED }
    );
  }, Math.max(20_000, RUNS * 1000));
});
