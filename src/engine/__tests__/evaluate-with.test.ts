// @vitest-environment node
/** `evaluateWith()`: the same as really writing the cells, and nothing is written. `FC_SEED` and `FC_RUNS` as for the convergence test. */
import fc from 'fast-check';
import { describe, expect, it, vi } from 'vitest';
import type { CellValue, GridData } from '../../types.js';
import { type CellOverride, EvalTimeoutError, FormulaEngine } from '../formula-engine.js';
import { refToKey, sheetOf } from './what-if-helpers.js';

const env = (globalThis as { process?: { env: Record<string, string | undefined> } }).process?.env ?? {};
const options = (runs: number) => ({ numRuns: Number(env.FC_RUNS ?? runs), seed: Number(env.FC_SEED ?? 20261224) });
vi.setConfig({ testTimeout: env.FC_RUNS ? 900_000 : 60_000 });

type Cells = Record<string, string>;
const NAMES = [{ name: 'Rate', formula: '=Sheet1!$A$1' }, { name: 'Twice', formula: '=LAMBDA(x,x*2)' }, { name: 'Data', formula: '=Sheet1!$A$1:$A$6' }];

function book(first: Cells, second: Cells = {}): FormulaEngine {
  const engine = new FormulaEngine({ now: () => 46000 });
  engine.replaceSheets([{ name: 'Sheet1', data: sheetOf(first), rows: 24, cols: 12 }, { name: 'Other', data: sheetOf(second), rows: 24, cols: 12 }], NAMES);
  engine.recalculate();
  return engine;
}

/** Every cell of both sheets, as stored and shown. */
const contents = (engine: FormulaEngine) => ['Sheet1', 'Other'].map((name) => structuredClone([...engine.getSheetData(name)]));

const value = (engine: FormulaEngine, ref: string, sheet?: string): CellValue => engine.cellValue(refToKey(ref), sheet);
const cell = (ref: string, sheet?: string) => ({ key: refToKey(ref), ...(sheet ? { sheet } : {}) });

describe('evaluateWith', () => {
  it('reads a cell as something else, on any sheet, and changes nothing', () => {
    const engine = book({ A1: '2', B1: '=A1*Rate', C1: '=Other!A1+1' }, { A1: '=Sheet1!B1*10' });
    const before = contents(engine);
    expect(engine.evaluateWith([{ ...cell('A1'), value: 5 }], cell('C1'))).toBe(251);
    expect(engine.evaluateWith([{ ...cell('A1', 'Other'), value: 5 }], [cell('C1'), cell('B1'), cell('A1', 'Other')])).toEqual([6, 4, 5]);
    expect(engine.evaluateWith([{ ...cell('A1'), rawValue: '=3+4' }], [cell('A1'), cell('B1')])).toEqual([7, 49]);
    expect(engine.evaluateWith([], cell('C1'))).toBe(41);
    expect(engine.evaluateWith([{ ...cell('B1'), rawValue: '=C1' }], cell('B1'))).toEqual({ error: '#CIRC!' });
    expect(engine.evaluateWith([{ ...cell('A1'), value: null }], cell('A1'))).toBe(null);
    expect(contents(engine)).toEqual(before);
    expect(engine.recalculateAffected([])).toEqual(new Set());
    expect(value(engine, 'C1')).toBe(41);
  });

  it('gives values as they are, however they look', () => {
    const engine = book({ B1: '=TYPE(A1)', B2: '=A1' });
    for (const [given, type, shown] of [['5', 2, '5'], ['=1+1', 2, '=1+1'], [true, 4, true], [-0.5, 1, -0.5], ['TRUE', 2, 'TRUE'], ['', 2, '']] as const) {
      expect(engine.evaluateWith([{ ...cell('A1'), value: given }], [cell('B1'), cell('B2')])).toEqual([type, shown]);
    }
  });

  it('keeps what random functions gave, where the given cells do not matter', () => {
    const engine = book({ A1: '1', B1: '=RAND()', C1: '=B1+A1' });
    const rolled = value(engine, 'B1') as number;
    expect(engine.evaluateWith([{ ...cell('A1'), value: 0 }], cell('C1'))).toBe(rolled);
  });

  it('goes through data tables', () => {
    const engine = book({ A1: '1', A2: '10', B1: '=A1*A2', B2: '2', C1: '=B1', B3: '3', C2: '=TABLE(,A1)', B4: '4', E1: '=SUM(C2:C4)' });
    expect(value(engine, 'E1')).toBe(90);
    expect(engine.evaluateWith([{ ...cell('A2'), value: 100 }], cell('E1'))).toBe(900);
    expect(engine.evaluateWith([{ ...cell('B4'), value: null }], cell('E1'))).toBe(50);
  });

  it('follows long chains, and stops at the deadline', () => {
    const cells: Cells = { A1: '1' };
    for (let i = 2; i <= 3000; i++) cells[`A${i}`] = `=A${i - 1}+1`;
    const engine = new FormulaEngine();
    engine.setData(sheetOf(cells));
    engine.recalculate();
    expect(engine.evaluateWith([{ ...cell('A1'), value: 0 }], cell('A3000'))).toBe(2999);
    engine.setDeadline(Date.now() - 1);
    expect(() => engine.evaluateWith([{ ...cell('A1'), value: 0 }], cell('A3000'))).toThrow(EvalTimeoutError);
    engine.setDeadline(null);
    expect(engine.evaluateWith([{ ...cell('A1'), value: 0 }], cell('A3000'))).toBe(2999);
    expect(value(engine, 'A3000')).toBe(3000);
  });

  it('sees edits made since the last call', () => {
    const engine = book({ A1: '1', B1: '2', C1: '=SUM(B1:B20)*A1' });
    const ask = () => engine.evaluateWith([{ ...cell('A1'), rawValue: '=SUM(D1:D20)' }], cell('C1'));
    expect(ask()).toBe(0);
    const data = engine.getSheetData();
    data.set(refToKey('D3'), { rawValue: '10', displayValue: '10', type: 'number' });
    engine.updateData(data, [refToKey('D3')]);
    engine.recalculateAffected([refToKey('D3')]);
    expect(ask()).toBe(20);
  });
});

const COLS = 'ABCDEF';
const at = fc.tuple(fc.integer({ min: 0, max: COLS.length - 1 }), fc.integer({ min: 1, max: 8 })).map(([c, r]) => `${COLS[c]}${r}`);
const literal = fc.oneof(fc.integer({ min: 0, max: 6 }).map(String), fc.constantFrom('x', 'TRUE', '0.5', '#N/A'));
const formula = fc.oneof(
  { weight: 6, arbitrary: fc.tuple(at, at, fc.constantFrom('+', '-', '*', '&', '>')).map(([a, b, op]) => `=${a}${op}${b}`) },
  { weight: 3, arbitrary: fc.tuple(at, at, at).map(([a, b, c]) => `=IF(${a}>2,${b},${c})`) },
  { weight: 3, arbitrary: fc.tuple(fc.constantFrom('SUM', 'COUNT', 'MAX', 'ROWS'), at, at).map(([fn, a, b]) => `=${fn}(${a}:${b})`) },
  { weight: 2, arbitrary: at.map((a) => `=Sheet1!${a}*2`) },
  { weight: 2, arbitrary: at.map((a) => `=IFERROR(Other!${a},-1)`) },
  { weight: 1, arbitrary: fc.constantFrom('=Rate+1', '=Twice(Rate)', '=SUM(Data)', '=COUNTA(A:A)', '=SUM(Other!B:C)') },
  { weight: 1, arbitrary: fc.tuple(at, at).map(([a, b]) => `=INDEX(A1:F8,MOD(N(${a}),8)+1,MOD(N(${b}),6)+1)`) },
  { weight: 1, arbitrary: fc.tuple(at, at).map(([a, b]) => `=LET(x,${a},x+N(${b}))`) }
);
/** Formulas that spill, below and beside everything else, so that no two are in each other's way. */
const spill = fc.oneof(
  at.map((a) => `=SEQUENCE(MOD(N(${a}),4)+1,2)`),
  at.map((a) => `=FILTER(Sheet1!A1:B6,Sheet1!A1:A6<>${a},"none")`),
  fc.tuple(at, at).map(([a, b]) => `=IF(N(${a})>2,{1;2;3},${b})`),
  at.map((a) => `=UNIQUE(${a}:C8)`)
);
const reader = fc.constantFrom('=SUM(H1:I24)', '=I3', '=H12', '=COUNT(H12:I20)', '=IFERROR(H2,0)+1', '=SUM(H2#)');
const cellsOf = (extra: fc.Arbitrary<string>) => fc.dictionary(at, fc.oneof(literal, literal, formula, formula, extra), { minKeys: 4, maxKeys: 28 });
const sheets = fc.record({
  first: cellsOf(reader),
  second: cellsOf(formula),
  top: fc.option(spill, { nil: '' }),
  bottom: fc.option(spill, { nil: '' }),
});
type Sheets = typeof sheets extends fc.Arbitrary<infer T> ? T : never;

const firstSheet = ({ first, top, bottom }: Sheets): Cells => ({ ...first, H2: top, H12: bottom });

/** Every cell's value, blank ones left out. */
const everything = (engine: FormulaEngine) =>
  ['Sheet1', 'Other'].map((sheet) => [...engine.getSheetData(sheet).keys()].sort().map((key) => [key, engine.cellValue(key, sheet)]).filter(([, v]) => v !== null));

/**
 * Whether a formula depends on itself, by the engine's own record. The results
 * around one depend on which cell was computed first (and, for a recalculation
 * after an edit, on what was there before), so there is no one right answer to
 * compare with.
 */
function circular(engine: FormulaEngine): boolean {
  const graph = engine as unknown as { _results: Map<number, unknown>; _closure(roots: number[]): Set<number>; _eachDependent(id: number, visit: (dep: number) => void): void };
  // What depends on `id` without `id` itself: in a cycle, one of them leads back to it
  if (JSON.stringify(everything(engine)).includes('#CIRC!')) return true;
  return [...graph._results.keys()].some((id) => {
    let own = false;
    graph._eachDependent(id, (dep) => (own ||= dep === id));
    const others = [...graph._closure([id])].filter((dep) => dep !== id);
    return own || graph._closure(others).has(id);
  });
}

describe('on random workbooks, evaluateWith', () => {
  it('is what writing the cells gives, and leaves the engine as it was', () => {
    fc.assert(
      fc.property(sheets, fc.array(fc.tuple(at, fc.constantFrom('Sheet1', 'Other'), fc.oneof(literal, literal, fc.constant(''), formula)), { minLength: 1, maxLength: 3 }), (random, writes) => {
        const engine = book(firstSheet(random), random.second);
        const before = contents(engine);
        const values = everything(engine);

        const written: Record<string, Cells> = { Sheet1: { ...firstSheet(random) }, Other: { ...random.second } };
        for (const [ref, sheet, raw] of writes) written[sheet][ref] = raw;
        const fresh = book(written.Sheet1, written.Other);
        fc.pre(!circular(engine) && !circular(fresh));

        const overrides = writes.map(([ref, sheet, rawValue]): CellOverride => ({ ...cell(ref, sheet), rawValue }));
        const targets = ['Sheet1', 'Other'].flatMap((sheet) => {
          const refs = [...'ABCDEFHI'].flatMap((c) => Array.from({ length: 24 }, (_, r) => `${c}${r + 1}`));
          return refs.map((ref) => cell(ref, sheet));
        });
        const expected = targets.map(({ key, sheet }) => fresh.cellValue(key, sheet));
        expect(engine.evaluateWith(overrides, targets)).toEqual(expected);
        // One by one: what is computed on the way must not matter
        for (const i of [0, 25, 60, 110, 150, 160, 200, 300]) expect(engine.evaluateWith(overrides, targets[i])).toEqual(expected[i]);

        expect(contents(engine)).toEqual(before);
        expect(everything(engine)).toEqual(values);
        engine.recalculate();
        expect(everything(engine)).toEqual(values);
      }),
      options(400)
    );
  });
});

describe('on random workbooks, a data table', () => {
  const edit = fc.record({ ref: fc.oneof(at, fc.constantFrom('H2', 'H12', 'J3', 'J5', 'K1', 'L1', 'J1')), raw: fc.oneof(literal, formula, fc.constant('')) });
  it('is what writing its values gives, after any edits', () => {
    fc.assert(
      fc.property(sheets, fc.constantFrom('=TABLE(A1,B1)', '=TABLE(,A1)', '=TABLE(A1,)'), fc.array(edit, { maxLength: 5 }), (random, table, edits) => {
        // The axes: J2:J4 to the left, K1 above, J1 the corner
        const cells: Cells = { ...firstSheet(random), J1: '=C1', K1: table === '=TABLE(,A1)' ? '=C2' : '4', J2: '1', J3: '3', J4: '5', K2: table };
        const engine = book(cells, random.second);
        for (const { ref, raw } of edits) {
          cells[ref] = raw;
          const data: GridData = engine.getSheetData('Sheet1');
          const key = refToKey(ref);
          if (raw === '' && !data.get(key)?.spilledFrom) data.delete(key);
          else if (raw !== '') data.set(key, { rawValue: raw, displayValue: raw, type: 'text' });
          engine.updateData(data, [key]);
          engine.recalculateAffected([key]);
        }
        const { K2: _table, ...rest } = cells;
        const without = book(rest, random.second);
        fc.pre(!circular(engine) && !circular(book(cells, random.second)));
        const size = engine.spillRange(refToKey('K2')) ?? { rows: 1, cols: 1 };
        const raw = value(engine, 'K2');
        if (typeof raw === 'object' && raw && 'error' in raw && ['#REF!', '#SPILL!', '#CIRC!'].includes(raw.error)) return;
        for (let r = 0; r < size.rows; r++) {
          for (let c = 0; c < size.cols; c++) {
            const [left, above] = [`${1 + r}:9`, `0:${10 + c}`];
            const given = (key: string): CellOverride => {
              const v = without.cellValue(key);
              return { ...cell('A1'), ...(typeof v === 'object' ? { rawValue: v && 'error' in v ? v.error : '' } : { value: v }) } as CellOverride;
            };
            const overrides = table === '=TABLE(A1,B1)' ? [given(above), { ...given(left), ...cell('B1') }] : [given(table === '=TABLE(,A1)' ? left : above)];
            const target = table === '=TABLE(A1,B1)' ? '0:9' : table === '=TABLE(,A1)' ? above : left;
            const expected = without.evaluateWith(overrides, { key: target }) ?? 0;
            expect([r, c, engine.cellValue(`${1 + r}:${10 + c}`)]).toEqual([r, c, expected]);
          }
        }
      }),
      options(300)
    );
  });
});
