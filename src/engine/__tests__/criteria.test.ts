import fc from 'fast-check';
import { describe, expect, it } from 'vitest';
import type { GridData } from '../../types.js';
import { EvalTimeoutError, FormulaEngine } from '../formula-engine.js';
import { cellMatchesCriteria, matching } from '../functions.js';
import { HeadlessWorkbook } from '../headless.js';

const value = fc.oneof(
  fc.constantFrom<unknown>(undefined, '', ' ', true, false, 'TRUE', 'true ', 0, -0, 1, 10, 0.1, '1', ' 1', '1e1', '10%', '$1,000', 1000, 'a', 'A', 'a*', 'ab', 'İ', 'ı', '#N/A', '=', '<>', '14:30', 'Infinity', 'NaN'),
  fc.integer({ min: -3, max: 3 }),
  fc.string({ maxLength: 2 })
);
const criteria = fc.oneof(
  fc.tuple(fc.constantFrom('', '=', '<>', '>', '<', '>=', '<='), value).map(([operator, v]) => operator + (v === undefined ? '' : String(v))),
  fc.constantFrom('a*', '?', '~*', '=a?', '<>*')
);

describe('criteria over ranges that are asked about again', () => {
  it('find what going through the range finds', () => {
    fc.assert(
      fc.property(fc.array(value, { minLength: 32, maxLength: 60 }), fc.array(criteria, { minLength: 3, maxLength: 20 }), (values, asked) => {
        for (const c of asked) {
          expect(matching(values, c)).toEqual(values.flatMap((v, i) => (cellMatchesCriteria(v, c) ? [i] : [])));
        }
      }),
      { numRuns: 500 }
    );
  });

  /** What a formula filled down beside n values shows in some rows; a quarter of the values are there twice. */
  function shown(n: number, formula: (row: number) => string): string[] {
    const data: GridData = new Map();
    for (let r = 0; r < n; r++) {
      data.set(`${r}:0`, { rawValue: `Item ${r % (n * 0.75)}`, displayValue: '', type: 'text' });
      data.set(`${r}:1`, { rawValue: String(r), displayValue: '', type: 'number' });
      data.set(`${r}:2`, { rawValue: formula(r + 1), displayValue: '', type: 'number' });
    }
    const engine = new FormulaEngine();
    engine.setData(data);
    engine.recalculate();
    return [0, 1, 100, 350].map((r) => data.get(`${r}:2`)!.displayValue);
  }

  it('are the same in every function that takes them', () => {
    const n = 400;
    const [a, b] = ['A', 'B'].map((col) => `$${col}$1:$${col}$${n}`);
    expect(shown(n, (r) => `=COUNTIF(${a},A${r})`)).toEqual(['2', '2', '1', '2']);
    expect(shown(n, (r) => `=SUMIF(${a},A${r},${b})`)).toEqual(['300', '302', '100', '400']);
    expect(shown(n, (r) => `=AVERAGEIF(${a},A${r},${b})`)).toEqual(['150', '151', '100', '200']);
    expect(shown(n, (r) => `=COUNTIFS(${a},A${r},${b},">=300")`)).toEqual(['1', '1', '0', '1']);
    expect(shown(n, (r) => `=SUMIFS(${b},${b},">=300",${a},A${r})`)).toEqual(['300', '301', '0', '350']);
    expect(shown(n, (r) => `=AVERAGEIFS(${b},${a},A${r},${b},"<300")`)).toEqual(['0', '1', '100', '50']);
    expect(shown(n, (r) => `=MAXIFS(${b},${a},A${r})`)).toEqual(['300', '301', '100', '350']);
  });
});

describe('a reader', () => {
  it('reads a range once for many formulas, until something is computed again', () => {
    const data: GridData = new Map();
    for (let r = 0; r < 100; r++) data.set(`${r}:0`, { rawValue: '1', displayValue: '1', type: 'number' });
    const engine = new FormulaEngine();
    const ranges = new Set<unknown>();
    engine.registerFunction('SEEN', (_ctx, values) => {
      ranges.add(values);
      return 0;
    }, { args: ['array'] });
    engine.setData(data);
    engine.recalculate();
    const read = engine.reader();
    const total = () => read(() => engine.evaluateCommitted('=SUM(A1:A100)+SEEN(A1:A100)').displayValue);
    expect([total(), total(), total()]).toEqual(['100', '100', '100']);
    expect(ranges.size).toBe(1);

    data.set('0:0', { rawValue: '5', displayValue: '5', type: 'number' });
    engine.recalculateAffected(['0:0']);
    expect(total()).toBe('104');
    expect(ranges.size).toBe(2);
    // What is computed with other values keeps to itself
    expect(read(() => engine.evaluateWith([{ key: '0:0', rawValue: '7' }], { key: '0:0' }))).toBe(7);
    expect(total()).toBe('104');
  });
});

describe('HeadlessWorkbook.validate()', () => {
  const book = () =>
    HeadlessWorkbook.load({
      format: 'y11n-workbook',
      version: 2,
      sheets: [
        {
          id: 's',
          name: 'S',
          rows: 3000,
          cols: 2,
          cells: Object.fromEntries(Array.from({ length: 2000 }, (_, r) => [`${r}:0`, { rawValue: `Item ${r === 5 ? 4 : r}` }])),
          validations: [{ id: 'v', ranges: [{ start: { row: 0, col: 0 }, end: { row: 2999, col: 0 } }], type: 'custom', formula1: '=COUNTIF($A$1:$A$3000,A1)=1' }],
        },
      ],
    });

  it('reads what all cells are compared with once', () => {
    const workbook = book();
    const start = performance.now();
    expect(workbook.validate().map(({ cell }) => cell.ref)).toEqual(['A5', 'A6']);
    // Some 20 s when every cell went through the range itself
    expect(performance.now() - start).toBeLessThan(4000);
  });

  it('gives up at its deadline', () => {
    const workbook = book();
    expect(() => workbook.validate('s', { deadline: Date.now() - 1 })).toThrow(EvalTimeoutError);
    // Only this call
    expect(workbook.validate('s').length).toBe(2);
    expect(workbook.validate(undefined, { deadline: Date.now() + 60_000 }).length).toBe(2);
  });
});
