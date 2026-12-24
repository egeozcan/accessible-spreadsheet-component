/** `maxBytes` and `maxSteps`: formulas that ask for more than there is are given up, as those past a deadline are. */
import { describe, expect, it } from 'vitest';
import { EvalLimitError, EvalTimeoutError, HeadlessWorkbook, type Workbook } from '../../engine.js';

const book = (formulas: readonly string[], rows = 1000): Workbook => ({
  format: 'y11n-workbook', version: 1,
  sheets: [{ id: 'a', name: 'A', rows, cols: 200, cells: Object.fromEntries(formulas.map((rawValue, row) => [`${row}:0`, { rawValue }])) }],
});
const load = (formulas: readonly string[], maxBytes?: number) => HeadlessWorkbook.load(book(formulas), { maxBytes });

describe('the memory formulas may take', () => {
  it.each([
    ['spilled values', ['=SEQUENCE(1000,199)']],
    ['texts', Array.from({ length: 100 }, (_, i) => `=REPT("x",32000+${i % 9})`)],
    ['arrays in a cell', ['={SEQUENCE(300000)}']],
    ['the formulas themselves', Array.from({ length: 1000 }, (_, i) => `=1+${i}&"${'x'.repeat(2000)}"`)],
    ['what they read', Array.from({ length: 1000 }, (_, i) => `=SUM(${Array.from({ length: 20 }, (_, n) => `B${i + n + 1}:H${i + n + 4}`).join()})`)],
  ])('is limited for %s', (_, formulas) => {
    expect(() => load(formulas, 2e6)).toThrow(EvalLimitError);
    expect(() => load(formulas, 2e6)).toThrow(EvalTimeoutError);
    expect(() => load(formulas)).not.toThrow();
    expect(() => load(formulas, 1e9)).not.toThrow();
  });

  it('counts a formula that is computed again once', () => {
    const workbook = load(['=SEQUENCE(1,A2*50)', '1'], 1e5);
    for (let i = 0; i < 50; i++) workbook.setSheetCells('a', { '0:0': { rawValue: '=SEQUENCE(1,A2*50)' }, '1:0': { rawValue: String(1 + (i % 2)) } });
    expect(workbook.cells('a', 'A1:CV1')).toHaveLength(100);
  });

  it('is no limit for what a recalculation reads: more ranges than it keeps give the same', () => {
    const rows = 3000;
    const cells: Workbook['sheets'][0]['cells'] = {};
    for (let row = 0; row < rows; row++) {
      cells[`${row}:0`] = { rawValue: String(row + 1) };
      // Each a range of its own, 12 million values together
      if (row % 3 === 0) cells[`${row}:14`] = { rawValue: `=SUM(A${row + 1}:M3000)` };
    }
    const workbook = HeadlessWorkbook.load({ format: 'y11n-workbook', version: 1, sheets: [{ id: 'a', name: 'A', rows, cols: 20, cells }] });
    const sum = (from: number) => ((rows + from) * (rows - from + 1)) / 2;
    expect(['O1', 'O1501', 'O2998'].map((ref) => workbook.cell('a', ref)?.display)).toEqual([sum(1), sum(1501), sum(2998)].map(String));
  });
});

describe('the steps formulas may take', () => {
  const steps = (formulas: readonly string[], maxSteps: number) => () => HeadlessWorkbook.load(book(formulas), { maxSteps });

  it.each([
    ['ranges', ['=SUM(A2:GR1000)'], 300_000],
    ['ranges read over and over', Array.from({ length: 300 }, () => '=SUM(B1:GR1000)'), 40_000_000],
    ['calls', ['=SUM(MAP(SEQUENCE(1000),LAMBDA(x,x*x)))'], 6000],
    ['elements', ['=SUM(SEQUENCE(300,300)*2)'], 400_000],
    ['a long text', ['=REPT("a",32000)', ...Array.from({ length: 200 }, () => '=LEN(SUBSTITUTE(A1,"a","b"))')], 180_000],
    ['matrices', ['=SUM(MMULT(SEQUENCE(400,400),SEQUENCE(400,400)))'], 1_200_000],
    ['searches with wildcards', ['=MATCH("*x*",B1:B999,0)', ...Array.from({ length: 200 }, () => '=IFNA(MATCH("*x*",B1:B999,0),1)')], 150_000],
  ])('are limited for %s, the same each time', (_, formulas, most) => {
    let error: unknown;
    try {
      steps(formulas, most)();
    } catch (e) {
      error = e;
    }
    expect(error).toMatchObject({ name: 'EvalLimitError', limit: 'steps', most });
    expect(steps(formulas, most * 2)).not.toThrow();
  });

  it('are those of the workbook, not of one evaluation', () => {
    const workbook = HeadlessWorkbook.load(book(['1']), { maxSteps: 5000 });
    const work = () => workbook.evaluateWith([], { sheet: 'a', cell: 'A1' });
    expect(work).not.toThrow();
    expect(() => {
      for (let i = 0; i < 1000; i++) workbook.setSheetCells('a', { '0:0': { rawValue: '=1+1+1+1+1' } });
    }).toThrow(EvalLimitError);
  });
});
