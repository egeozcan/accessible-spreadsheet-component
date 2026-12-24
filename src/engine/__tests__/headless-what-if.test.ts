// @vitest-environment node
/** What-if in a workbook without a grid: data tables stored, moved and computed, and questions asked of it. */
import { describe, expect, it } from 'vitest';
import { applyOperations } from '../../collab/apply.js';
import { type Operation, isSequenced } from '../../collab/operations.js';
import { EvalTimeoutError } from '../formula-engine.js';
import { HeadlessWorkbook } from '../headless.js';
import { type Workbook, parseWorkbook } from '../workbook.js';
import { refToKey } from './what-if-helpers.js';

const cells = (entries: Record<string, string>) => Object.fromEntries(Object.entries(entries).map(([ref, rawValue]) => [refToKey(ref), { rawValue }]));

/** A loan on one sheet, with a data table of payments by rate and years; a second sheet reads the payment. */
const BOOK: Workbook = {
  format: 'y11n-workbook',
  version: 1,
  sheets: [
    {
      id: 'loan',
      name: 'Loan',
      rows: 20,
      cols: 8,
      cells: cells({
        A1: 'Rate', B1: '10', A2: 'Years', B2: '4', A3: 'Amount', B3: '100', A4: 'Payment', B4: '=B3*(1+B1/100)/B2',
        D4: '=B4', E4: '1', F4: '2', D5: '100', D6: '200', E5: '=TABLE(B2,B3)', H1: '=SUM(E5#)',
      }),
    },
    { id: 'report', name: 'Report', rows: 5, cols: 3, cells: cells({ A1: '=Loan!B4*12', A2: 'text', A3: '=IF(Loan!B1>5,"high","low")' }) },
  ],
};

const shown = (book: HeadlessWorkbook, range: string) => book.cells('loan', range).map((c) => c.display);
const act = (...ops: Operation[]) => applyOperations(BOOK, { id: 't:1', source: 'user', sequenced: ops.some(isSequenced), ops, applied: true });

describe('a stored data table', () => {
  it('is computed after loading, and stored as its formula alone', () => {
    const stored = parseWorkbook(JSON.parse(JSON.stringify(BOOK)));
    expect(stored).toEqual(BOOK);
    const book = HeadlessWorkbook.load(stored);
    expect(shown(book, 'E5:F6')).toEqual(['110', '55', '220', '110']);
    expect(book.cell('loan', 'E5')).toMatchObject({ raw: '=TABLE(B2,B3)', spill: { rows: 2, cols: 2 } });
    expect(book.cell('loan', 'F6')).toMatchObject({ raw: '', spilledFrom: refToKey('E5') });
    expect(book.cell('loan', 'H1')!.value).toBeCloseTo(495, 9);
  });

  it.each<[string, Operation, string, string]>([
    ['rows above its inputs', { type: 'structure', sheet: 'loan', axis: 'row', kind: 'insert', index: 1, count: 2 }, 'E7', '=TABLE(B4,B5)'],
    ['a column before it', { type: 'structure', sheet: 'loan', axis: 'col', kind: 'insert', index: 2, count: 1 }, 'F5', '=TABLE(B2,B3)'],
    ['a column before its inputs', { type: 'structure', sheet: 'loan', axis: 'col', kind: 'insert', index: 0, count: 1 }, 'F5', '=TABLE(C2,C3)'],
  ])('moves with %s', (_, op, cell, formula) => {
    const book = HeadlessWorkbook.load(act(op));
    expect(book.cell('loan', cell)).toMatchObject({ raw: formula, spill: { rows: 2, cols: 2 }, display: '110' });
  });

  it('is #REF! when its input is deleted', () => {
    const book = HeadlessWorkbook.load(act({ type: 'structure', sheet: 'loan', axis: 'row', kind: 'delete', index: 1, count: 1 }));
    expect(book.cell('loan', 'E4')).toMatchObject({ raw: '=TABLE(#REF!,B2)', error: '#REF!' });
  });
});

describe('asking a workbook', () => {
  const payment = { sheet: 'loan', cell: 'B4' };

  it('what cells would give', () => {
    const book = HeadlessWorkbook.load(BOOK);
    const before = book.render();
    expect(book.evaluateWith([{ sheet: 'loan', cell: 'B2', value: 11 }], payment)).toBeCloseTo(10, 12);
    expect(book.evaluateWith([{ sheet: 'loan', cell: '0:1', rawValue: '=1+1' }], [{ sheet: 'report', cell: 'A3' }, { sheet: 'loan', cell: 'E5' }])).toEqual(['low', 102]);
    expect(book.render()).toEqual(before);
    expect(() => book.evaluateWith([], { sheet: 'gone', cell: 'A1' })).toThrow('evaluateWith: there is no sheet with the id "gone"');
    expect(() => book.evaluateWith([{ sheet: 'loan', cell: 'B', value: 1 }], payment)).toThrow('evaluateWith: "B" is neither');
  });

  it('for the number that gives a result', () => {
    const book = HeadlessWorkbook.load(BOOK);
    const before = book.render();
    expect(book.goalSeek({ cell: payment, goal: 55, changing: { sheet: 'loan', cell: 'B3' } })).toMatchObject({ found: true, x: 200 });
    // Across sheets, not a straight line, and through the data table
    const years = book.goalSeek({ cell: { sheet: 'report', cell: 'A1' }, goal: 100, changing: { sheet: 'loan', cell: 'B2' } });
    expect(years.found).toBe(true);
    expect(years.x).toBeCloseTo(13.2, 6);
    expect(book.goalSeek({ cell: { sheet: 'loan', cell: 'H1' }, goal: 450, changing: { sheet: 'loan', cell: 'B1' } })).toMatchObject({ found: true, x: 0 });
    expect(book.goalSeek({ cell: { sheet: 'report', cell: 'A3' }, goal: 1, changing: { sheet: 'loan', cell: 'B1' }, maxSteps: 5 })).toEqual({ found: false, x: 10, value: null, steps: 5 });
    expect(book.render()).toEqual(before);
  });

  it('and says why it can not', () => {
    const book = HeadlessWorkbook.load(BOOK);
    const seek = (cell: string, changing: string) => () => book.goalSeek({ cell: { sheet: 'loan', cell }, goal: 1, changing: { sheet: 'loan', cell: changing } });
    expect(seek('B3', 'B1')).toThrow('must have a formula');
    expect(seek('B4', 'D4')).toThrow('must not be computed by a formula');
    expect(seek('B4', 'F6')).toThrow('must not be computed by a formula');
    expect(seek('B4', 'A1')).toThrow('must hold a number or nothing');
    // A blank cell starts at 0
    expect(seek('B4', 'C9')()).toMatchObject({ found: false, x: 0 });
  });

  it('stops at the deadline', () => {
    const book = HeadlessWorkbook.load(BOOK, { deadline: Date.now() + 60 });
    const until = Date.now() + 80;
    while (Date.now() < until);
    expect(() => book.goalSeek({ cell: { sheet: 'loan', cell: 'H1' }, goal: 1e300, changing: { sheet: 'loan', cell: 'B1' } })).toThrow(EvalTimeoutError);
  });
});
