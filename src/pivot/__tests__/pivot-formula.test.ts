import { describe, expect, it } from 'vitest';
import fc from 'fast-check';
import { isPivotFormula, readPivot, writePivot } from '../formula.js';
import { PIVOT_PERIODS, PIVOT_SHARES, PIVOT_SUMMARIES, PIVOT_TOTALS, type PivotModel, type PivotSource, normalizePivot, pivotProblem } from '../model.js';
import { rangeSource, sourceFinder, tableSource } from '../source.js';

const COLUMNS = ['Region', 'Sold on', 'Unit [price]', "Buyer's #", 'Amount'];
const TABLE = tableSource('Sales', COLUMNS);
const RANGE = rangeSource('My data', { start: { row: 1, col: 1 }, end: { row: 9, col: 5 } }, COLUMNS);
const find = sourceFinder({
  table: (name) => (name.toLowerCase() === 'sales' ? { name: 'Sales', columns: COLUMNS } : null),
  text: (sheet, row, col) => (sheet === 'My data' ? ((row === 1 && COLUMNS[col - 1]) || '') : undefined),
});

const field = fc.constantFrom(...COLUMNS);
const caption = fc.option(fc.string({ minLength: 1, maxLength: 8 }), { nil: undefined });
const grouping = fc.option(
  fc.oneof(fc.constantFrom(...PIVOT_PERIODS), fc.record({ size: fc.constantFrom(0.25, 1, 100, 1e6) })),
  { nil: undefined }
);
const fields = (minLength: number) => fc.array(fc.record({ field, by: grouping, caption, descending: fc.boolean() }), { minLength, maxLength: 3 });
const item = fc.oneof(fc.string({ maxLength: 6 }), fc.integer(), fc.double({ noNaN: true, noDefaultInfinity: true }).map((v) => v + 0 || 0), fc.boolean());
const filter = fc
  .record({ field, items: fc.array(item, { maxLength: 4 }), blanks: fc.boolean(), exclude: fc.boolean() })
  .filter((f) => f.exclude || f.blanks || f.items.length > 0);
const model = fc
  .record({
    rows: fields(1),
    columns: fields(0),
    values: fc.array(fc.record({ field, summary: fc.constantFrom(...PIVOT_SUMMARIES), caption }), { minLength: 1, maxLength: 3 }),
    filters: fc.array(filter, { maxLength: 3 }),
    rowTotals: fc.constantFrom(...PIVOT_TOTALS),
    columnTotals: fc.constantFrom(...PIVOT_TOTALS),
    rowSort: fc.option(fc.record({ value: fc.nat(2), descending: fc.boolean() }), { nil: undefined }),
    columnSort: fc.option(fc.record({ value: fc.nat(2), descending: fc.boolean() }), { nil: undefined }),
    shareOf: fc.constantFrom(...PIVOT_SHARES),
  })
  .map((m): PivotModel => {
    const within = (sort: typeof m.rowSort) => sort && { ...sort, value: sort.value % m.values.length };
    return { ...m, source: '', rowSort: within(m.rowSort), columnSort: within(m.columnSort) };
  });

describe('a pivot table as a formula', () => {
  for (const [kind, source] of [['a table', TABLE], ['a range', RANGE]] as Array<[string, PivotSource]>) {
    it(`reads back every model it writes, over ${kind}`, () => {
      fc.assert(
        fc.property(model, (m) => {
          expect(pivotProblem(m, source)).toBeNull();
          const formula = writePivot(m, source);
          expect(isPivotFormula(formula)).toBe(true);
          expect(readPivot(formula, find)?.model).toEqual(normalizePivot(m, source));
        }),
        { numRuns: 500 }
      );
    });
  }

  it('writes formulas as a person would', () => {
    const sums: PivotModel = { source: 'Sales', rows: [{ field: 'region' }], values: [{ field: 'Amount', summary: 'sum', caption: 'Sum of Amount' }] };
    expect(writePivot(sums, TABLE)).toBe('=GROUPBY(Sales[[#Headers],[#Data],[Region]],VSTACK("Sum of Amount",Sales[Amount]),SUM,3,1)');
    expect(
      writePivot(
        {
          ...sums,
          columns: [{ field: 'Sold on', by: 'year', caption: 'Year', descending: true }],
          values: [...sums.values, { field: 'Amount', summary: 'shareOfSum', caption: 'Share' }],
          filters: [{ field: 'Region', items: ['North', 'South'], blanks: true, exclude: true }],
          rowTotals: 'none',
          rowSort: { value: 0, descending: true },
          shareOf: 'row',
        },
        RANGE
      )
    ).toBe(
      "=PIVOTBY('My data'!$B$2:$B$10,VSTACK(\"Year\",IF(ISBLANK('My data'!$C$3:$C$10),\"\",YEAR('My data'!$C$3:$C$10))),HSTACK(VSTACK(\"Sum of Amount\",'My data'!$F$3:$F$10)," +
        "VSTACK(\"Share\",'My data'!$F$3:$F$10)),HSTACK(SUM,PERCENTOF),3,0,-2,1,-1," +
        "VSTACK(TRUE,NOT(ISNUMBER(XMATCH('My data'!$B$3:$B$10,{\"North\";\"South\"}))+ISBLANK('My data'!$B$3:$B$10))),1)"
    );
  });

  it('does not take a formula it would write differently for one of its own', () => {
    const own = '=GROUPBY(Sales[[#Headers],[#Data],[Region]],VSTACK("Sum",Sales[Amount]),SUM,3,1)';
    expect(readPivot(own, find)).not.toBeNull();
    expect(readPivot(own.replace(/,/g, ', ').replace('Sales', 'SALES'), find)).not.toBeNull();
    for (const [a, b] of [
      ['SUM,3', 'SUM,2'], ['SUM,3,1', 'SUM'], ['SUM', 'LAMBDA(x,SUM(x))'], [',1)', ',5)'], ['Sales[Amount]', 'Sales[Amount]*2'],
      ['Sales[Amount]', 'Other[Amount]'], ['Sales[Amount]', 'Sales[Nothing]'], ['Sales[Amount]', 'A2:A9'], [',1)', ',1,{1,2})'], [')', ')+1'],
    ]) {
      const changed = b === ')+1' ? `${own}+1` : own.replace(a, b);
      expect(readPivot(changed, find), changed).toBeNull();
    }
    expect(isPivotFormula('=SUM(GROUPBY(A1:A2,B1:B2,SUM))')).toBe(false);
    expect(isPivotFormula('=GROUPBY(')).toBe(false);
  });

  it('says what a model lacks', () => {
    const m: PivotModel = { source: 'Sales', rows: [{ field: 'Region' }], values: [{ field: 'Amount', summary: 'sum' }] };
    expect(pivotProblem(m, TABLE)).toBeNull();
    expect(pivotProblem({ ...m, rows: [] }, TABLE)).toEqual({ problem: 'noRows' });
    expect(pivotProblem({ ...m, values: [] }, TABLE)).toEqual({ problem: 'noValues' });
    expect(pivotProblem({ ...m, columns: [{ field: 'Nope' }] }, TABLE)).toEqual({ problem: 'unknownField', field: 'Nope' });
    expect(pivotProblem({ ...m, rows: [{ field: 'Amount', by: { size: 0 } }] }, TABLE)).toEqual({ problem: 'badSize' });
    expect(pivotProblem({ ...m, rowSort: { value: 1 } }, TABLE)).toEqual({ problem: 'badSort' });
    expect(pivotProblem({ ...m, filters: [{ field: 'Region', items: [] }] }, TABLE)).toEqual({ problem: 'nothingKept' });
  });
});
