/** What Excel takes as arguments, compared with what the engine says of itself. */
import { describe, expect, it } from 'vitest';
import { FormulaEngine } from '../../engine/formula-engine.js';
import { registerPureBuiltins } from '../../engine/functions.js';
import { arityOf } from '../write/signatures.js';
import { type WriteNames, writeFormula } from '../write/formulas.js';
import { readXlsx, writeXlsx } from '../../xlsx.js';
import type { Workbook } from '../../engine/workbook.js';

const known = new Set(new FormulaEngine().functionNames());
const names: WriteNames = {
  isCustom: (name) => name === 'MYFN',
  hasFunction: (name) => known.has(name),
  isMany: () => false,
  hasName: (name) => name === 'Prices',
  tableFor: (name) => (name === 'Sales' ? name : null),
  columnFor: (_, column) => column,
  hasSheet: () => true,
  nameFor: () => null,
};
const isWritten = (formula: string) => writeFormula(formula, names).text !== null;

describe('the arguments of functions', () => {
  it('are known for every function there is', () => {
    // Not in Excel, or no function in a file
    const own = ['FLATTEN', 'HAS', 'HASALL', 'HASANY', 'TABLE'];
    expect([...known].filter((name) => arityOf(name) === undefined).sort()).toEqual(own);
  });

  it('are as many as the engine takes, where it says so', () => {
    const differ: string[] = [];
    registerPureBuiltins(
      {
        def: (name, _kinds, _run, options) => {
          const arity = arityOf(name);
          if (!options?.arity || !arity) return;
          const [min, max] = options.arity;
          if (min !== arity.min || (max !== arity.max && max < 254)) differ.push(`${name} ${min}-${max}, in Excel ${arity.min}-${arity.max}`);
        },
        agg: (name) => void (arityOf(name)?.min !== 1 && differ.push(name)),
      },
      () => 0
    );
    // The engine lets the size be left out
    expect(differ).toEqual(['EXPAND 1-4, in Excel 2-4']);
  });

  it.each([
    '=IF(1,2,3,4)', '=IF(1)', '=ROUND(1)', '=LEN("a","b")', '=VLOOKUP(1,A1:B2)', '=DATE(1,2)', '=PI(3)', '=SUM()', '=IFS(1,2,3)', '=COUNTIFS(A1:A3,1,B1:B3)', '=SUMIFS(A1:A3,B1:B3)', '=LET(a,1)',
    '=1+IF(TRUE,LEN(),2)', '=HYPERLINK()', '=TRUE(1)', '=GROUPBY(A1:A3,B1:B3)',
    // Values where Excel wants cells
    '=COUNTIF({1,2},1)', '=COUNTIF(5,1)', '=COUNTIF("a",1)', '=COUNTIF(A1:A3*2,1)', '=COUNTIF((A1:A3*2),1)', '=COUNTIF(A1%,1)', '=COUNTIF(-A1,1)', '=COUNTIF(UNIQUE(A1:A3),1)', '=SUMIF(A1:A3,1,{1;2;3})', '=SUMIFS(A1:A3,LEFT(B1:B3,1),"a")',
    '=COUNTIFS(A1:A3,1,{1;2;3},1)', '=COUNTBLANK("")', '=RANK(1,{1,2})', '=SUBTOTAL(9,A1:A3,{1,2})', '=SUBTOTAL(9,SORT(A1:A3))', '=OFFSET({1,2},0,0)', '=ROW({1,2})', '=MAXIFS({1,2},A1:B1,1)', '=COUNTIF(#N/A,1)',
  ])('%s is not written', (formula) => {
    expect(isWritten(formula)).toBe(false);
  });

  it.each([
    '=IF(1,2)', '=IF(1,,3)', '=PI()', '=ROW()', '=IFS(1,2,3,4)', '=ROUND(1,)', '=SWITCH(1,1,2,3)', '=SEQUENCE(3)', '=RANDARRAY()', '=NOTKNOWN(1,2,3)',
    '=COUNTIF(A1:A3,{1,2})', '=COUNTIF((A1:A3),1)', '=COUNTIF(A1:INDEX(A:A,3),1)', '=COUNTIF(OFFSET(A1,0,0,3),1)', '=COUNTIF(IF(A1,B1:B3,C1:C3),1)', '=COUNTIF(Prices,1)', '=COUNTIF(Sales[Price],1)', '=COUNTIF(A1#,1)', '=COUNTIF(@A1:A3,1)',
    '=COUNTIF(#REF!,1)', '=SUMIF(A1:A3,1)', '=SUMIFS(A1:A3,B1:B3,LEFT(C1,1))', '=RANK({1,2},A1:A3)', '=SUBTOTAL({9,1},A1:A3)', '=LET(x,UNIQUE(A1:A3),COUNTIF(x,1))', '=LAMBDA(len,len(1,2))(LAMBDA(a,b,a+b))',
  ])('%s is', (formula) => {
    expect(isWritten(formula)).toBe(true);
  });

  it('leave a value in the file and an entry in the report where they do not fit', async () => {
    const cells = Object.fromEntries(['=IF(1)', '=ROUND(2.4)', '=COUNTIF({1,2},1)', '=IF(1,2)'].map((rawValue, row) => [`${row}:0`, { rawValue }]));
    const { bytes, report } = await writeXlsx({ format: 'y11n-workbook', version: 1, sheets: [{ id: 'a', name: 'A', rows: 9, cols: 9, cells }] } as Workbook);
    expect(report.map((e) => [e.code, e.cells])).toEqual([['unsupported-formulas', ['A1:A3']]]);
    const { cells: read } = (await readXlsx(bytes)).workbook.sheets[0];
    expect(Object.values(read).map((c) => c.rawValue).slice(1)).toEqual(['2', '1', '=IF(1,2)']);
  });
});
