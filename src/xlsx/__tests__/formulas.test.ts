import { describe, expect, it } from 'vitest';
import { FormulaEngine } from '../../engine/formula-engine.js';
import { type ReadNames, readFormula } from '../read/formulas.js';
import { type WriteNames, writeFormula } from '../write/formulas.js';

const known = new Set(new FormulaEngine().functionNames());
const reading: ReadNames = {
  hasFunction: (name) => known.has(name),
  isMany: (name) => name === 'Prices',
  hasName: (name) => ['Prices', 'Rate', 'Double', 'Rate_2'].includes(name),
  isGone: () => false,
  unknownIn: (name) => (name === 'Double' ? ['HIDDEN'] : []),
  isPivot: (sheet, cell) => !cell || (sheet === 'Pivots' && cell.row === 2 && cell.col === 0),
  nameFor: (name, sheet) => (name === 'Rate' && sheet === 'Data' ? 'Rate_2' : null),
  sheetFor: (name) => (name === 'Old' ? 'New name' : name === 'Gone' ? undefined : null),
};
const writing: WriteNames = {
  isCustom: (name) => name === 'MYFN',
  hasFunction: reading.hasFunction,
  isMany: (name) => name === 'Prices',
  hasName: (name) => reading.hasName(name, null),
  tableFor: (name) => ({ sales: 'Sales', r: '_R' })[name.toLowerCase()] ?? null,
  columnFor: (_, column) => (column === 'Two lines' ? 'Two\nlines' : column),
  hasSheet: () => true,
  nameFor: (name) => (name === 'Rate_2' ? 'Rate2' : null),
};
const read = (text: string, as: 'plain' | 'array' = 'plain', table?: string) => {
  const result = readFormula(text, { sheet: 'Data', as, table }, reading);
  return result.formula ?? result.reason;
};
const write = (formula: string, table?: string) => {
  const result = writeFormula(formula, writing, table);
  return result.text === null ? result.reason : `${result.array ? 'array ' : ''}${result.text}`;
};

describe('formulas both ways', () => {
  // The grid's formula, and the file's: in front of it whether it is a dynamic array formula
  it.each([
    ['=SUM(A1:B2)*2', 'SUM(A1:B2)*2'],
    ['=IFNA(XLOOKUP(A1,B:B,C:C),"")', '_xlfn.IFNA(_xlfn.XLOOKUP(A1,B:B,C:C),"")'],
    ['=SORT(FILTER(A:A,A:A>1))', 'array _xlfn._xlws.SORT(_xlfn._xlws.FILTER(A:A,A:A>1))'],
    ['=A1:A3*2', 'array A1:A3*2'],
    ['=@A1:A3*2', 'A1:A3*2'],
    ['=SUM(@A1:A3*2)', 'SUM(A1:A3*2)'],
    ['=SUM(A1:A3*2)', 'array SUM(A1:A3*2)'],
    ['=SUMPRODUCT((A1:A3="x")*LEN(B1:B3))', 'SUMPRODUCT((A1:A3="x")*LEN(B1:B3))'],
    ['=LOOKUP(2,1/(A1:A5>0),B1:B5)', 'LOOKUP(2,1/(A1:A5>0),B1:B5)'],
    ['=SUM(IF(A1:A3>1,1))', 'array SUM(IF(A1:A3>1,1))'],
    // Functions that have always taken arrays, where they do
    ['=MATCH(1,INDEX((A1:A3=2)*(B1:B3="y"),0,1),0)', 'MATCH(1,INDEX((A1:A3=2)*(B1:B3="y"),0,1),0)'],
    ['=SUM(INDEX(LEN(A1:A3),0))', 'SUM(INDEX(LEN(A1:A3),0))'],
    ['=INDEX(LINEST(B1:B3,A1:A3^{1,2}),1,1)', 'INDEX(LINEST(B1:B3,A1:A3^{1,2}),1,1)'],
    ['=SUM(INDEX(A1:C3,1,@B1:B3))', 'SUM(INDEX(A1:C3,1,B1:B3))'],
    ['=AGGREGATE(15,6,A1:A3/(B1:B3="y"),1)', '_xlfn.AGGREGATE(15,6,A1:A3/(B1:B3="y"),1)'],
    ['=AGGREGATE(14,6,A1:A3,@B1:B3)', '_xlfn.AGGREGATE(14,6,A1:A3,B1:B3)'],
    ['=AGGREGATE(9,5,A1:A3,B1:B3)', '_xlfn.AGGREGATE(9,5,A1:A3,B1:B3)'],
    ['=LOOKUP(@A1:A3,B:B,C:C)', 'LOOKUP(A1:A3,B:B,C:C)'],
    ['=SUMPRODUCT(MMULT(A1:B2*1,{1;1}))', 'SUMPRODUCT(MMULT(A1:B2*1,{1;1}))'],
    ['=T.TEST(A1:A3*1,B1:B3*1,2,@C1:C3)', '_xlfn.T.TEST(A1:A3*1,B1:B3*1,2,C1:C3)'],
    ['=FTEST(A1:A3*1,B1:B3*1)+CHISQ.TEST(A1:A3*1,B1:B3*1)', 'FTEST(A1:A3*1,B1:B3*1)+_xlfn.CHISQ.TEST(A1:A3*1,B1:B3*1)'],
    ['=FORECAST(@A1:A3,B1:B3*1,C1:C3*1)', 'FORECAST(A1:A3,B1:B3*1,C1:C3*1)'],
    ['=PROB(A1:A3*1,B1:B3*1,@C1:C3)', 'PROB(A1:A3*1,B1:B3*1,C1:C3)'],
    ['=COVARIANCE.S(A1:A3*1,B1:B3*1)', '_xlfn.COVARIANCE.S(A1:A3*1,B1:B3*1)'],
    ['=MATCH(1,(@A1:A3=2)*(@B1:B3="y"),0)', 'MATCH(1,(A1:A3=2)*(B1:B3="y"),0)'],
    ['=XLOOKUP(@A1:A3,B:B,C:C)', '_xlfn.XLOOKUP(A1:A3,B:B,C:C)'],
    ['=IF(A1,@B1:B3,@Prices)', 'IF(A1,B1:B3,Prices)'],
    ['=SUM(IF(A1,B1:B3,Prices))', 'SUM(IF(A1,B1:B3,Prices))'],
    ['=INDEX(A:A,MATCH(1,B:B,0))', 'INDEX(A:A,MATCH(1,B:B,0))'],
    ['=INDEX(A1:C3,2,3)', 'INDEX(A1:C3,2,3)'],
    ['=INDEX(A1:C3,2)', 'array INDEX(A1:C3,2)'],
    ['=@INDEX(A1:C3,B1)', 'INDEX(A1:C3,B1)'],
    ['=SUM(A1:INDEX(A:A,B1))', 'SUM(A1:INDEX(A:A,B1))'],
    ['=ROW()+ROW(A1)', 'ROW()+ROW(A1)'],
    ['=A1#', 'array _xlfn.ANCHORARRAY(A1)'],
    ['=SUM(Sheet2!A1#)+1', 'SUM(_xlfn.ANCHORARRAY(Sheet2!A1))+1'],
    ['=@A1+B1:B3', 'array _xlfn.SINGLE(A1)+B1:B3'],
    ['=@(A1:A3*2)+B1:B3', 'array _xlfn.SINGLE((A1:A3*2))+B1:B3'],
    ['=LET(x,A1:A3,total,SUM(x),x/total)', 'array _xlfn.LET(_xlpm.x,A1:A3,_xlpm.total,SUM(_xlpm.x),_xlpm.x/_xlpm.total)'],
    ['=MAP(A1:A3,LAMBDA(v,v+Double(1)))', 'array _xlfn.MAP(A1:A3,_xlfn.LAMBDA(_xlpm.v,_xlpm.v+Double(1)))'],
    ['=LET(f,LAMBDA(x,x+1),f(2))', 'array _xlfn.LET(_xlpm.f,_xlfn.LAMBDA(_xlpm.x,_xlpm.x+1),_xlpm.f(2))'],
    ['=LAMBDA(x,x+1)(2)', 'array _xlfn.LAMBDA(_xlpm.x,_xlpm.x+1)(2)'],
    ['=GROUPBY(A:A,B:B,SUM,,,-2)', 'array _xlfn.GROUPBY(A:A,B:B,_xleta.SUM,,,-2)'],
    ['=Double(2)', 'Double(2)'],
    ["='It''s'!A1&\"Sheet1!A1\"", "'It''s'!A1&\"Sheet1!A1\""],
    ['=SUM(Sales[Amount])', 'SUM(Sales[Amount])'],
    ['=ROWS(Sales)', 'ROWS(Sales[])'],
    ['=SUM(Sales[[#Headers],[a]:[b]])', 'SUM(Sales[[#Headers],[a]:[b]])'],
    ['=Sales[Amount]', 'array Sales[Amount]'],
    ['=SUM(LARGE(A1:A9,{1,2,3}))', 'SUM(LARGE(A1:A9,{1,2,3}))'],
    ['=LARGE(A1:A9,{1,2,3})', 'array LARGE(A1:A9,{1,2,3})'],
    ['=SUMIFS(A:A,B:B,"x",C:C,">"&D1)', 'SUMIFS(A:A,B:B,"x",C:C,">"&D1)'],
    ['=NEWER.THAN.US(1)', 'NEWER.THAN.US(1)'],
    ['=1:3', 'array 1:3'],
    ['=#REF!+Sheet2!#REF!', '#REF!+Sheet2!#REF!'],
  ])('%s is %s', (ours, theirs) => {
    expect(write(ours)).toBe(theirs);
    const array = theirs.startsWith('array ');
    expect(read(array ? theirs.slice(6) : theirs, array ? 'array' : 'plain')).toBe(ours);
  });

  it('knows the table a cell is in', () => {
    expect(write('=[@Price]*Sales[@[Unit price]]', 'Sales')).toBe('Sales[[#This Row],[Price]]*Sales[[#This Row],[Unit price]]');
    expect(write('=SUM([Price])', 'Sales')).toBe('SUM(Sales[Price])');
    expect(write('=[@Price]')).toBe('unsupported');
    expect(read("sales[[#This Row],[Pri'#ce]]*Other[[#This Row],[Price]]", 'plain', 'Sales')).toBe("=[@[Pri'#ce]]*Other[@Price]");
    expect(read('Sales[[#This Row],[Price]]')).toBe('=Sales[@Price]');
    expect(read('SUM(Sales[Unit\nprice])')).toBe('=SUM(Sales[Unit price])');
  });
});

describe('reading formulas', () => {
  it.each([
    ['A1:A3', '=@A1:A3'],
    ['LEN(A1:A3)', '=LEN(@A1:A3)'],
    ['TRANSPOSE(A1:B1)', '=@TRANSPOSE(A1:B1)'],
    ['LARGE(A1:A9,{1,2})', '=@(LARGE(A1:A9,{1,2}))'],
    ['Sales[Amount]*2', '=@Sales[Amount]*2'],
    ['_xlfn.SINGLE(A1:A3)', '=@A1:A3'],
    ['_xlfn.STDEV.S(A1:A3)', '=STDEV.S(A1:A3)'],
    ['[0]!Rate*2', '=Rate_2*2'],
    ["'Data'!Rate&\"[0]!\"", '=Rate_2&"[0]!"'],
    ['Rate', '=Rate_2'],
    ['Old!A1+Old!B:B', "='New name'!A1+@'New name'!B:B"],
    ['Gone!A1', 'unsupported'],
    ['[1]Sheet1!A1', 'external'],
    ["'[1]My sheet'!A1+1", 'external'],
    ["SUM('C:\\x\\[a.xlsx]b'!A1)", 'external'],
    ['SUM([2]!Prices)', 'external'],
    ['SUM(Sheet1:Sheet3!A1)', 'unsupported'],
    ["SUM('Q1:Q4'!A1)", 'unsupported'],
    ['SUM(Q1:Q4!A1)', 'unsupported'],
    ['A1:B2 B1:B3', 'unsupported'],
    ['GETPIVOTDATA("Sum",Pivots!$A$3)', 'pivot'],
    ['1+GETPIVOTDATA("Sum",Pivots!$A$3:$B$9,"a",1)', 'pivot'],
    ['GETPIVOTDATA("Sum",INDIRECT("A3"))', 'pivot'],
    ['GETPIVOTDATA("Sum",$A$3)', '=GETPIVOTDATA("Sum",$A$3)'],
    ['_xll.RTD("a")', 'external'],
    ['SUM(CUBEVALUE("a",B1))', 'external'],
    ['_xlfn.STOCKHISTORY("a",B1)', 'external'],
    ['SUM(', 'unsupported'],
    ['', 'unsupported'],
  ])('%s is %s', (text, ours) => {
    expect(read(text)).toBe(ours);
  });

  it('names the functions there are none of', () => {
    expect(readFormula('_xlfn.FUTURE(1)+NOTYET("a")+SUM(1)+Double(1)', { sheet: 'Data', as: 'plain' }, reading)).toEqual({ formula: '=FUTURE(1)+NOTYET("a")+SUM(1)+Double(1)', unknown: ['FUTURE', 'NOTYET', 'HIDDEN'] });
  });

  it('takes time in proportion to the length', () => {
    const start = Date.now();
    for (const text of ["'".repeat(8000), "'a".repeat(4000) + '!', 'a!'.repeat(4000), '('.repeat(8000), `${'IF('.repeat(200)}A1:A2${')'.repeat(200)}`, 'A1:'.repeat(2600), '[1'.repeat(4000)]) read(text);
    expect(Date.now() - start).toBeLessThan(500);
  });
});

describe('writing formulas', () => {
  it.each([
    ['=HAS(A1,"x")', 'functions'],
    ['=MYFN(A1)', 'functions'],
    ['=MAP(A1:A3,MYFN)', 'functions'],
    ['=SUM(', 'unsupported'],
    ['=SUM()', 'unsupported'],
    ['={{1;2}}', 'unsupported'],
    ['={A1,2}', 'unsupported'],
    ['={-1,"a";TRUE,#N/A}', 'array {-1,"a";TRUE,#N/A}'],
    ['=SUM (A1)', 'SUM(A1)'],
    ['=sum(a1)+rate_2', 'SUM(A1)+rate_2'],
    ['=Rate_2', 'Rate2'],
    // Sheets with names Excel takes for something else
    ["=Q1!A1+Jan2024!A1:B2+RC!A1+r1c1!$A$1+C!A:A+TRUE!A1", "array 'Q1'!A1+'Jan2024'!A1:B2+'RC'!A1+'r1c1'!$A$1+'C'!A:A+'TRUE'!A1"],
    ["=Data!A1+Crc!A1+'It''s'!1:2", "array Data!A1+Crc!A1+'It''s'!1:2"],
    ['=R[A]+SUM(R)', 'array _R[A]+SUM(_R[])'],
    ['=SUM(Sales[Two lines])', 'SUM(Sales[Two\nlines])'],
    // Texts longer than Excel reads in one piece
    [`=A1&"${'a'.repeat(255)}"`, `A1&"${'a'.repeat(255)}"`],
    [`=A1&"${'a'.repeat(254)}\u{1f600}""b"`, `A1&("${'a'.repeat(254)}"&"\u{1f600}""b")`],
    [`=LEN("${'"'.repeat(1200)}")`, `LEN(("${'"'.repeat(510)}"&"${'"'.repeat(510)}"&"${'"'.repeat(180)}"))`],
    [`=SUM({1,"${'a'.repeat(256)}"})`, 'unsupported'],
  ])('%s is %s', (ours, theirs) => {
    expect(write(ours)).toBe(theirs);
  });

  it('is an array formula when its result spills, whatever it looks like', () => {
    expect(writeFormula('=@Rate', writing, undefined, true)).toEqual({ text: '_xlfn.SINGLE(Rate)', array: true });
  });
});
