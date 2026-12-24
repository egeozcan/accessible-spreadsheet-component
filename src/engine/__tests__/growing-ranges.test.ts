/** `=SUM(A$1:A2)` filled down: each range starts from the one before, and criteria share an index. They give what each gives alone. */
import fc from 'fast-check';
import { describe, expect, it } from 'vitest';
import { FormulaEngine, type GridData } from '../../engine.js';

const ROWS = 90;
const cell = (rawValue: string) => ({ rawValue, displayValue: '', type: 'text' as const });
const value = fc.constantFrom('', '1', '2', '02', '="2"', 'a', 'A', 'ab', 'TRUE', '="TRUE"', '=1/0', '=B1+1', '=""', '-1', '1.5', '0.1', '1e16', '-0.3', '=SEQUENCE(2)', '={{1;2}}');
const CRITERIA = ['"a"', '2', '"2"', '"="', '""', '"<>"', '"<>a"', '">1"', '"a*"', 'TRUE', '"TRUE"', 'A5', '1.5'];
const formulas = (criterion: string, row: number) => [
  `SUM(A$1:A${row})`, `AVERAGE(A$1:A${row})`, `COUNT(A$1:A${row})`, `MIN(A$1:A${row})`, `MAX(A$1:A${row})`, `COUNTA(A$1:B${row})`, `COUNTIF(A$1:A${row},${criterion})`, `COUNTIFS(A$1:A${row},${criterion},B$1:B${row},">0")`, `SUMIF(A$1:A${row},${criterion},B$1:B${row})`,
];

describe('ranges that grow from one start', () => {
  it('give what each of them gives alone, also after a change', () => {
    fc.assert(
      fc.property(fc.array(value, { minLength: ROWS, maxLength: ROWS }), fc.constantFrom(...CRITERIA), fc.nat(ROWS - 1), value, fc.boolean(), (column, criterion, at, other, upwards) => {
        // A criterion with several values gives several results, which spill
        if (criterion === 'A5') [column, other] = [column.map((v) => (v === '={{1;2}}' ? '' : v)), other === '={{1;2}}' ? '' : other];
        const data: GridData = new Map();
        column.forEach((raw, row) => {
          if (raw) data.set(`${row}:0`, cell(raw));
          data.set(`${row}:1`, cell(String((row * 7) % 5)));
        });
        const made = Array.from({ length: ROWS }, (_, row) => formulas(criterion, upwards ? ROWS - row : row + 1));
        made.forEach((list, row) => list.forEach((f, i) => data.set(`${row}:${3 + i}`, cell(`=${f}`))));
        const engine = new FormulaEngine();
        engine.setData(data);
        engine.recalculate();
        const check = () => {
          const alone = new FormulaEngine();
          alone.setData(new Map([...data].filter(([key]) => Number(key.split(':')[1]) < 2)));
          alone.recalculate();
          // Every eleventh row: all of them would take long
          for (let row = 0; row < ROWS; row += 11) made[row].forEach((f, i) => expect([f, data.get(`${row}:${3 + i}`)!.displayValue]).toEqual([f, alone.evaluate(`=${f}`).displayValue]));
        };
        check();
        data.set(`${at}:0`, cell(other));
        engine.recalculateAffected([`${at}:0`]);
        check();
      }),
      { numRuns: 40 }
    );
  });
});
