// @vitest-environment node
import { describe, expect, it } from 'vitest';
import type { CellData, SheetValidation } from '../../types.js';
import { refToCoord } from '../../types.js';
import { FormulaEngine } from '../formula-engine.js';
import { brokenRules } from '../validation-cells.js';

function engineOf(cells: Record<string, string>): FormulaEngine {
  const engine = new FormulaEngine();
  engine.setData(new Map(Object.entries(cells).map(([key, rawValue]): [string, CellData] => [key, { rawValue, displayValue: '', type: 'text' }])));
  engine.recalculate();
  return engine;
}
const rule = (id: string, range: [string, string], rest: Omit<SheetValidation, 'id' | 'ranges'>): SheetValidation => ({
  id,
  ranges: [{ start: refToCoord(range[0]), end: refToCoord(range[1]) }],
  ...rest,
});

describe('brokenRules()', () => {
  const engine = engineOf({ '0:0': '1', '1:0': '2', '0:1': '=A1*10', '5:5': 'x' });
  const broken = (rules: SheetValidation[], cells: Record<string, string>) =>
    [...brokenRules(engine, 'Sheet1', rules, Object.entries(cells).map(([key, rawValue]) => ({ key, rawValue })))].map(([key, r]) => [key, r.id]);

  it('judges formulas by their results, with all the values in place', () => {
    const rules = [rule('a', ['C1', 'C9'], { type: 'decimal', operator: 'lessThan', formula1: '=50' })];
    expect(broken(rules, { '0:2': '=B1', '0:0': '4' })).toEqual([]);
    // C1 is 60 once A1 is 6
    expect(broken(rules, { '0:2': '=B1', '0:0': '6' })).toEqual([['0:2', 'a']]);
    expect(broken(rules, { '0:2': '=1/0', '1:2': '70', '2:2': '7', '0:3': '70' })).toEqual([['0:2', 'a'], ['1:2', 'a']]);
  });

  it('gives a rule its own cell as it would be', () => {
    const unique = [rule('u', ['A1', 'A9'], { type: 'custom', formula1: '=COUNTIF($A$1:$A$9,A1)=1' })];
    expect(broken(unique, { '2:0': '3' })).toEqual([]);
    expect(broken(unique, { '2:0': '2' })).toEqual([['2:0', 'u']]);
    expect(broken(unique, { '2:0': '7', '3:0': '7' })).toEqual([['2:0', 'u'], ['3:0', 'u']]);
  });

  it('changes nothing', () => {
    broken([rule('a', ['A1', 'A9'], { type: 'custom', formula1: '=A1>100' })], { '0:0': '5' });
    expect([engine.cellValue('0:0'), engine.cellValue('0:1')]).toEqual([1, 10]);
  });

  it('is quick for many values of a constant rule', () => {
    const cells = Object.fromEntries(Array.from({ length: 20_000 }, (_, i) => [`${i}:7`, String(i % 11)]));
    const started = Date.now();
    expect(broken([rule('n', ['H1', 'H20000'], { type: 'whole', formula1: '=0', formula2: '=9' })], cells)).toHaveLength(1818);
    expect(Date.now() - started).toBeLessThan(2000);
  });
});
