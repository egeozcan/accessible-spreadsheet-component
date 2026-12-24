// @vitest-environment node
import { describe, expect, it } from 'vitest';
import type { CellData, CellValue, SheetValidation } from '../../types.js';
import { FormulaEngine } from '../../engine/formula-engine.js';
import { engineValidationFormulas } from '../../engine/validation-cells.js';
import { resolveLocalization } from '../../i18n/messages.js';
import { isAllowed, listItems } from '../check.js';
import { ruleText } from '../words.js';

const engine = new FormulaEngine();
engine.setData(
  new Map(
    Object.entries({ '0:0': 'Pen', '1:0': 'Ink', '2:0': '', '3:0': '7', '0:1': '5', '1:1': '10', '2:1': '=1/0', '3:1': 'x', '0:2': '=A1:A4', '9:9': '1' }).map(
      ([key, rawValue]): [string, CellData] => [key, { rawValue, displayValue: '', type: 'text' }]
    )
  )
);
engine.recalculate();
const formulas = engineValidationFormulas(engine, 'Sheet1');

const C1 = { row: 0, col: 2 };
type Rule = Omit<SheetValidation, 'id' | 'ranges'>;
const full = (rule: Rule): SheetValidation => ({ id: 'r', ranges: [{ start: C1, end: { row: 9, col: 2 } }], ...rule });
const ok = (rule: Rule, value: CellValue, row = 0) => isAllowed(full(rule), { row, col: 2 }, value, formulas);
/** The values of `values` that are allowed */
const allowed = <T extends CellValue>(rule: Rule, values: T[]) => values.filter((v) => ok(rule, v));

describe('ruleText()', () => {
  it('says what length a text should have as a sentence of its language', () => {
    const said = (operator: SheetValidation['operator'], locale: string | null) => ruleText(full({ type: 'textLength', operator, formula1: '=5', formula2: '=10' }), C1, formulas, resolveLocalization(locale));
    expect([said('lessThan', null), said('between', null)]).toEqual(['Enter text with a length less than 5', 'Enter text with a length between 5 and 10']);
    expect([said('lessThan', 'tr'), said('between', 'tr')]).toEqual(['5 karakterden kısa bir metin girin', 'Uzunluğu 5 ile 10 karakter arasında olan bir metin girin']);
  });
});

describe('isAllowed()', () => {
  it('compares numbers with every operator', () => {
    const with5and10 = (operator: SheetValidation['operator']) => allowed({ type: 'decimal', operator, formula1: '=5', formula2: '=10' }, [4, 5, 7.5, 10, 11]);
    expect(with5and10(undefined)).toEqual([5, 7.5, 10]);
    expect(with5and10('between')).toEqual([5, 7.5, 10]);
    expect(with5and10('notBetween')).toEqual([4, 11]);
    expect(with5and10('equal')).toEqual([5]);
    expect(with5and10('notEqual')).toEqual([4, 7.5, 10, 11]);
    expect(with5and10('greaterThan')).toEqual([7.5, 10, 11]);
    expect(with5and10('lessThan')).toEqual([4]);
    expect(with5and10('greaterThanOrEqual')).toEqual([5, 7.5, 10, 11]);
    expect(with5and10('lessThanOrEqual')).toEqual([4, 5]);
  });

  it('wants a number for number, date and time rules, and a whole one for whole', () => {
    for (const type of ['decimal', 'date', 'time'] as const) {
      expect(allowed({ type, operator: 'greaterThan', formula1: '=0' }, [0.5, 46000, '3', true, 'x'])).toEqual([0.5, 46000]);
    }
    expect(allowed({ type: 'whole', operator: 'greaterThan', formula1: '=0' }, [1, 1.5])).toEqual([1]);
    expect(ok({ type: 'date', formula1: '=DATE(2026,1,1)', formula2: '=DATE(2026,12,31)' }, 46100)).toBe(true);
  });

  it('counts the characters of any value for textLength', () => {
    expect(allowed({ type: 'textLength', operator: 'lessThanOrEqual', formula1: '=3' }, ['abc', 'abcd', 123, 1234, true, false])).toEqual(['abc', 123]);
  });

  it('reads limits from cells, moved with the cell as references in a filled formula are', () => {
    const rule: Rule = { type: 'decimal', operator: 'lessThan', formula1: '=B1' };
    expect([ok(rule, 6, 0), ok(rule, 6, 1)]).toEqual([false, true]);
    expect(ok({ ...rule, formula1: '=$B$1' }, 6, 1)).toBe(false);
    // An error or text is no limit
    expect([ok(rule, 0, 2), ok(rule, 0, 3)]).toEqual([false, false]);
    expect(ok({ type: 'whole', operator: 'equal', formula1: '=ROW()' }, 4, 3)).toBe(true);
  });

  it('lets blank ones through, and any value while the limit is blank, unless told not to', () => {
    const rule: Rule = { type: 'decimal', operator: 'greaterThan', formula1: '=A3' };
    expect([ok(rule, null), ok(rule, ''), ok(rule, -1)]).toEqual([true, true, true]);
    const strict: Rule = { ...rule, ignoreBlank: false };
    expect([ok(strict, null), ok(strict, -1), ok(strict, 1)]).toEqual([false, false, true]);
    expect(ok({ type: 'textLength', operator: 'greaterThan', formula1: '=0', ignoreBlank: false }, null)).toBe(false);
    expect(ok({ type: 'textLength', operator: 'equal', formula1: '=0', ignoreBlank: false }, null)).toBe(true);
  });

  it('compares with the values of a list as written, numbers and percents by what they are', () => {
    const rule: Rule = { type: 'list', values: ['Yes', '10%', '5', 'TRUE', '2026-01-05'] };
    expect(allowed(rule, ['Yes', 'yes', 0.1, 5, '5', true, false, 46027, 'TRUE'])).toEqual(['Yes', 0.1, 5, '5', true, 46027, 'TRUE']);
    expect(ok({ ...rule, ignoreBlank: false }, null)).toBe(false);
  });

  it('compares with the cells of a list ignoring case, blank ones left out', () => {
    const rule: Rule = { type: 'list', formula1: '=$A$1:$A$4' };
    expect(allowed(rule, ['pen', 'INK', 7, '7', 'x', 0])).toEqual(['pen', 'INK', 7]);
    expect(listItems(full(rule), C1, formulas)).toEqual(['Pen', 'Ink', 7]);
    // A blank source lets everything through, one that is an error nothing
    expect([ok({ type: 'list', formula1: '=$A$3' }, 'x'), ok({ type: 'list', formula1: '=$A$3', ignoreBlank: false }, 'x')]).toEqual([true, false]);
    expect(ok({ type: 'list', formula1: '=NoSuchName' }, 'x')).toBe(false);
    expect(listItems(full({ type: 'list', formula1: '=NoSuchName' }), C1, formulas)).toBeNull();
  });

  it('wants every value of a cell with several to be allowed', () => {
    const list = (...values: string[]): CellValue => ({ rows: values.length, cols: 1, values });
    const rule: Rule = { type: 'list', values: ['a', 'b'] };
    expect([ok(rule, list('a', 'b')), ok(rule, list('a', 'c'))]).toEqual([true, false]);
  });

  it('asks a formula for custom rules', () => {
    const custom = (formula1: string, extra: Partial<Rule> = {}, row = 0) => ok({ type: 'custom', formula1, ...extra }, 'v', row);
    expect(custom('=B1>7')).toBe(false);
    expect(custom('=B1>7', {}, 1)).toBe(true);
    expect([custom('=1'), custom('=0'), custom('="TRUE"'), custom('=1/0')]).toEqual([true, false, false, false]);
    expect([custom('=A3'), custom('=A3', { ignoreBlank: false })]).toEqual([true, false]);
  });

  it('refuses errors, but not where anything goes', () => {
    expect(ok({ type: 'textLength', operator: 'greaterThan', formula1: '=0' }, { error: '#N/A' })).toBe(false);
    expect(ok({ type: 'any' }, { error: '#N/A' })).toBe(true);
  });
});
