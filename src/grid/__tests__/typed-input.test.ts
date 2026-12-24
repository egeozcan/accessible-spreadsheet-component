import { describe, expect, it } from 'vitest';
import { TR_TR } from '../../locale/locale.js';
import type { CellData, NumberFormatOptions } from '../../types.js';
import { type InputCell, editText, readTyped } from '../typed-input.js';
import { prepareRules } from '../validation.js';

const cell = (rawValue: string, type: CellData['type'] = 'text', numberFormat?: NumberFormatOptions, displayValue = rawValue): CellData => ({
  rawValue,
  displayValue,
  type,
  ...(numberFormat && { format: { numberFormat } }),
});
const into = (rest: Partial<InputCell> = {}): InputCell => ({
  cell: undefined,
  rule: null,
  locale: null,
  rawInput: false,
  shownText: () => rest.cell?.displayValue ?? '',
  ...rest,
});
const read = (value: string, rest: Partial<InputCell> = {}, asList = false, above = '') =>
  readTyped(value, { ...into(rest), asList, above: () => above });

describe('readTyped', () => {
  it('reads formatted numbers, and keeps a format of the same type', () => {
    expect(read('15%')).toMatchObject({ value: '0.15', format: { numberFormat: { type: 'percent' } } });
    expect(read('15%', { rawInput: true })).toEqual({ value: '15%' });
    expect(read('20%', { cell: cell('0.1', 'number', { type: 'percent' }) })).toEqual({ value: '0.2' });
    expect(read('13', { cell: cell('0.1', 'number', { type: 'percent' }) })).toEqual({ value: '0.13' });
    expect(read('hello')).toEqual({ value: 'hello' });
  });

  it('makes a list when asked, or right below one', () => {
    expect(read('Ann, Bob')).toEqual({ value: 'Ann, Bob' });
    expect(read('Ann, Bob', {}, true)).toEqual({ value: '={{"Ann";"Bob"}}' });
    expect(read('Ann, Bob', {}, false, '={{"Cy";"Di"}}')).toEqual({ value: '={{"Ann";"Bob"}}' });
    expect(read('Ann, Bob', { rawInput: true }, false, '={{"Cy";"Di"}}')).toEqual({ value: 'Ann, Bob' });
  });

  it("reads the locale's numbers and formulas, and says what is wrong with one", () => {
    expect(read('1,5', { locale: TR_TR })).toEqual({ value: '1.5' });
    expect(read('=SUM(A1;1,5)', { locale: TR_TR })).toEqual({ value: '=SUM(A1,1.5)' });
    expect(read('=SUM(A1,B1)', { locale: TR_TR }).problem).toBe('strayDecimalSeparator');
  });

  it('keeps a choice as exactly its label', () => {
    const [rule] = prepareRules([
      { type: 'list', sheet: 's', range: { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }, values: ['1', 'Yes'] },
    ]);
    const { value } = read('1', { rule });
    expect(value).not.toBe('1');
    expect(editText(into({ rule, cell: cell(value) }))).toBe('1');
  });
});

describe('editText', () => {
  it('gives formatted numbers as displayed, lists as their items, the rest as stored', () => {
    expect(editText(into())).toBe('');
    expect(editText(into({ cell: cell('0.15', 'number', { type: 'percent' }, '15%') }))).toBe('15%');
    expect(editText(into({ cell: cell('0.15', 'number', { type: 'percent' }, '15%'), rawInput: true }))).toBe('0.15');
    // Rounded on display: it would not read back as the same number
    expect(editText(into({ cell: cell('0.1523', 'number', { type: 'percent' }, '15%') }))).toBe('0.1523');
    expect(editText(into({ cell: cell('={{"Ann";"Bob"}}') }))).toBe('Ann, Bob');
    expect(editText(into({ cell: cell('=A1', 'number', { type: 'percent' }, '15%') }))).toBe('=A1');
  });

  it("writes them the locale's way", () => {
    expect(editText(into({ cell: cell('1.5', 'number'), locale: TR_TR }))).toBe('1,5');
    expect(editText(into({ cell: cell('=SUM(A1,1.5)'), locale: TR_TR }))).toBe('=SUM(A1;1,5)');
    // A formula that only keeps text from reading as a number is edited as the text
    expect(editText(into({ cell: cell('="1.5"'), locale: TR_TR }))).toBe('1.5');
  });

  it('reads back what it gave', () => {
    for (const locale of [null, TR_TR]) {
      for (const c of [cell('1.5', 'number'), cell('=SUM(A1,1.5)'), cell('={{"Ann";"Bob"}}'), cell('x')]) {
        const list = c.rawValue.startsWith('={{');
        expect(read(editText(into({ cell: c, locale })), { cell: c, locale }, list).value).toBe(c.rawValue);
      }
    }
  });
});
