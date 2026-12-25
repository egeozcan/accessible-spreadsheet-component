import { describe, expect, it } from 'vitest';
import * as fc from 'fast-check';
import { TR_TR } from '../../locale/locale.js';
import { type NumberFormatOptions, formatNumber } from '../../types.js';
import { builtinFormatCode, builtinFormatId } from '../builtin.js';
import { parseFormatCode } from '../code.js';
import { changeCodeDecimals } from '../decimals.js';
import { editingFormat, formatCodeOf, numberFormatKind, optionsForCode } from '../options.js';

describe('formatCodeOf', () => {
  it.each<[NumberFormatOptions | undefined, string]>([
    [undefined, 'General'],
    [{ type: 'number' }, '#,##0.00'],
    [{ type: 'number', decimals: 0, thousandsSep: false }, '0'],
    [{ type: 'percent', decimals: 1 }, '0.0%'],
    [{ type: 'scientific' }, '0.00E+00'],
    [{ type: 'currency' }, '$#,##0.00'],
    [{ type: 'currency', currencySymbol: '€', decimals: 0 }, '[$€]#,##0'],
    [{ type: 'currency', currencySymbol: 'A-B ' }, '"A"-"B" #,##0.00'],
    [{ type: 'date' }, 'yyyy-mm-dd'],
    [{ type: 'date', datePattern: 'DD.MM.YYYY HH:mm' }, 'dd.mm.yyyy hh:mm'],
    [{ type: 'date', datePattern: 'D de M "x"' }, 'd "de" m \\""x"\\"'],
    [{ type: 'custom', code: '0.0"x"' }, '0.0"x"'],
  ])('%j is %s', (options, code) => {
    expect(formatCodeOf(options)).toBe(code);
    expect(parseFormatCode(code)).not.toBeNull();
  });

  it('shows what the simple type shows', () => {
    const options = fc.oneof(
      fc.record({ type: fc.constantFrom('number' as const, 'percent' as const), decimals: fc.integer({ min: 0, max: 6 }), thousandsSep: fc.boolean() }),
      fc.record({ type: fc.constant('currency' as const), decimals: fc.integer({ min: 0, max: 6 }), currencySymbol: fc.constantFrom('$', '€', 'kr ', 'A]-') })
    );
    fc.assert(
      fc.property(options, fc.integer({ min: 0, max: 1e9 }), fc.constantFrom(1, 1000, 1e6, 1e-9), (o, n, size) => {
        const code = formatCodeOf(o);
        expect(formatNumber(n / size, { type: 'custom', code })).toBe(formatNumber(n / size, o));
      })
    );
  });

  it('is rounded as Excel does: 15 digits, half away from zero', () => {
    const number = (value: number, decimals: number, type: NumberFormatOptions['type'] = 'number') => formatNumber(value, { type, decimals });
    expect(number(1.005, 2)).toBe('1.01');
    expect(number(-1.005, 2)).toBe('-1.01');
    expect(number(0.5, 0)).toBe('1');
    expect(number(2.5, 0)).toBe('3');
    expect(number(1.0049999999999999, 2)).toBe('1.01');
    expect(number(0.1, 20)).toBe('0.10000000000000000000');
    expect(number(1e21, 0)).toBe('1,000,000,000,000,000,000,000');
    expect(number(-0.004, 2)).toBe('0.00');
    expect(number(0.00285, 1, 'percent')).toBe('0.3%');
    expect(number(0.10005, 2, 'percent')).toBe('10.01%');
    expect(number(1.005, 2, 'currency')).toBe('$1.01');
    expect(number(1.005, 2, 'scientific')).toBe('1.01e+0');
    expect(number(-9.995e-7, 2, 'scientific')).toBe('-1.00e-6');
    expect(number(0, 2, 'scientific')).toBe('0.00e+0');
    expect(formatNumber(-1234.565, { type: 'currency', currencySymbol: '€' }, TR_TR)).toBe('-€1.234,57');
    expect(formatNumber(-0.10005, { type: 'percent' }, TR_TR)).toBe('-%10,01');
  });
});

describe('optionsForCode', () => {
  it.each<[string, NumberFormatOptions | undefined | null]>([
    ['General', undefined],
    ['0', { type: 'number', decimals: 0, thousandsSep: false }],
    ['#,##0.00', { type: 'number', decimals: 2, thousandsSep: true }],
    ['0.00;-0.00', { type: 'number', decimals: 2, thousandsSep: false }],
    ['0.0%', { type: 'percent', decimals: 1 }],
    ['$#,##0.00', { type: 'currency', decimals: 2, currencySymbol: '$' }],
    ['[$€]#,##0', { type: 'currency', decimals: 0, currencySymbol: '€' }],
    ['"€"0.00', { type: 'currency', decimals: 2, currencySymbol: '€', thousandsSep: false }],
    ['yyyy-mm-dd', { type: 'date', datePattern: 'YYYY-MM-DD' }],
    ['m/d/yy h:mm;@', { type: 'date', datePattern: 'M/D/YY H:mm' }],
    ['0"', null],
    ...(['0.##', '#,##0.00;[Red]-#,##0.00', '0;(0)', 'd mmm', 'h:mm AM/PM', '[h]:mm', 'yyyy"Y"', '@', '#,##0.00 [$€-407]', '0E+0', '0.00E+00', '0,', '[>5]0', '0.0;0.0'].map(
      (code) => [code, { type: 'custom', code }]
    ) as [string, NumberFormatOptions][]),
  ])('%s is %j', (code, options) => {
    expect(optionsForCode(code)).toEqual(options);
  });

  it('shows what the code shows', () => {
    const codes = ['0', '0.000', '#,##0.0', '0%', '0.00%', '$0.00', '[$kr]#,##0.0', 'd/m/yy', 'dd.mm.yyyy hh:mm:ss', 'h:mm'];
    fc.assert(
      fc.property(fc.constantFrom(...codes), fc.integer({ min: 100_000, max: 2_000_000_000 }), (code, n) => {
        const options = optionsForCode(code)!;
        // Whole seconds: the date type leaves out parts of one, codes round to it
        const value = options.type === 'date' ? Math.round((n / 1000) * 86_400) / 86_400 + 1e-9 : n / 1000;
        expect(options.type).not.toBe('custom');
        expect(formatNumber(value, options)).toBe(formatNumber(value, { type: 'custom', code }));
      })
    );
  });
});

describe('numberFormatKind', () => {
  it.each([
    ['General', 'general'], ['0.0', 'number'], ['0.0%', 'percent'], ['0.0E+0', 'scientific'], ['# ?/?', 'fraction'], ['d mmm', 'date'], ['[h]:mm', 'date'],
    ['@', 'text'], ['[$€-407]0', 'currency'], ['"£"0', 'currency'], ['"-";0%', 'percent'], ['"x"', 'general'], ['0"', 'general'],
  ])('%s is %s', (code, kind) => {
    expect(numberFormatKind({ type: 'custom', code })).toBe(kind);
  });
});

describe('editingFormat', () => {
  const edited = (code: string, value: number, locale?: typeof TR_TR) => {
    const format = editingFormat({ type: 'custom', code }, value, locale);
    return format && formatNumber(value, format, locale);
  };

  it('has the whole value of percents and dates, whatever the code shows', () => {
    expect(edited('0%', 0.1234)).toBe('12.34%');
    expect(edited('d mmm', 45000)).toBe('2023-03-15');
    expect(edited('d mmm', 45000.75)).toBe('2023-03-15 18:00:00');
    expect(edited('h:mm AM/PM', 0.75)).toBe('18:00:00');
    expect(edited('d mmm', 45000, TR_TR)).toBe('15.03.2023');
    expect(edited('0.0', 5)).toBeUndefined();
    expect(edited('yyyy', -5)).toBeUndefined();
  });
});

describe('changeCodeDecimals', () => {
  it.each([
    ['0', 1, '0.0'], ['0.0', 1, '0.00'], ['0.0', -1, '0'], ['0', -1, '0'], ['#,##0', 1, '#,##0.0'], ['0,,"M"', 1, '0.0,,"M"'], ['0.0,', 1, '0.00,'], ['0.0,', -1, '0,'],
    ['0%', 2, '0.00%'], ['0.0E+0', 1, '0.00E+0'], ['0E+0', 1, '0.0E+0'], ['#,##0.00_);[Red](#,##0.00)', -1, '#,##0.0_);[Red](#,##0.0)'], ['0.0;"-";0;@" x"', 1, '0.00;"-";0.0;@" x"'],
    ['General', 1, '0.0'], ['0.#?', -1, '0.#'], ['[Blue]0" kg"', 1, '[Blue]0.0" kg"'], ['0.', 1, '0.0'],
  ])('%s %i is %s', (code, delta, changed) => {
    expect(changeCodeDecimals(code, delta)?.code).toBe(changed);
  });

  it('leaves dates, fractions and text alone', () => {
    for (const code of ['yyyy', 'ss.00', '# ?/?', '@', '"x"', '0"']) expect(changeCodeDecimals(code, 1)).toBeNull();
  });

  it('stops at the maximum, and at the length of a code', () => {
    expect(changeCodeDecimals('0.000', 5, 4)).toEqual({ code: '0.0000', decimals: 4 });
    expect(changeCodeDecimals('0.000000', 1, 4)).toEqual({ code: '0.000000', decimals: 6 });
    const long = `0"${'x'.repeat(252)}"`;
    expect(changeCodeDecimals(long, 1)).toEqual({ code: long, decimals: 0 });
  });
});

describe('built-in formats', () => {
  it('can all be read', () => {
    for (let id = 0; id < 50; id++) {
      const code = builtinFormatCode(id);
      expect(code !== undefined, String(id)).toBe(id <= 22 || id >= 37);
      if (code !== undefined) expect(parseFormatCode(code), code).not.toBeNull();
    }
  });

  it('are written by id only where they mean the same everywhere', () => {
    expect(builtinFormatId('General')).toBe(0);
    expect(builtinFormatId('0.00')).toBe(2);
    expect(builtinFormatId('@')).toBe(49);
    expect(builtinFormatId('m/d/yyyy')).toBeUndefined();
    expect(builtinFormatId('0.000')).toBeUndefined();
  });
});
