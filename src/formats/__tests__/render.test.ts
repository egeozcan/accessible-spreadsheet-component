import { describe, expect, it } from 'vitest';
import * as fc from 'fast-check';
import { TR_TR } from '../../locale/locale.js';
import { formatGeneral, formatNumber } from '../../types.js';
import { parseFormatCode } from '../code.js';
import { decimalOf, roundDecimal } from '../decimal.js';
import { renderNumber, renderText } from '../render.js';

const show = (value: number, code: string) => renderNumber(value, parseFormatCode(code)!);

// What codes show is in conformance/number-formats.json; here is what TEXT() can't tell
describe('renderNumber', () => {
  it('gives the color and its name', () => {
    expect(show(-5, '0;[Red]0')).toEqual({ text: '5', color: '#ff0000', colorName: 'Red', negative: true });
    expect(show(5, '0;[Red]0')).toEqual({ text: '5' });
    expect(show(5, '[Color 10]0')).toMatchObject({ color: '#008000', colorName: 'Color 10' });
  });

  it('says when a negative number has no minus sign', () => {
    expect(show(-5, '0;(0)').negative).toBe(true);
    expect(show(-5, '0;[Red]"loss "0').negative).toBe(true);
    for (const code of ['0', '0;-0', '0;0-', '$0;-$0', '0;$-0', '0;[Red]\\-0', '0;"loss "-0']) expect(show(-5, code).negative, code).toBeUndefined();
    // Words with a hyphen are no minus sign
    expect(show(-5, '0;"write-off "0').negative).toBe(true);
    expect(show(-5, '0;').negative).toBeUndefined();
    expect(show(5, '0;(0)').negative).toBeUndefined();
  });

  it('gives the filling character and its place', () => {
    expect(show(5, '_($* 0_)')).toEqual({ text: ' $5 ', fill: { char: ' ', at: 2 } });
    expect(show(-5, '*.0')).toEqual({ text: '-5', fill: { char: '.', at: 1 } });
  });

  it('shows #### for a date it has no name for and a number no section is for', () => {
    for (const [value, code] of [[-1, 'yyyy'], [2_958_466, 'd'], [5, '[>10]0;[<0]0']] as const) {
      expect(show(value, code)).toEqual({ text: '########', unshowable: true });
    }
    // A section for negative numbers shows the date without its sign
    expect(show(-1.5, 'h:mm;"-"h:mm').text).toBe('-12:00');
  });

  it('uses the separators and names of a locale, and the language of the code', () => {
    const tr = (value: number, code: string) => renderNumber(value, parseFormatCode(code)!, TR_TR).text;
    expect(tr(1234567.891, '#,##0.00')).toBe('1.234.567,89');
    expect(tr(45000.75, 'd mmmm yyyy dddd h:mm AM/PM')).toBe('15 Mart 2023 Çarşamba 6:00 ÖS');
    expect(tr(0.123456, 'ss.00')).toBe('46,60');
    expect(tr(1234.5, 'General" x"')).toBe('1234,5 x');
    expect(tr(45000, '[$-409]mmmm')).toBe('March');
    expect(tr(12345, '0.0E+00')).toBe('1,2E+04');
  });

  it('rounds a time to the second, as HOUR() and MINUTE() do, whether seconds are shown or not', () => {
    // 16:59:59.997, and a day that is all but over
    for (const [value, code, text] of [
      [0.7083333, 'h:mm', '17:00'],
      [0.7083333, 'h:mm:ss', '17:00:00'],
      [0.7083333, 'h AM/PM', '5 PM'],
      [0.7083333, '[h]:mm', '17:00'],
      [0.7083333, 'hh:mm:ss.000', '16:59:59.997'],
      [45000.999999, 'yyyy-mm-dd h:mm', '2023-03-16 0:00'],
      // 17:00:29.6 stays in its minute, and a date without a time on its day
      [0.708675926, 'h:mm', '17:00'],
      [45000.999999, 'yyyy-mm-dd', '2023-03-15'],
    ] as const) {
      expect(show(value, code).text, `${value} ${code}`).toBe(text);
    }
    expect(formatNumber(0.7083333, { type: 'date', datePattern: 'HH:mm' })).toBe('17:00');
    expect(formatNumber(45000.999999, { type: 'date', datePattern: 'YYYY-MM-DD H:mm' })).toBe('2023-03-16 0:00');
    expect(formatNumber(45000.999999, { type: 'date' })).toBe('2023-03-15');
  });

  it('is what formatNumber() gives for a custom format', () => {
    expect(formatNumber(1234.5, { type: 'custom', code: '#,##0.0 "kg"' })).toBe('1,234.5 kg');
    expect(formatNumber(1234.5, { type: 'custom', code: '#,##0.0 "kg"' }, TR_TR)).toBe('1.234,5 kg');
    // Never stored (parseWorkbook refuses it), but a host may hand it over
    expect(formatNumber(1234.5, { type: 'custom', code: '0"' })).toBe('1234.5');
    expect(formatNumber(1234.5, { type: 'custom', code: '0"' }, TR_TR)).toBe(formatGeneral(1234.5, TR_TR));
  });
});

describe('renderText', () => {
  it('goes through the text section only', () => {
    expect(renderText('a', parseFormatCode('0;0;0;[Blue]"<"@">"')!)).toEqual({ text: '<a>', color: '#0000ff', colorName: 'Blue' });
    expect(renderText('a', parseFormatCode('[Red]0')!)).toEqual({ text: 'a' });
    expect(renderText('a', parseFormatCode('@*.')!)).toEqual({ text: 'a', fill: { char: '.', at: 1 } });
  });
});

describe('rounding', () => {
  it('is of the 15 digits a cell shows, half away from zero', () => {
    for (const [value, code, text] of [[1.005, '0.00', '1.01'], [-1.005, '0.00', '-1.01'], [8.345, '0.00', '8.35'], [0.285, '0%', '29%'], [1e-20, '0.00', '0.00']] as const) {
      expect(show(value, code).text).toBe(text);
    }
  });

  it('is never further away than half a unit, and carries', () => {
    fc.assert(
      fc.property(fc.double({ min: 0, max: 1e12, noNaN: true }), fc.integer({ min: 0, max: 6 }), (value, places) => {
        const { whole, fraction } = roundDecimal(decimalOf(value), places);
        expect(fraction.length).toBe(places);
        const rounded = Number(`${whole || '0'}.${fraction || '0'}`);
        expect(Math.abs(rounded - value)).toBeLessThanOrEqual(0.5 * 10 ** -places + value * 1e-14);
      })
    );
  });

  it('shows the same digits with and without separators, and either sign', () => {
    fc.assert(
      fc.property(fc.double({ min: 0, max: 1e14, noNaN: true }), (value) => {
        const plain = show(value, '0.00').text;
        expect(show(value, '#,##0.00').text.replace(/,/g, '')).toBe(plain);
        expect(show(value, '0.00;(0.00)').text).toBe(plain);
        if (value > 0) expect(show(-value, '0.00;(0.00)').text).toBe(`(${plain})`);
      })
    );
  });

  it('gives a mantissa of at least 1 and below the step in scientific form', () => {
    fc.assert(
      fc.property(fc.double({ min: 1e-300, max: 1e300, noNaN: true }), fc.integer({ min: 1, max: 4 }), (value, step) => {
        const [mantissa, exponent] = show(value, `${'#'.repeat(step - 1)}0.00E+0`).text.split('E');
        expect(Number(mantissa)).toBeGreaterThanOrEqual(1);
        expect(Number(mantissa)).toBeLessThan(10 ** step);
        expect(Math.abs(Number(exponent) % step)).toBe(0);
        expect(Math.abs(Number(`${mantissa}E${exponent}`) / value - 1)).toBeLessThan(0.0051);
      })
    );
  });

  it('finds fractions no further away than their denominator allows', () => {
    fc.assert(
      fc.property(fc.double({ min: 0, max: 1000, noNaN: true }), fc.integer({ min: 1, max: 4 }), (value, size) => {
        const marks = '?'.repeat(size);
        const [top, bottom] = show(value, `${marks}/${marks}`).text.split('/').map(Number);
        expect(bottom).toBeGreaterThan(0);
        expect(String(bottom).length).toBeLessThanOrEqual(size);
        expect(Math.abs(top / bottom - value)).toBeLessThanOrEqual(1 / bottom);
      })
    );
  });
});
