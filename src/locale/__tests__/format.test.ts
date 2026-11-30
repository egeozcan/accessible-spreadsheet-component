import { describe, expect, it } from 'vitest';
import { formatGeneral, formatNumber, type NumberFormatOptions } from '../../types.js';
import { EN_US, TR_TR } from '../locale.js';

const NBSP = ' ';

describe('formatNumber with a locale', () => {
  it('maps the separators of numbers', () => {
    expect(formatNumber(1234567.891, { type: 'number' }, TR_TR)).toBe('1.234.567,89');
    expect(formatNumber(-1234.5, { type: 'number', thousandsSep: false }, TR_TR)).toBe('-1234,50');
    expect(formatNumber(-0.001, { type: 'number' }, TR_TR)).toBe('0,00');
    expect(formatNumber(12, { type: 'number', decimals: 0 }, TR_TR)).toBe('12');
  });

  it('puts the percent sign first in tr', () => {
    expect(formatNumber(0.15, { type: 'percent', decimals: 0 }, TR_TR)).toBe('%15');
    expect(formatNumber(-0.155, { type: 'percent', decimals: 1 }, TR_TR)).toBe('-%15,5');
    expect(formatNumber(-0.00001, { type: 'percent', decimals: 1 }, TR_TR)).toBe('%0,0');
    expect(formatNumber(12.345, { type: 'percent', decimals: 0 }, TR_TR)).toBe('%1235');
  });

  it('places a sign symbol before and an alphabetic one after, with a no-break space', () => {
    expect(formatNumber(1234.5, { type: 'currency', currencySymbol: '₺' }, TR_TR)).toBe('₺1.234,50');
    expect(formatNumber(-1234.5, { type: 'currency', currencySymbol: '₺' }, TR_TR)).toBe('-₺1.234,50');
    expect(formatNumber(1234.5, { type: 'currency', currencySymbol: 'TL' }, TR_TR)).toBe(`1.234,50${NBSP}TL`);
    expect(formatNumber(-1200, { type: 'currency', currencySymbol: 'TL', decimals: 0 }, TR_TR)).toBe(`-1.200${NBSP}TL`);
    expect(formatNumber(-0.001, { type: 'currency', currencySymbol: 'TL' }, TR_TR)).toBe(`0,00${NBSP}TL`);
    expect(formatNumber(5, { type: 'currency' }, TR_TR)).toBe('$5,00');
    // A symbol with a dot keeps it: only the number's separators are mapped
    expect(formatNumber(5, { type: 'currency', currencySymbol: 'Fr.' }, TR_TR)).toBe(`5,00${NBSP}Fr.`);
  });

  it('swaps only the decimal separator of scientific numbers', () => {
    expect(formatNumber(123456, { type: 'scientific' }, TR_TR)).toBe('1,23e+5');
    expect(formatNumber(123456, { type: 'scientific', decimals: 0 }, TR_TR)).toBe('1e+5');
  });

  it('leaves dates to their pattern', () => {
    const opts: NumberFormatOptions = { type: 'date', datePattern: 'DD.MM.YYYY HH:mm' };
    expect(formatNumber(46356.5, opts, TR_TR)).toBe(formatNumber(46356.5, opts));
    expect(formatNumber(46356, { type: 'date' }, TR_TR)).toBe('2026-11-30');
  });

  it('gives en-US exactly the output without a locale', () => {
    const values = [0, -0, 1, -1, 0.5, -0.004, 1234.5678, -1234567.891, 1e21, -1e-7, 12.345, NaN, Infinity];
    const formats: NumberFormatOptions[] = [
      { type: 'number' }, { type: 'number', thousandsSep: false, decimals: 0 }, { type: 'number', decimals: 5 },
      { type: 'percent' }, { type: 'percent', decimals: 0 }, { type: 'scientific' }, { type: 'scientific', decimals: 4 },
      { type: 'currency' }, { type: 'currency', currencySymbol: 'TL' }, { type: 'currency', currencySymbol: '€', thousandsSep: false },
      { type: 'date' }, { type: 'date', datePattern: 'D/M/YY H:mm:ss' },
    ];
    for (const v of values) {
      for (const f of formats) expect(formatNumber(v, f, EN_US), `${v} ${JSON.stringify(f)}`).toBe(formatNumber(v, f));
    }
  });
});

describe('formatGeneral', () => {
  it('writes the canonical text with the locale decimal, ungrouped', () => {
    expect(formatGeneral(1234.5, TR_TR)).toBe('1234,5');
    expect(formatGeneral(-0.1 - 0.2, TR_TR)).toBe('-0,3');
    expect(formatGeneral(1.5e-7, TR_TR)).toBe('1,5e-7');
    expect(formatGeneral(1e21, TR_TR)).toBe('1e+21');
    expect(formatGeneral(42, TR_TR)).toBe('42');
  });

  it('is the engine text in en-US', () => {
    expect(formatGeneral(1234.5, EN_US)).toBe('1234.5');
    expect(formatGeneral(0.1 + 0.2, EN_US)).toBe('0.3');
  });
});
