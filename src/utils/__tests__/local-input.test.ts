import { describe, expect, it } from 'vitest';
import { canonicalLiteral, parseInput, parseLocalInput } from '../input-parse.js';
import { dateToSerial } from '../../types.js';
import { FormulaEngine } from '../../engine/formula-engine.js';
import { EN_US, TR_TR } from '../../locale/locale.js';

const tr = (text: string) => parseLocalInput(text, TR_TR);

/** Seeded PRNG (mulberry32), so a failure can be reproduced. */
function rng(seed: number): () => number {
  let a = seed;
  return () => {
    a = (a + 0x6d2b79f5) | 0;
    let t = Math.imul(a ^ (a >>> 15), 1 | a);
    t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}

describe('parseLocalInput in en-US', () => {
  const corpus = [
    '', ' ', '42', '-3.5', 'hello', '=A1', '12abc', '1,23', '$', '%', '1/5/2026', '$$5', '-$-5', '15%', '1.1%',
    '-2.50 %', '1,200%', '1,20%', '$1,200', '-€3.5', '£-3', ' ¥ 500 ', '1,234,567.80', '-1,000', '12,34',
    '2026-01-05', '2026/1/5', '2024-02-29', '2026-02-29', '2026-13-01', '2026-00-10', '18:00', '6:00:30', '24:00',
    '12:60', '2026-01-05 12:00', '2026-01-05T12:00:30', '1.', '.5', '+.5', '1e5', '0x10', 'TRUE', '#N/A', '%15',
    '₺1.200', '1.200 TL', '30.11.2026', '1.5', '1,5', '$1.200', '15 %', '- 15%', '+$5', '$+5', '1 234', 'TL5',
  ];

  it('returns exactly what parseInput returns', () => {
    for (const text of corpus) expect(parseLocalInput(text, EN_US), text).toEqual(parseInput(text));
  });

  it('returns exactly what parseInput returns for random text', () => {
    const random = rng(42);
    const alphabet = [...'0123456789000,,..%%$€£¥₺TL+- /:eE a'];
    for (let n = 0; n < 20000; n++) {
      const text = Array.from({ length: 1 + Math.floor(random() * 12) }, () => alphabet[Math.floor(random() * alphabet.length)]).join('');
      expect(parseLocalInput(text, EN_US), text).toEqual(parseInput(text));
    }
  });
});

describe('parseLocalInput in tr', () => {
  it('reads numbers with a decimal comma and grouping dots', () => {
    expect(tr('1.234,56')).toEqual({ value: '1234.56', numberFormat: { type: 'number', decimals: 2, thousandsSep: true } });
    expect(tr('-1.000')).toEqual({ value: '-1000', numberFormat: { type: 'number', decimals: 0, thousandsSep: true } });
    expect(tr('1234,56')).toEqual({ value: '1234.56' });
    expect(tr('-0,50')).toEqual({ value: '-0.50' });
    expect(tr(',5')).toEqual({ value: '.5' });
    expect(tr('1,5E3')).toEqual({ value: '1.5E3' });
    expect(tr('42')).toBeNull();
    expect(tr('1e5')).toBeNull();
    expect(tr('12.34')).toEqual({ value: '="12.34"' });
  });

  it('stores text that would read back as a canonical number as a text formula', () => {
    expect(tr('1.5')).toEqual({ value: '="1.5"' });
    expect(tr('30.11')).toEqual({ value: '="30.11"' });
    expect(tr('-.5')).toEqual({ value: '="-.5"' });
    expect(tr(' 1.50 ')).toEqual({ value: '=" 1.50 "' });
    expect(tr('hello')).toBeNull();
    expect(tr('TRUE')).toBeNull();
    expect(tr('1.2.3')).toBeNull();
  });

  it('reads percentages with the sign before or after', () => {
    expect(tr('%15')).toEqual({ value: '0.15', numberFormat: { type: 'percent', decimals: 0 } });
    expect(tr('15%')).toEqual({ value: '0.15', numberFormat: { type: 'percent', decimals: 0 } });
    expect(tr('% 15')).toEqual({ value: '0.15', numberFormat: { type: 'percent', decimals: 0 } });
    expect(tr('%12,5')).toEqual({ value: '0.125', numberFormat: { type: 'percent', decimals: 1 } });
    expect(tr('-%2,50')).toEqual({ value: '-0.025', numberFormat: { type: 'percent', decimals: 2 } });
    expect(tr('%-3')?.value).toBe('-0.03');
    expect(tr('%1.200')?.value).toBe('12');
    expect(tr('-%-3')).toBeNull();
    expect(tr('%1.20')).toBeNull();
  });

  it('reads currency before and after the number', () => {
    const lira = (value: string, decimals: number, currencySymbol: string) => ({
      value,
      numberFormat: { type: 'currency', decimals, currencySymbol },
    });
    expect(tr('₺1.200')).toEqual(lira('1200', 0, '₺'));
    expect(tr('1.200 ₺')).toEqual(lira('1200', 0, '₺'));
    expect(tr('1.200 TL')).toEqual(lira('1200', 0, 'TL'));
    expect(tr('1.200 TL')).toEqual(lira('1200', 0, 'TL'));
    expect(tr('1.200,50TL')).toEqual(lira('1200.5', 2, 'TL'));
    expect(tr('-1.200,5 TL')).toEqual(lira('-1200.5', 2, 'TL'));
    expect(tr('-₺3')).toEqual(lira('-3', 0, '₺'));
    expect(tr('$1.200')).toEqual(lira('1200', 0, '$'));
    expect(tr('€3,5')).toEqual(lira('3.5', 2, '€'));
    expect(tr('1.20 TL')).toBeNull();
  });

  it('reads day-first dates, with an optional time, and year-first ones', () => {
    const date = (serial: number, datePattern: string) => ({ value: String(serial), numberFormat: { type: 'date', datePattern } });
    const nov30 = dateToSerial(2026, 10, 30);
    expect(tr('30.11.2026')).toEqual(date(nov30, 'DD.MM.YYYY'));
    expect(tr('30/11/2026')).toEqual(date(nov30, 'DD.MM.YYYY'));
    expect(tr('1.2.2026')).toEqual(date(dateToSerial(2026, 1, 1), 'DD.MM.YYYY'));
    expect(tr('30.11.26')).toEqual(date(nov30, 'DD.MM.YYYY'));
    expect(tr('30.11.2026 14:30')?.numberFormat).toEqual({ type: 'date', datePattern: 'DD.MM.YYYY HH:mm' });
    expect(Number(tr('30.11.2026 18:00')?.value)).toBeCloseTo(nov30 + 0.75, 9);
    expect(tr('30.11.2026 6:00:30')?.numberFormat?.datePattern).toBe('DD.MM.YYYY HH:mm:ss');
    expect(tr('2026-11-30')).toEqual(date(nov30, 'YYYY-MM-DD'));
    expect(tr('14:30')).toEqual(parseInput('14:30'));
  });

  it('keeps dates that do not exist, and mixed separators, as text', () => {
    expect(tr('31.02.2026')).toBeNull();
    expect(tr('29.02.2025')).toBeNull();
    expect(tr('29.02.2024')).not.toBeNull();
    expect(tr('00.11.2026')).toBeNull();
    expect(tr('30.13.2026')).toBeNull();
    expect(tr('30.11/2026')).toBeNull();
    expect(tr('30.11.2026 24:00')).toBeNull();
    expect(tr('30.11.226')).toBeNull();
  });

  it('reads two-digit years with the window of the DATE function', () => {
    const engine = new FormulaEngine();
    for (let yy = 0; yy < 100; yy++) {
      const typed = `15.6.${String(yy).padStart(2, '0')}`;
      const expected = engine.evaluate(`=DATE(${yy},6,15)`).displayValue;
      expect(tr(typed)?.value, typed).toBe(expected);
    }
  });

  it('leaves formulas to canonicalizeFormula', () => {
    expect(tr('=SUM(1;2)')).toBeNull();
    expect(tr('')).toBeNull();
  });
});

describe('canonicalLiteral', () => {
  it('canonicalises plain and grouped numbers and formulas from a tr source', () => {
    expect(canonicalLiteral('1.234,56', TR_TR)).toBe('1234.56');
    expect(canonicalLiteral('1234,5', TR_TR)).toBe('1234.5');
    expect(canonicalLiteral('-1.000', TR_TR)).toBe('-1000');
    expect(canonicalLiteral('42', TR_TR)).toBe('42');
    expect(canonicalLiteral('=SUM(A1;1,5)', TR_TR)).toBe('=SUM(A1,1.5)');
  });

  it('keeps percent, currency and dates as text, and text that would read as a number', () => {
    for (const text of ['%15', '15%', '₺1.200', '1.200 TL', '30.11.2026', 'hello', '']) {
      expect(canonicalLiteral(text, TR_TR), text).toBe(text);
    }
    expect(canonicalLiteral('1.5', TR_TR)).toBe('="1.5"');
  });

  it('changes nothing in en-US', () => {
    for (const text of ['1,234.5', '1.5', '15%', '$1,200', '2026-01-05', '=SUM(A1,1.5)', '1,5']) {
      expect(canonicalLiteral(text, EN_US), text).toBe(text);
    }
  });
});
