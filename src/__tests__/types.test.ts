import { describe, it, expect } from 'vitest';
import {
  cellKey,
  parseKey,
  colToLetter,
  letterToCol,
  refToCoord,
  coordToRef,
  formatNumber,
  keepsEmptyCell,
  keptCellFlags,
  formatsEqual,
  dateSerialToDate,
  dateToSerial,
} from '../types.js';

describe('types utility functions', () => {
  describe('cellKey', () => {
    it('creates a key from row and col', () => {
      expect(cellKey(0, 0)).toBe('0:0');
      expect(cellKey(5, 3)).toBe('5:3');
      expect(cellKey(100, 25)).toBe('100:25');
    });
  });

  describe('parseKey', () => {
    it('parses a key back to coordinates', () => {
      expect(parseKey('0:0')).toEqual({ row: 0, col: 0 });
      expect(parseKey('5:3')).toEqual({ row: 5, col: 3 });
      expect(parseKey('100:25')).toEqual({ row: 100, col: 25 });
    });
  });

  describe('colToLetter', () => {
    it('converts single-letter columns', () => {
      expect(colToLetter(0)).toBe('A');
      expect(colToLetter(1)).toBe('B');
      expect(colToLetter(25)).toBe('Z');
    });

    it('converts multi-letter columns', () => {
      expect(colToLetter(26)).toBe('AA');
      expect(colToLetter(27)).toBe('AB');
      expect(colToLetter(51)).toBe('AZ');
      expect(colToLetter(52)).toBe('BA');
    });
  });

  describe('letterToCol', () => {
    it('converts single-letter columns', () => {
      expect(letterToCol('A')).toBe(0);
      expect(letterToCol('B')).toBe(1);
      expect(letterToCol('Z')).toBe(25);
    });

    it('converts multi-letter columns', () => {
      expect(letterToCol('AA')).toBe(26);
      expect(letterToCol('AB')).toBe(27);
      expect(letterToCol('AZ')).toBe(51);
      expect(letterToCol('BA')).toBe(52);
    });
  });

  describe('colToLetter / letterToCol roundtrip', () => {
    it('converts back and forth correctly', () => {
      for (let i = 0; i < 100; i++) {
        expect(letterToCol(colToLetter(i))).toBe(i);
      }
    });
  });

  describe('refToCoord', () => {
    it('converts cell references to coordinates', () => {
      expect(refToCoord('A1')).toEqual({ row: 0, col: 0 });
      expect(refToCoord('B2')).toEqual({ row: 1, col: 1 });
      expect(refToCoord('Z10')).toEqual({ row: 9, col: 25 });
      expect(refToCoord('AA1')).toEqual({ row: 0, col: 26 });
    });

    it('is case-insensitive', () => {
      expect(refToCoord('a1')).toEqual({ row: 0, col: 0 });
      expect(refToCoord('b2')).toEqual({ row: 1, col: 1 });
    });

    it('throws on invalid reference', () => {
      expect(() => refToCoord('123')).toThrow('Invalid cell reference');
      expect(() => refToCoord('')).toThrow('Invalid cell reference');
    });
  });

  describe('coordToRef', () => {
    it('converts coordinates to cell references', () => {
      expect(coordToRef({ row: 0, col: 0 })).toBe('A1');
      expect(coordToRef({ row: 1, col: 1 })).toBe('B2');
      expect(coordToRef({ row: 9, col: 25 })).toBe('Z10');
      expect(coordToRef({ row: 0, col: 26 })).toBe('AA1');
    });
  });

  describe('refToCoord / coordToRef roundtrip', () => {
    it('converts back and forth correctly', () => {
      const refs = ['A1', 'B2', 'Z10', 'AA1', 'AB27', 'AZ100'];
      for (const ref of refs) {
        expect(coordToRef(refToCoord(ref))).toBe(ref);
      }
    });
  });
});

describe('formatNumber', () => {
  it('formats number with default options', () => {
    expect(formatNumber(1234.5, { type: 'number' })).toBe('1,234.50');
  });
  it('formats number without thousands separator', () => {
    expect(formatNumber(1234.5, { type: 'number', thousandsSep: false })).toBe('1234.50');
  });
  it('formats number with custom decimals', () => {
    expect(formatNumber(3.14159, { type: 'number', decimals: 3 })).toBe('3.142');
  });
  it('formats currency with default symbol', () => {
    expect(formatNumber(1234.5, { type: 'currency' })).toBe('$1,234.50');
  });
  it('formats currency with custom symbol', () => {
    expect(formatNumber(1234.5, { type: 'currency', currencySymbol: '€' })).toBe('€1,234.50');
  });
  it('formats negative currency', () => {
    expect(formatNumber(-50, { type: 'currency' })).toBe('-$50.00');
  });
  it('formats percent', () => {
    expect(formatNumber(0.1234, { type: 'percent' })).toBe('12.34%');
  });
  it('formats percent with custom decimals', () => {
    expect(formatNumber(0.5, { type: 'percent', decimals: 0 })).toBe('50%');
  });
  it('formats scientific notation', () => {
    expect(formatNumber(1234.5, { type: 'scientific' })).toBe('1.23e+3');
  });
  it('formats negative number with thousands separator', () => {
    expect(formatNumber(-1234567.89, { type: 'number' })).toBe('-1,234,567.89');
  });
  it('formats zero', () => {
    expect(formatNumber(0, { type: 'number' })).toBe('0.00');
  });

  it('does not display negative zero for number format', () => {
    expect(formatNumber(-0.001, { type: 'number', decimals: 2 })).toBe('0.00');
    expect(formatNumber(-0.004, { type: 'number', decimals: 2 })).toBe('0.00');
  });

  it('does not display negative zero for currency format', () => {
    expect(formatNumber(-0.001, { type: 'currency', decimals: 2 })).toBe('$0.00');
  });

  it('does not display negative zero for percent format', () => {
    expect(formatNumber(-0.00001, { type: 'percent', decimals: 2 })).toBe('0.00%');
  });

  it('clamps decimals to a whole number from 0 to 20, so saved data cannot make it throw', () => {
    for (const type of ['number', 'currency', 'percent', 'scientific'] as const) {
      expect(() => formatNumber(1.5, { type, decimals: 1000 }), type).not.toThrow();
      expect(() => formatNumber(1.5, { type, decimals: -5 }), type).not.toThrow();
    }
    expect(formatNumber(1.5, { type: 'number', decimals: 1000 })).toBe((1.5).toFixed(20));
    expect(formatNumber(1.5, { type: 'number', decimals: -5 })).toBe('2');
    expect(formatNumber(1.5, { type: 'number', decimals: 2.9 })).toBe('1.50');
    expect(formatNumber(1.5, { type: 'number', decimals: Infinity })).toBe((1.5).toFixed(20));
    expect(formatNumber(1.5, { type: 'number', decimals: NaN })).toBe('1.50');
    expect(formatNumber(1.5, { type: 'scientific', decimals: 1000 })).toBe((1.5).toExponential(20));
  });
});

describe('formatsEqual with numberFormat', () => {
  it('returns true when both have identical numberFormat', () => {
    const a = { bold: true, numberFormat: { type: 'currency' as const, decimals: 2 } };
    const b = { bold: true, numberFormat: { type: 'currency' as const, decimals: 2 } };
    expect(formatsEqual(a, b)).toBe(true);
  });
  it('returns false when numberFormat differs', () => {
    const a = { numberFormat: { type: 'currency' as const } };
    const b = { numberFormat: { type: 'percent' as const } };
    expect(formatsEqual(a, b)).toBe(false);
  });
  it('returns false when one has numberFormat and other does not', () => {
    const a = { numberFormat: { type: 'number' as const } };
    const b = {};
    expect(formatsEqual(a, b)).toBe(false);
  });
});

describe('date formatting', () => {
  it('formats a date serial with the default ISO pattern', () => {
    expect(formatNumber(dateToSerial(2024, 1, 29), { type: 'date' })).toBe('2024-02-29');
  });

  it('supports custom patterns', () => {
    const serial = dateToSerial(2024, 0, 5, 9, 7, 3);
    expect(formatNumber(serial, { type: 'date', datePattern: 'DD/MM/YYYY' })).toBe('05/01/2024');
    expect(formatNumber(serial, { type: 'date', datePattern: 'M/D/YY' })).toBe('1/5/24');
    expect(formatNumber(serial, { type: 'date', datePattern: 'YYYY-MM-DD HH:mm:ss' })).toBe('2024-01-05 09:07:03');
  });

  it('serial 1 is 1899-12-31 and 45292 is 2024-01-01 (Excel-compatible)', () => {
    expect(formatNumber(1, { type: 'date' })).toBe('1899-12-31');
    expect(formatNumber(45292, { type: 'date' })).toBe('2024-01-01');
  });

  it('dateSerialToDate and dateToSerial round-trip', () => {
    const serial = dateToSerial(1999, 11, 31, 23, 59, 59);
    const d = dateSerialToDate(serial);
    expect([d.getUTCFullYear(), d.getUTCMonth(), d.getUTCDate(), d.getUTCHours(), d.getUTCMinutes(), d.getUTCSeconds()])
      .toEqual([1999, 11, 31, 23, 59, 59]);
  });

  it('a time just before midnight stays on the same date', () => {
    const serial = dateToSerial(2023, 11, 31) + 0.999999;
    expect(formatNumber(serial, { type: 'date' })).toBe('2023-12-31');
    expect(formatNumber(dateToSerial(2024, 0, 1) + 0.75, { type: 'date', datePattern: 'HH:mm:ss' })).toBe('18:00:00');
  });

  it('formatsEqual compares datePattern', () => {
    expect(formatsEqual(
      { numberFormat: { type: 'date', datePattern: 'YYYY' } },
      { numberFormat: { type: 'date', datePattern: 'YY' } }
    )).toBe(false);
  });
});


describe('keepsEmptyCell', () => {
  const empty = { rawValue: '', displayValue: '', type: 'text' as const };
  it('keeps an empty cell for its format or read-only flag, and nothing else', () => {
    expect(keepsEmptyCell(undefined)).toBe(false);
    expect(keepsEmptyCell(empty)).toBe(false);
    expect(keepsEmptyCell({ ...empty, spilledFrom: '0:0' })).toBe(false);
    expect(keepsEmptyCell({ ...empty, format: { bold: true } })).toBe(true);
    expect(keepsEmptyCell({ ...empty, readOnly: true })).toBe(true);
    expect(keepsEmptyCell({ ...empty, readOnly: false })).toBe(false);
  });

  it('keeps an empty cell that is unlocked for sheet protection, and carries the flag over', () => {
    expect(keepsEmptyCell({ ...empty, unlocked: true })).toBe(true);
    expect(keptCellFlags({ ...empty, unlocked: true })).toEqual({ unlocked: true });
    expect(keptCellFlags({ ...empty, rawValue: 'x', readOnly: true, unlocked: true, format: { bold: true } })).toEqual({
      readOnly: true,
      unlocked: true,
      format: { bold: true },
    });
  });
});
