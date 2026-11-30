import { describe, expect, it } from 'vitest';
import { literalCell, literalFor } from '../literal.js';
import { FormulaEngine } from '../../engine/formula-engine.js';
import { dateToSerial } from '../../types.js';

/** What a cell holding `rawValue` reads back as. */
function readBack(rawValue: string): unknown {
  const engine = new FormulaEngine();
  engine.setData(new Map([['0:0', { rawValue, displayValue: '', type: 'text' }]]));
  engine.recalculate();
  return engine.cellValue('0:0');
}

describe('literalCell', () => {
  it.each([
    ['00123'],
    ['TRUE'],
    ['false'],
    ['=A1'],
    ['1e3'],
    ['  42 '],
    ['say "hi"'],
    ['plain text'],
    ['İstanbul'],
  ])('keeps the text %j as text', (text) => {
    expect(readBack(literalCell(text).rawValue)).toBe(text);
  });

  it.each([[0], [-1.5], [0.1 + 0.2], [1e21], [123456789.12345679], [Number.MIN_VALUE]])(
    'keeps the number %s with every digit',
    (n) => {
      expect(readBack(literalCell(n).rawValue)).toBe(n);
    }
  );

  it('cannot keep text that is an error code as text: the engine reads it as that error (shown the same)', () => {
    expect(literalCell('#N/A')).toEqual({ rawValue: '="#N/A"' });
    expect(readBack('="#N/A"')).toEqual({ error: '#N/A' });
  });

  it('writes booleans, blanks and numbers that are not finite', () => {
    expect(literalCell(true)).toEqual({ rawValue: 'TRUE' });
    expect(literalCell(false)).toEqual({ rawValue: 'FALSE' });
    expect(literalCell(null)).toEqual({ rawValue: '' });
    expect(literalCell(undefined)).toEqual({ rawValue: '' });
    expect(literalCell(NaN)).toEqual({ rawValue: '#VALUE!' });
    expect(literalCell(-Infinity)).toEqual({ rawValue: '#NUM!' });
  });

  it('turns a date into a serial with a date format, unless the format has a number format', () => {
    const day = literalCell(new Date(2026, 10, 30));
    expect(day).toEqual({
      rawValue: String(dateToSerial(2026, 10, 30)),
      format: { numberFormat: { type: 'date', datePattern: 'YYYY-MM-DD' } },
    });
    const moment = literalCell(new Date(2026, 10, 30, 14, 30), { bold: true });
    expect(moment.format).toEqual({ bold: true, numberFormat: { type: 'date', datePattern: 'YYYY-MM-DD HH:mm:ss' } });
    expect(Number(moment.rawValue)).toBeCloseTo(dateToSerial(2026, 10, 30, 14, 30), 10);
    const own = { numberFormat: { type: 'date' as const, datePattern: 'DD.MM.YYYY' } };
    expect(literalCell(new Date(2026, 0, 2), own).format).toBe(own);
    expect(literalCell(new Date(NaN))).toEqual({ rawValue: '#VALUE!' });
  });

  it('keeps the format it is given', () => {
    const format = { bold: true };
    expect(literalCell('x', format)).toEqual({ rawValue: 'x', format });
  });
});

describe('literalFor', () => {
  it('leaves values that are not text alone', () => {
    expect(literalFor('5', 'number')).toBe('5');
    expect(literalFor('#N/A', 'error')).toBe('#N/A');
    expect(literalFor('5', 'text')).toBe('="5"');
  });
});
