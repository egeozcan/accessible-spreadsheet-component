import { describe, expect, it } from 'vitest';
import { defineLocale, EN_US, resolveLocale, TR_TR } from '../locale.js';

describe('resolveLocale', () => {
  it('finds the built-in locales by tag, ignoring case', () => {
    expect(resolveLocale('en-US')).toBe(EN_US);
    expect(resolveLocale('tr-TR')).toBe(TR_TR);
    expect(resolveLocale('TR-tr')).toBe(TR_TR);
  });

  it('falls back to a locale of the same language, then to en-US', () => {
    expect(resolveLocale('tr')).toBe(TR_TR);
    expect(resolveLocale('tr-CY')).toBe(TR_TR);
    expect(resolveLocale('en-GB')).toBe(EN_US);
    expect(resolveLocale('de-DE')).toBe(EN_US);
    expect(resolveLocale('')).toBe(EN_US);
    expect(resolveLocale(undefined)).toBe(EN_US);
  });

  it('has the Turkish conventions', () => {
    expect(TR_TR.number).toEqual({ decimal: ',', group: '.' });
    expect(TR_TR.percent).toBe('prefix');
    expect(TR_TR.formula).toEqual({ decimal: ',', argSep: ';', arrayCol: '\\', arrayRow: ';' });
    expect(TR_TR.date.pattern).toBe('DD.MM.YYYY');
    expect(TR_TR.date.days[2]).toBe('Salı');
    expect(TR_TR.date.months[11]).toBe('Aralık');
    expect(TR_TR.currency.alphabetic).toEqual({ position: 'after', space: true });
  });

  it('cannot be changed by a caller', () => {
    expect(Object.isFrozen(TR_TR.date.days)).toBe(true);
    expect(() => {
      (TR_TR.number as { decimal: string }).decimal = '.';
    }).toThrow(TypeError);
  });
});

describe('defineLocale', () => {
  const base = { ...TR_TR, number: { ...TR_TR.number }, formula: { ...TR_TR.formula } };

  it('registers a locale that resolveLocale then finds', () => {
    const de = defineLocale('de-DE', { ...base, listSeparator: '; ' });
    expect(de.tag).toBe('de-DE');
    expect(resolveLocale('de-AT')).toBe(de);
    expect(resolveLocale('de-DE').formula.decimal).toBe(',');
  });

  it('does not keep a reference to the definition it was given', () => {
    const def = { ...base, formula: { ...base.formula } };
    const xx = defineLocale('xx-XX', def);
    def.formula.argSep = '|';
    expect(xx.formula.argSep).toBe(';');
  });

  it('rejects a decimal separator that is also an argument or array separator', () => {
    expect(() => defineLocale('x1', { ...base, formula: { ...base.formula, argSep: ',' } })).toThrow(RangeError);
    expect(() => defineLocale('x2', { ...base, formula: { ...base.formula, arrayCol: ',' } })).toThrow(RangeError);
    expect(() => defineLocale('x2b', { ...base, formula: { decimal: ';', argSep: ',', arrayCol: '\\', arrayRow: ';' } })).toThrow(RangeError);
    expect(() => defineLocale('x3', { ...base, formula: { decimal: '.', argSep: ',', arrayCol: ',', arrayRow: ',' } })).toThrow(RangeError);
    expect(() => defineLocale('x4', { ...base, number: { decimal: '.', group: '.' } })).toThrow(RangeError);
    expect(resolveLocale('x1')).toBe(EN_US);
    expect(resolveLocale('x2b')).toBe(EN_US);
  });

  it('rejects separators that are not one free character', () => {
    for (const argSep of ['', ';;', 'a', '1', '(', '"', ' ', '+', ':']) {
      expect(() => defineLocale('x5', { ...base, formula: { ...base.formula, argSep } }), argSep).toThrow(RangeError);
    }
  });
});
