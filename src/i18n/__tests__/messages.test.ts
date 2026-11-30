import { describe, expect, it } from 'vitest';
import { DEFAULT_LOCALIZATION, formatMessage, mergeStrings, resolveLocalization } from '../messages.js';
import { enStrings } from '../strings-en.js';
import { trStrings } from '../strings-tr.js';
import { pseudoStrings } from '../pseudo.js';

describe('formatMessage', () => {
  it('replaces the placeholders it has values for', () => {
    expect(formatMessage('Editing {ref}', { ref: 'B2' })).toBe('Editing B2');
    expect(formatMessage('{a} and {b}', { a: 1 })).toBe('1 and {b}');
    expect(formatMessage('No placeholders')).toBe('No placeholders');
  });

  it('picks the plural form for count', () => {
    const items = { one: '{count} item', other: '{count} items' };
    expect(formatMessage(items, { count: 1 })).toBe('1 item');
    expect(formatMessage(items, { count: 0 })).toBe('0 items');
    expect(formatMessage(items, { count: 3 })).toBe('3 items');
    expect(formatMessage({ ...items, zero: 'nothing' }, { count: 0 })).toBe('nothing');
    expect(formatMessage(items, { count: 1 }, 'tr-TR')).toBe('1 item');
  });
});

describe('resolveLocalization', () => {
  it('without a locale or strings is the default, which is not explicit', () => {
    expect(resolveLocalization(undefined)).toBe(DEFAULT_LOCALIZATION);
    expect(DEFAULT_LOCALIZATION.explicit).toBe(false);
    expect(DEFAULT_LOCALIZATION.strings).toBe(enStrings);
  });

  it('takes the table of the language', () => {
    expect(resolveLocalization('tr').strings).toBe(trStrings);
    expect(resolveLocalization('tr').tag).toBe('tr-TR');
    expect(resolveLocalization('en-GB').strings).toBe(enStrings);
    expect(resolveLocalization('tr').explicit).toBe(true);
  });

  it('merges overrides per part, ignoring unknown parts and keys', () => {
    const first = Object.keys(enStrings.grid)[0];
    if (!first) return;
    const merged = mergeStrings(enStrings, { grid: { [first]: 'X' }, nope: { a: 'b' } } as never);
    expect((merged.grid as unknown as Record<string, unknown>)[first]).toBe('X');
    expect(merged.toolbar).toBe(enStrings.toolbar);
    expect('nope' in merged).toBe(false);
  });
});

describe('the string tables', () => {
  it('have the same parts and keys in English and Turkish', () => {
    for (const ns of Object.keys(enStrings) as Array<keyof typeof enStrings>) {
      expect(Object.keys(trStrings[ns]).sort()).toEqual(Object.keys(enStrings[ns]).sort());
    }
  });

  it('use the same placeholders in English and Turkish', () => {
    const placeholders = (m: unknown) =>
      [...new Set(JSON.stringify(m).match(/\{\w+\}/g) ?? [])].sort();
    for (const ns of Object.keys(enStrings) as Array<keyof typeof enStrings>) {
      const en = enStrings[ns] as unknown as Record<string, unknown>;
      const tr = trStrings[ns] as unknown as Record<string, unknown>;
      for (const key of Object.keys(en)) {
        expect(`${ns}.${key}: ${placeholders(tr[key]).join(',')}`).toBe(`${ns}.${key}: ${placeholders(en[key]).join(',')}`);
      }
    }
  });

  it('pseudoStrings wraps every message', () => {
    const pseudo = pseudoStrings();
    for (const messages of Object.values(pseudo)) {
      for (const m of Object.values(messages as Record<string, unknown>)) {
        const texts = typeof m === 'string' ? [m] : Object.values(m as Record<string, string>);
        for (const t of texts) expect(t).toMatch(/^⟦[\s\S]*⟧$/);
      }
    }
  });
});
