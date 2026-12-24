import { describe, expect, it } from 'vitest';
import { lineBreaks, onOneLine, plainBreaks, saidLines } from '../line-breaks.js';

describe('text with line breaks', () => {
  it('knows every kind of line break', () => {
    expect(plainBreaks('a\r\nb\rc\nd')).toBe('a\nb\nc\nd');
    expect(onOneLine('a\r\nb\rc\nd')).toBe('a b c d');
    expect(lineBreaks('a\r\nb\rc\nd')).toBe(3);
    expect(lineBreaks('a')).toBe(0);
  });

  it('is said with a pause between lines', () => {
    expect(saidLines('one  line')).toBe('one  line');
    expect(saidLines('4 Main St\nFloor 2\r\nBerlin')).toBe('4 Main St, Floor 2, Berlin');
    expect(saidLines('Dear Ann,\nthanks.\n\nBob\n')).toBe('Dear Ann, thanks. Bob');
    expect(saidLines('\n')).toBe('');
  });
});
