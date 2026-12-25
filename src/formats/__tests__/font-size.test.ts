/** One range of font sizes for what the user types, what is pasted and what a workbook holds. */
import { describe, expect, it } from 'vitest';
import { readTyped } from '../../components/format/draft.js';
import { parseWorkbook, requiredVersion } from '../../engine/workbook.js';
import { MAX_FONT_SIZE, MIN_FONT_SIZE } from '../font-size.js';

const workbook = (fontSize: number) => ({
  format: 'y11n-workbook',
  version: 3,
  sheets: [{ id: 'a', name: 'A', rows: 5, cols: 5, cells: { '0:0': { rawValue: 'x', format: { fontSize } } } }],
});

describe('font sizes', () => {
  it('that can be typed can be stored', () => {
    for (const text of ['1', '1.5', '6', '96', '150', '200', '545']) {
      const typed = readTyped('size', text);
      expect(typed).toEqual({ value: Number(text) });
      expect(parseWorkbook(workbook(Number(text))).sheets[0].cells['0:0'].format).toEqual({ fontSize: Number(text) });
    }
  });

  it('outside the range are refused by both', () => {
    for (const size of [0, MIN_FONT_SIZE / 2, MAX_FONT_SIZE + 1, -12]) {
      expect(readTyped('size', String(size))).toEqual({ problem: 'sizeProblem' });
      expect(() => parseWorkbook(workbook(size))).toThrow(/fontSize.*from 1 to 545/);
    }
  });

  it('that 2.3 refuses to read make a workbook version 3; others leave it as it was', () => {
    const version = (size: number) => requiredVersion(workbook(size).sheets);
    expect([6, 13, 96].map(version)).toEqual([1, 1, 1]);
    expect([5, 97, 150].map(version)).toEqual([3, 3, 3]);
  });
});
