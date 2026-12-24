import { describe, expect, it } from 'vitest';
import { DEFAULT_WORKBOOK_LIMITS, workbookValidators } from '../../engine/workbook.js';
import { isStorableColor, storableColor } from '../color.js';
import { parseColor } from '../contrast.js';

describe('colors a workbook can hold', () => {
  it('are what loading one accepts', () => {
    const problems: string[] = [];
    const { color } = workbookValidators(DEFAULT_WORKBOOK_LIMITS, (path) => void problems.push(path));
    for (const value of ['#fff', '#12345678', 'rgb(1, 2, 3)', 'rgb(1 2 3 / 50%)', 'hsla(120, 50%, 50%, .5)', 'Tomato', ' red ']) {
      expect([value, isStorableColor(value), color(value, 'c'), storableColor(value)]).toEqual([value, true, value, value]);
    }
    for (const value of ['', '#12', 'var(--x)', 'oklch(0.5 0.1 20)', 'red;', 'url(x)', `rgb(${' '.repeat(80)}1,2,3)`, 5, null]) {
      expect([value, isStorableColor(value), color(value, 'c')]).toEqual([value, false, undefined]);
    }
    expect(problems).toHaveLength(9);
  });

  // The primaries of sRGB in the other spaces, from the CSS Color 4 examples
  it.each([
    ['oklch(0.627955 0.257683 29.2339)', '#ff0000'],
    ['oklch(86.644% .294827 142.4953deg)', '#00ff00'],
    ['oklab(0.452014 -0.032457 -0.311528)', '#0000ff'],
    ['lab(54.2905 80.8049 69.8910)', '#ff0000'],
    ['lab(100% 0 0)', '#ffffff'],
    ['lch(87.8185 113.3315 134.3837)', '#00ff00'],
    ['oklch(0% none none)', '#000000'],
    ['oklch(0.627955 0.257683 0.0812053turn / 0.5)', '#ff000080'],
    ['color(srgb 1 0.5 0)', '#ff8000'],
    ['color(srgb 100% 50% 0% / 100%)', '#ff8000'],
    ['color(srgb-linear 0.2158605 0 1e-9)', '#800000'],
    // Outside of sRGB
    ['oklch(0.7 0.4 150)', '#00d600'],
  ])('%s is stored as %s', (given, stored) => {
    expect(storableColor(given)).toBe(stored);
    expect(isStorableColor(stored)).toBe(true);
    expect(parseColor(given)).toEqual(parseColor(stored));
  });

  it.each(['color-mix(in srgb, red, blue)', 'var(--brand)', 'color(display-p3 1 0 0)', 'oklch(from red l c h)', 'oklch(0.5 0.1)', 'oklch(0.5 0.1 20 / 1 / 1)', 'lab(1px 0 0)', 'color(constructor 1 0 0)', `lab(1 0 0${' '.repeat(300)})`])(
    '%s is not stored',
    (given) => expect(storableColor(given)).toBeNull()
  );
});
