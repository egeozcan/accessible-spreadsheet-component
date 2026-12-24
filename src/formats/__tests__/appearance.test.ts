import { describe, expect, it } from 'vitest';
import * as fc from 'fast-check';
import { TR_TR } from '../../locale/locale.js';
import type { BorderEdge } from '../../types.js';
import { BORDER_STYLES, borderPreset, edgeBetween, edgeCss, mergeBorders } from '../borders.js';
import { contrastRatio, parseColor, readableColor } from '../contrast.js';
import { fitNumber } from '../fit.js';

const ratioOf = (a: string, b: string) => contrastRatio(parseColor(a)!, parseColor(b)!);

describe('readableColor', () => {
  it('reads hex, rgb() and basic names', () => {
    expect(parseColor('#F00')).toEqual([255, 0, 0]);
    expect(parseColor('#ff000080')).toEqual([255, 0, 0]);
    expect(parseColor('rgb(1, 2, 3)')).toEqual([1, 2, 3]);
    expect(parseColor('rgb(100% 0% 0% / 50%)')).toEqual([255, 0, 0]);
    expect(parseColor('Navy')).toEqual([0, 0, 128]);
    for (const text of ['', 'inherit', 'var(--x)', '#12', 'rgb(1,2)', 'rgb(1.2.3,1,1)']) expect(parseColor(text), text).toBeNull();
  });

  it('keeps a color that can be read, and what it does not know', () => {
    expect(readableColor('#0000ff', '#fff')).toBe('#0000ff');
    expect(readableColor('currentcolor', '#fff')).toBe('currentcolor');
    expect(readableColor('#ff0', 'var(--ls-cell-bg)')).toBe('#ff0');
  });

  it('keeps the hue of what it changes', () => {
    const [r, g, b] = parseColor(readableColor('#ffff00', '#ffffff'))!;
    expect(r).toBe(g);
    expect(b).toBe(0);
  });

  it('has the contrast on every background, and changes no more than it must', () => {
    const channel = fc.integer({ min: 0, max: 255 });
    const color = fc.tuple(channel, channel, channel).map((c) => `#${c.map((n) => n.toString(16).padStart(2, '0')).join('')}`);
    fc.assert(
      fc.property(color, color, fc.constantFrom(3, 4.5), (text, background, ratio) => {
        const shown = readableColor(text, background, ratio);
        expect(ratioOf(shown, background)).toBeGreaterThanOrEqual(ratio);
        const moved = Math.hypot(...parseColor(shown)!.map((c, i) => c - parseColor(text)![i]));
        for (const end of ['#000000', '#ffffff']) {
          if (ratioOf(end, background) < ratio) continue;
          expect(moved).toBeLessThanOrEqual(Math.hypot(...parseColor(end)!.map((c, i) => c - parseColor(text)![i])) + 1e-9);
        }
      }),
      { numRuns: 2000 }
    );
  });

  it('gives the better of black and white where the ratio is out of reach', () => {
    expect(readableColor('#777777', '#767676', 21)).toBe('#000000');
  });
});

describe('fitNumber', () => {
  const measure = (text: string) => text.length * 10;
  const fit = (value: number, chars: number, format?: Parameters<typeof fitNumber>[1]) => fitNumber(value, format, chars * 10 + 5, measure);

  it('rounds a General number, then writes it scientifically, then gives up', () => {
    expect(fit(1234.5678, 9)).toBe('1234.5678');
    expect(fit(1234.5678, 8)).toBe('1234.568');
    expect(fit(1234.5678, 5)).toBe('1235');
    expect(fit(1234.5678, 4)).toBe('1235');
    expect(fit(1234.5678, 3)).toBe('###');
    expect(fit(1234567890, 7)).toBe('1.2E+09');
    expect(fit(1234567890, 5)).toBe('1E+09');
    expect(fit(1234567890, 4)).toBe('####');
    expect(fit(-1234567890, 8)).toBe('-1.2E+09');
  });

  it('leaves no zeros or point at the end, and no minus on a 0', () => {
    expect(fit(2.0001, 4)).toBe('2');
    expect(fit(-0.12, 2)).toBe('0');
    expect(fit(0.00001234, 7)).toBe('1.2E-05');
    expect(fit(0.00001234, 3)).toBe('0');
  });

  it('never rounds a formatted number', () => {
    const format = { type: 'number' as const, decimals: 2 };
    expect(fit(1234.5, 8, format)).toBe('1,234.50');
    expect(fit(1234.5, 7, format)).toBe('#######');
    expect(fit(1234.5, 0, format)).toBe('#');
    expect(fit(1234.5678, 5, { type: 'custom', code: 'General' })).toBe('1235');
  });

  it('writes in the locale', () => {
    expect(fitNumber(1234.5678, undefined, 85, measure, TR_TR)).toBe('1234,568');
    expect(fitNumber(1234.0001, undefined, 60, measure, TR_TR)).toBe('1234');
  });

  it('fits, or is all #', () => {
    fc.assert(
      fc.property(fc.double({ min: -1e300, max: 1e300, noNaN: true }), fc.integer({ min: 1, max: 30 }), (value, chars) => {
        const text = fit(value, chars);
        expect(text.length).toBeLessThanOrEqual(chars);
        // What is shown is the value, rounded
        if (!/^#+$/.test(text) && text !== '0') expect(Math.abs(Number(text) - value)).toBeLessThanOrEqual(Math.max(Math.abs(value) * 0.51, 0.5));
      })
    );
  });
});

describe('borders', () => {
  const thin: BorderEdge = { style: 'thin' };
  const at = (row: number, col: number, rowTo = row, colTo = col) => ({ start: { row, col }, end: { row: rowTo, col: colTo } });
  const drawn = (...args: Parameters<typeof borderPreset>) =>
    Object.fromEntries([...borderPreset(...args)].map(([key, change]) => [key, Object.entries(change).map(([side, edge]) => (edge ? side : `no ${side}`)).sort().join(' ')]));

  it('merges changes side by side', () => {
    expect(mergeBorders({ top: thin, left: thin }, { left: null, right: { style: 'double', color: '#f00' } })).toEqual({ top: thin, right: { style: 'double', color: '#f00' } });
    expect(mergeBorders({ top: thin }, { top: null })).toBeUndefined();
    expect(mergeBorders(undefined, {})).toBeUndefined();
    const own = mergeBorders({ top: thin }, null)!;
    expect(own.top).not.toBe(thin);
  });

  it('shows the heavier, then the darker, then the right or lower of two lines', () => {
    const light: BorderEdge = { style: 'thin', color: '#ccc' };
    const dark: BorderEdge = { style: 'thin', color: '#333' };
    expect(edgeBetween(undefined, undefined)).toBeUndefined();
    expect(edgeBetween(light, undefined)).toBe(light);
    expect(edgeBetween(undefined, light)).toBe(light);
    expect(edgeBetween({ style: 'medium', color: '#ccc' }, dark)).toMatchObject({ style: 'medium' });
    expect(edgeBetween(dark, light)).toBe(dark);
    expect(edgeBetween(light, dark)).toBe(dark);
    expect(edgeBetween(thin, dark)).toBe(thin);
    const other: BorderEdge = { ...dark };
    expect(edgeBetween(dark, other)).toBe(other);
    // The same line whichever way it is asked, but for a tie
    for (const a of BORDER_STYLES) for (const b of BORDER_STYLES) if (a !== b) expect(edgeBetween({ style: a }, { style: b })).toEqual(edgeBetween({ style: b }, { style: a }));
  });

  it('draws around a range, on the side of its neighbours too', () => {
    expect(drawn(at(1, 1, 2, 2), 'outline', thin)).toEqual({
      '1:1': 'left top', '1:2': 'right top', '2:1': 'bottom left', '2:2': 'bottom right',
      '0:1': 'bottom', '0:2': 'bottom', '3:1': 'top', '3:2': 'top', '1:0': 'right', '2:0': 'right', '1:3': 'left', '2:3': 'left',
    });
  });

  it('draws inside a range without touching its edges', () => {
    expect(drawn(at(1, 1, 2, 2), 'inside', thin)).toEqual({ '1:1': 'bottom right', '1:2': 'bottom left', '2:1': 'right top', '2:2': 'left top' });
    expect(drawn(at(1, 1, 2, 2), 'insideHorizontal', thin)).toEqual({ '1:1': 'bottom', '1:2': 'bottom', '2:1': 'top', '2:2': 'top' });
    expect(drawn(at(1, 1), 'inside', thin)).toEqual({});
  });

  it('draws one side, all, or none, and stays on the sheet', () => {
    expect(drawn(at(1, 1, 1, 2), 'bottom', thin)).toEqual({ '1:1': 'bottom', '1:2': 'bottom', '2:1': 'top', '2:2': 'top' });
    expect(drawn(at(0, 0), 'all', thin, { rows: 1, cols: 1 })).toEqual({ '0:0': 'bottom left right top' });
    expect(drawn(at(0, 0), 'none', thin, { rows: 1, cols: 2 })).toEqual({ '0:0': 'no bottom no left no right no top', '0:1': 'no left' });
    expect(drawn(at(0, 0), 'top', null)).toEqual({ '0:0': 'no top' });
  });

  it('gives every line its CSS', () => {
    expect(edgeCss(undefined)).toBe('none');
    expect(edgeCss({ style: 'thick', color: '#f00' })).toBe('3px solid #f00');
    expect(edgeCss(thin)).toMatch(/^1px solid var\(/);
    expect(new Set(BORDER_STYLES.map((style) => edgeCss({ style }))).size).toBe(BORDER_STYLES.length);
  });
});
