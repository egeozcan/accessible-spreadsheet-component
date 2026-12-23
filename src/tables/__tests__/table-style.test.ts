// @vitest-environment node
import { describe, expect, it } from 'vitest';
import extension from '../../grid/extensions/tables.ts?raw';
import { TABLE_STYLE_NAMES } from '../table.js';

type Rgb = [number, number, number];
const rgb = (hex: string): Rgb => [1, 3, 5].map((i) => parseInt(hex.slice(i, i + 2), 16)) as Rgb;
const mix = (a: Rgb, b: Rgb, share: number): Rgb => a.map((x, i) => x * share + b[i] * (1 - share)) as Rgb;
const luminance = (c: Rgb): number => {
  const [r, g, b] = c.map((x) => (x / 255 <= 0.03928 ? x / 255 / 12.92 : ((x / 255 + 0.055) / 1.055) ** 2.4));
  return 0.2126 * r + 0.7152 * g + 0.0722 * b;
};
const contrast = (a: Rgb, b: Rgb): number => {
  const [hi, lo] = [luminance(a), luminance(b)].sort((x, y) => y - x);
  return (hi + 0.05) / (lo + 0.05);
};

/** Text, cell background and selection tint: the default theme and the dark one in the guides. */
const THEMES: Array<{ name: string; text: Rgb; cell: Rgb; tint: Rgb; alpha: number }> = [
  { name: 'light', text: rgb('#333333'), cell: rgb('#ffffff'), tint: [26, 115, 232], alpha: 0.2 },
  { name: 'dark', text: rgb('#e0e0e0'), cell: rgb('#1e1e1e'), tint: [187, 134, 252], alpha: 0.15 },
];

describe('table styles', () => {
  const accents = [...extension.matchAll(/--ls-table-(\w+), (#[0-9a-f]{6})\)/g)].filter((m) => m[1] !== 'header').map((m) => ({ name: m[1], accent: rgb(m[2]) }));
  const share = Number(/var\(--_t\) (\d+)%/.exec(extension)![1]) / 100;

  it('has an accent for every style but plain', () => {
    expect(accents.map((a) => a.name).sort()).toEqual(TABLE_STYLE_NAMES.filter((n) => n !== 'plain').sort());
  });

  it.each(accents)('$name: header and band text can be read, selected or not', ({ accent }) => {
    const white = rgb('#ffffff');
    expect(contrast(white, accent)).toBeGreaterThanOrEqual(4.5);
    for (const { text, cell, tint, alpha } of THEMES) {
      const band = mix(accent, cell, share);
      expect(contrast(text, band)).toBeGreaterThanOrEqual(4.5);
      expect(contrast(text, mix(tint, band, alpha))).toBeGreaterThanOrEqual(4.5);
      // Large, bold text is not assumed: a selected header keeps the full ratio
      expect(contrast(white, mix(tint, accent, alpha))).toBeGreaterThanOrEqual(4.5);
    }
  });
});
