/** That series can be told from the background and from the ones beside them, computed. */
import { describe, expect, it } from 'vitest';
import { DASHES, PATTERNS, SERIES_COLORS, lookOf } from '../palette.js';

type Rgb = [number, number, number];
const SURFACES = ['#ffffff', '#1e1e1e'];

/** Linear-light RGB. */
const linear = (hex: string): Rgb =>
  [1, 3, 5].map((i) => {
    const v = parseInt(hex.slice(i, i + 2), 16) / 255;
    return v <= 0.04045 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4;
  }) as Rgb;

const luminance = ([r, g, b]: Rgb) => 0.2126 * r + 0.7152 * g + 0.0722 * b;

function contrast(a: string, b: string): number {
  const [x, y] = [luminance(linear(a)), luminance(linear(b))].sort((p, q) => q - p);
  return (x + 0.05) / (y + 0.05);
}

const times = (m: readonly Rgb[], v: Rgb): Rgb => m.map((row) => row[0] * v[0] + row[1] * v[1] + row[2] * v[2]) as Rgb;

/** Machado et al. 2009, severity 1, on linear RGB. */
const SEEN_AS: Record<string, readonly Rgb[]> = {
  protanopia: [[0.152286, 1.052583, -0.204868], [0.114503, 0.786281, 0.099216], [-0.003882, -0.048116, 1.051998]],
  deuteranopia: [[0.367322, 0.860646, -0.227968], [0.280085, 0.672501, 0.047413], [-0.01182, 0.04294, 0.968881]],
};

function oklab(rgb: Rgb): Rgb {
  const lms = times([[0.4122214708, 0.5363325363, 0.0514459929], [0.2119034982, 0.6806995451, 0.1073969566], [0.0883024619, 0.2817188376, 0.6299787005]], rgb.map((v) => Math.max(0, v)) as Rgb);
  return times([[0.2104542553, 0.793617785, -0.0040720468], [1.9779984951, -2.428592205, 0.4505937099], [0.0259040371, 0.7827717662, -0.808675766]], lms.map(Math.cbrt) as Rgb);
}

const distance = (a: Rgb, b: Rgb) => 100 * Math.hypot(a[0] - b[0], a[1] - b[1], a[2] - b[2]);

describe('the chart palette', () => {
  it.each(SURFACES)('stands out from %s by 3:1 (WCAG 1.4.11)', (surface) => {
    for (const color of SERIES_COLORS) expect(contrast(color, surface), color).toBeGreaterThanOrEqual(3);
  });

  it.each(Object.keys(SEEN_AS))('tells neighbours apart with %s', (kind) => {
    const seen = SERIES_COLORS.map((c) => oklab(times(SEEN_AS[kind], linear(c))));
    // 6 is the floor where something besides colour says the same, as patterns and markers do here
    for (let i = 1; i < seen.length; i++) expect(distance(seen[i - 1], seen[i]), `${SERIES_COLORS[i - 1]} ${SERIES_COLORS[i]}`).toBeGreaterThanOrEqual(6);
  });

  it('tells neighbours apart with full colour vision', () => {
    const seen = SERIES_COLORS.map((c) => oklab(linear(c)));
    for (let i = 1; i < seen.length; i++) expect(distance(seen[i - 1], seen[i])).toBeGreaterThanOrEqual(15);
  });

  it('gives the first 64 series a look of their own, and neighbours another pattern', () => {
    const looks = Array.from({ length: 64 }, (_, i) => lookOf(i));
    expect(new Set(looks.map((l) => `${l.color}/${l.pattern}`)).size).toBe(64);
    for (let i = 1; i < 8; i++) expect(looks[i].pattern).not.toBe(looks[i - 1].pattern);
    expect(new Set(PATTERNS).size).toBe(8);
    expect(new Set(DASHES).size).toBe(8);
  });
});
