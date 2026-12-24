/** The colours of the theme, and what reading and writing colours share. */

export type Rgb = readonly [number, number, number];

/** The theme of new files, by the index colours refer to it with: light 1, dark 1, light 2, dark 2, six accents, links. */
export const THEME = ['ffffff', '000000', 'e7e6e6', '44546a', '4472c4', 'ed7d31', 'a5a5a5', '7030a0', '5b9bd5', '70ad47', '0563c1', '954f72'] as const;

/** The names of a theme's colours in the order of the file, with the index each has in cells. */
export const THEME_NAMES: ReadonlyArray<[string, number]> = [
  ['dk1', 1], ['lt1', 0], ['dk2', 3], ['lt2', 2], ['accent1', 4], ['accent2', 5], ['accent3', 6], ['accent4', 7], ['accent5', 8], ['accent6', 9], ['hlink', 10], ['folHlink', 11],
];

export const parse = (hex: string): Rgb => [parseInt(hex.slice(0, 2), 16), parseInt(hex.slice(2, 4), 16), parseInt(hex.slice(4, 6), 16)];
const clamp = (v: number) => Math.min(255, Math.max(0, Math.round(v)));
export const format = (rgb: Rgb): string => rgb.map((v) => clamp(v).toString(16).padStart(2, '0')).join('');

export function fromHsl(h: number, s: number, l: number): Rgb {
  const a = s * Math.min(l, 1 - l);
  const f = (n: number) => {
    const k = (n + (((h % 1) + 1) % 1) * 12) % 12;
    return 255 * (l - a * Math.max(-1, Math.min(k - 3, 9 - k, 1)));
  };
  return [f(0), f(8), f(4)];
}

export function blend(a: string, b: string, share: number): string {
  const [x, y] = [parse(a), parse(b)];
  return format([0, 1, 2].map((i) => x[i] * (1 - share) + y[i] * share) as unknown as Rgb);
}
