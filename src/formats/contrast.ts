/** Colors as numbers, and the nearest readable one to a color on a background (WCAG contrast). */

export type Rgb = readonly [r: number, g: number, b: number];

/** The CSS color names people type; others are not read. */
const NAMES: Readonly<Record<string, string>> = {
  black: '#000000', silver: '#c0c0c0', gray: '#808080', grey: '#808080', white: '#ffffff', maroon: '#800000', red: '#ff0000',
  purple: '#800080', fuchsia: '#ff00ff', magenta: '#ff00ff', green: '#008000', lime: '#00ff00', olive: '#808000', yellow: '#ffff00',
  navy: '#000080', blue: '#0000ff', teal: '#008080', aqua: '#00ffff', cyan: '#00ffff', orange: '#ffa500', brown: '#a52a2a', pink: '#ffc0cb',
};

/** `#rgb`, `#rrggbb`, `rgb()`, `color(srgb …)` (what browsers compute from `color-mix()`) or a basic color name as numbers from 0 to 255, without its opacity; null for any other text. */
export function parseColor(color: string): Rgb | null {
  if (color.length > 200) return null;
  const text = color.trim().toLowerCase();
  const hex = /^#([0-9a-f]{3,4}|[0-9a-f]{6}|[0-9a-f]{8})$/.exec(NAMES[text] ?? text)?.[1];
  if (hex) {
    const pairs = hex.length <= 4 ? [...hex].map((c) => c + c) : hex.match(/../g)!;
    return [parseInt(pairs[0], 16), parseInt(pairs[1], 16), parseInt(pairs[2], 16)];
  }
  const rgb = /^rgba?\(\s*(\d*\.?\d+%?)[\s,]+(\d*\.?\d+%?)[\s,]+(\d*\.?\d+%?)\s*([,/]\s*\d*\.?\d+%?\s*)?\)$/.exec(text);
  if (!rgb) {
    const srgb = /^color\(\s*srgb\s+(-?[\d.]+(?:e-?\d+)?)\s+(-?[\d.]+(?:e-?\d+)?)\s+(-?[\d.]+(?:e-?\d+)?)\s*(\/[^)]*)?\)$/.exec(text);
    const unit = (value: string) => Math.max(0, Math.min(255, Math.round(parseFloat(value) * 255)));
    return srgb ? [unit(srgb[1]), unit(srgb[2]), unit(srgb[3])] : null;
  }
  const channel = (value: string) => Math.min(255, Math.round(value.endsWith('%') ? parseFloat(value) * 2.55 : parseFloat(value)));
  return [channel(rgb[1]), channel(rgb[2]), channel(rgb[3])];
}

const toHex = (color: Rgb): string => `#${color.map((c) => c.toString(16).padStart(2, '0')).join('')}`;

/** Relative luminance (WCAG 2): 0 for black, 1 for white. */
export function luminance(color: Rgb): number {
  const [r, g, b] = color.map((c) => (c / 255 <= 0.04045 ? c / 255 / 12.92 : ((c / 255 + 0.055) / 1.055) ** 2.4));
  return 0.2126 * r + 0.7152 * g + 0.0722 * b;
}

/** Contrast ratio of two colors (WCAG 2), 1 to 21. */
export function contrastRatio(a: Rgb, b: Rgb): number {
  const [light, dark] = [luminance(a), luminance(b)].sort((x, y) => y - x);
  return (light + 0.05) / (dark + 0.05);
}

const STEPS = 256;

/** The first color on the way from `color` to `end` (black or white) with enough contrast, and how far it is; null when even `end` hasn't. */
function towards(color: Rgb, end: 0 | 255, background: Rgb, ratio: number): { color: Rgb; distance: number } | null {
  const at = (step: number): Rgb => [mix(color[0], end, step), mix(color[1], end, step), mix(color[2], end, step)];
  if (contrastRatio(at(STEPS), background) < ratio) return null;
  // Contrast can fall before it rises (through the background's own lightness), but once enough it stays so
  let [low, high] = [0, STEPS];
  while (high - low > 1) {
    const middle = (low + high) >> 1;
    if (enough(at(middle), end, background, ratio)) high = middle;
    else low = middle;
  }
  const found = at(high);
  return { color: found, distance: Math.hypot(...found.map((c, i) => c - color[i])) };
}

const mix = (from: number, to: number, step: number): number => Math.round(from + ((to - from) * step) / STEPS);

/** Enough contrast on the right side: lighter than the background on the way to white, darker on the way to black. */
function enough(color: Rgb, end: 0 | 255, background: Rgb, ratio: number): boolean {
  const lighter = luminance(color) > luminance(background);
  return lighter === (end === 255) && contrastRatio(color, background) >= ratio;
}

/**
 * The color to show text in on a background: `color` itself where it can be
 * read, else moved lighter or darker, whichever is nearer, until it has the
 * contrast. A color or background that is not hex, `rgb()` or a basic name
 * gives `color` back.
 *
 * @param background - Opaque; its opacity is not looked at
 * @param ratio - Contrast to reach. Where neither black nor white has it, the better of them is given
 */
export function readableColor(color: string, background: string, ratio = 4.5): string {
  const text = parseColor(color);
  const behind = parseColor(background);
  if (!text || !behind || contrastRatio(text, behind) >= ratio) return color;
  const darker = towards(text, 0, behind, ratio);
  const lighter = towards(text, 255, behind, ratio);
  if (!darker && !lighter) return contrastRatio([0, 0, 0], behind) >= contrastRatio([255, 255, 255], behind) ? '#000000' : '#ffffff';
  if (!darker || !lighter) return toHex((darker ?? lighter)!.color);
  return toHex((darker.distance <= lighter.distance ? darker : lighter).color);
}
