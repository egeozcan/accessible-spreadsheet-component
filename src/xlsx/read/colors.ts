/** Colours of files, by theme, index and tint, as `#rrggbb`. */
import { formatColor } from '../../formats/colors.js';
import { type Rgb, THEME, THEME_NAMES, format, fromHsl, parse } from '../colors.js';
import { type XmlNode, boolAttr, child, children, numberAttr } from './xml.js';

/** The accents our table styles are named after, by position in the theme. */
export const ACCENTS = { blue: 4, orange: 5, grey: 6, purple: 7, green: 9 } as const;

/** Hue in turns, saturation and lightness from 0 to 1. */
function toHsl([r, g, b]: Rgb): [number, number, number] {
  const [x, y, z] = [r / 255, g / 255, b / 255];
  const max = Math.max(x, y, z);
  const min = Math.min(x, y, z);
  const l = (max + min) / 2;
  const d = max - min;
  if (d === 0) return [0, 0, l];
  const s = d / (1 - Math.abs(2 * l - 1));
  const h = max === x ? ((y - z) / d + 6) % 6 : max === y ? (z - x) / d + 2 : (x - y) / d + 4;
  return [h / 6, s, l];
}

/** Darker by a share of the lightness (below 0) or lighter by a share of what is left of it. */
export function tinted(hex: string, tint: number): string {
  if (tint === 0) return hex;
  const [h, s, l] = toHsl(parse(hex));
  const t = Math.max(-1, Math.min(1, tint));
  return format(fromHsl(h, s, t < 0 ? l * (1 + t) : l * (1 - t) + t));
}

/** The colours of a file: its theme and its own palette, when it has one. */
export class Palette {
  private readonly _theme: readonly string[];
  private readonly _indexed: readonly string[] | null;

  constructor(theme: XmlNode | null, stylesheet: XmlNode | null) {
    const scheme = child(child(theme ?? undefined, 'themeElements'), 'clrScheme');
    const colors: string[] = [...THEME];
    // Bound: twelve
    for (const [name, index] of THEME_NAMES) {
      const color = child(scheme, name)?.children[0];
      const hex = color?.name === 'sysClr' ? color.attrs.lastClr : color?.attrs.val;
      if (hex && /^[0-9a-f]{6}$/i.test(hex)) colors[index] = hex.toLowerCase();
    }
    this._theme = colors;
    const own = children(child(child(stylesheet ?? undefined, 'colors'), 'indexedColors'), 'rgbColor').map((c) => hexOf(c.attrs.rgb) ?? '000000');
    this._indexed = own.length > 0 ? own : null;
  }

  /** The hex digits of a colour element (`<color theme="4" tint="0.4"/>`), or null for an automatic one. */
  color(node: XmlNode | undefined): string | null {
    if (!node || boolAttr(node.attrs.auto)) return null;
    const { rgb, theme, indexed } = node.attrs;
    const tint = numberAttr(node.attrs.tint) ?? 0;
    let hex: string | null = null;
    if (rgb !== undefined) hex = hexOf(rgb);
    else if (theme !== undefined) hex = this._theme[Number(theme)] ?? null;
    else if (indexed !== undefined) {
      // The palette of Excel 97 from 8 on; 0 to 7 repeat its first eight
      const i = Number(indexed);
      const at = i < 8 ? i : i - 8;
      if (this._indexed) hex = this._indexed[i] ?? null;
      else hex = formatColor(`Color ${at + 1}`)?.css.slice(1) ?? null;
    }
    return hex && tinted(hex, tint);
  }

  /** A DrawingML colour (`<a:srgbClr val>`, `<a:schemeClr val>` with its changes), or null. */
  drawing(node: XmlNode | undefined): string | null {
    const color = node?.children.find((c) => /Clr$/.test(c.name));
    if (!color) return null;
    let hex: string | null = null;
    if (color.name === 'srgbClr') hex = hexOf(color.attrs.val);
    else if (color.name === 'sysClr') hex = hexOf(color.attrs.lastClr);
    else if (color.name === 'schemeClr') {
      const alias: Record<string, string> = { tx1: 'dk1', bg1: 'lt1', tx2: 'dk2', bg2: 'lt2' };
      const name = alias[color.attrs.val] ?? color.attrs.val;
      hex = this._theme[THEME_NAMES.find(([n]) => n === name)?.[1] ?? -1] ?? null;
    }
    if (!hex) return null;
    let [h, s, l] = toHsl(parse(hex));
    // Bound: a colour has a few changes; more than that is no colour
    for (const change of color.children.slice(0, 100)) {
      const by = (numberAttr(change.attrs.val) ?? 100_000) / 100_000;
      if (change.name === 'lumMod') l *= by;
      else if (change.name === 'lumOff') l += by;
      else if (change.name === 'shade') l *= by;
      else if (change.name === 'tint') l = l * by + (1 - by);
      else if (change.name === 'satMod') s *= by;
    }
    [s, l] = [Math.min(1, Math.max(0, s)), Math.min(1, Math.max(0, l))];
    return format(fromHsl(h, s, l));
  }

  /** A theme's colour by its index. */
  theme(index: number): string {
    return this._theme[index];
  }
}

/** The colour of `FFRRGGBB` or `RRGGBB`. */
function hexOf(argb: string | undefined): string | null {
  const m = /^(?:[0-9a-f]{2})?([0-9a-f]{6})$/i.exec(argb ?? '');
  return m && m[1].toLowerCase();
}

/** The name of the accent a colour is nearest to: `grey` without much colour. */
export function nearestAccent(hex: string): keyof typeof ACCENTS {
  const [h, s] = toHsl(parse(hex));
  if (s < 0.15) return 'grey';
  const hues: Array<[keyof typeof ACCENTS, number]> = [['orange', 0], ['orange', 0.08], ['orange', 0.14], ['green', 0.25], ['green', 0.4], ['blue', 0.55], ['blue', 0.64], ['purple', 0.76], ['purple', 0.88], ['orange', 1]];
  return hues.reduce((best, next) => (Math.abs(next[1] - h) < Math.abs(best[1] - h) ? next : best))[0];
}
