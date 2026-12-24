/** Colours: theme, indexed and tinted ones as `#rrggbb`, and CSS colours as the ARGB files want. */
import { type XmlNode, boolAttr, child, children, element, numberAttr } from './xml.js';

type Rgb = readonly [number, number, number];

/** The theme of new files, by the index colours refer to it with: light 1, dark 1, light 2, dark 2, six accents, links. */
export const THEME = ['ffffff', '000000', 'e7e6e6', '44546a', '4472c4', 'ed7d31', 'a5a5a5', '7030a0', '5b9bd5', '70ad47', '0563c1', '954f72'] as const;
/** The accents our table styles are named after, by position in the theme. */
export const ACCENTS = { blue: 4, orange: 5, grey: 6, purple: 7, green: 9 } as const;

/** The names of a theme's colours in the order of the file, with the index each has in cells. */
export const THEME_NAMES: ReadonlyArray<[string, number]> = [
  ['dk1', 1], ['lt1', 0], ['dk2', 3], ['lt2', 2], ['accent1', 4], ['accent2', 5], ['accent3', 6], ['accent4', 7], ['accent5', 8], ['accent6', 9], ['hlink', 10], ['folHlink', 11],
];

/** The palette of Excel 97 from index 8 on (0 to 7 repeat the first eight). */
const INDEXED =
  '000000ffffffff000000ff000000ffffff00ff00ff00ffff800000008000000080808000800080008080c0c0c0808080' +
  '9999ff993366ffffccccffff660066ff80800066ccccccff000080ff00ffffff0000ffff800080800000008080' +
  '0000ff00ccffccffffccffccffff9999ccffff99cccc99ffffcc993366ff33cccc99cc00ffcc00ff9900ff6600' +
  '666699969696003366339966003300333300993300993366333399333333';

/** Every CSS colour name with its value: `red` may be the colour of a cell here, but not in a file. */
const NAMED =
  'aliceblue:f0f8ff,antiquewhite:faebd7,aqua:0ff,aquamarine:7fffd4,azure:f0ffff,beige:f5f5dc,bisque:ffe4c4,black:000,blanchedalmond:ffebcd,blue:00f,' +
  'blueviolet:8a2be2,brown:a52a2a,burlywood:deb887,cadetblue:5f9ea0,chartreuse:7fff00,chocolate:d2691e,coral:ff7f50,cornflowerblue:6495ed,cornsilk:fff8dc,' +
  'crimson:dc143c,cyan:0ff,darkblue:00008b,darkcyan:008b8b,darkgoldenrod:b8860b,darkgray:a9a9a9,darkgreen:006400,darkgrey:a9a9a9,darkkhaki:bdb76b,' +
  'darkmagenta:8b008b,darkolivegreen:556b2f,darkorange:ff8c00,darkorchid:9932cc,darkred:8b0000,darksalmon:e9967a,darkseagreen:8fbc8f,darkslateblue:483d8b,' +
  'darkslategray:2f4f4f,darkslategrey:2f4f4f,darkturquoise:00ced1,darkviolet:9400d3,deeppink:ff1493,deepskyblue:00bfff,dimgray:696969,dimgrey:696969,' +
  'dodgerblue:1e90ff,firebrick:b22222,floralwhite:fffaf0,forestgreen:228b22,fuchsia:f0f,gainsboro:dcdcdc,ghostwhite:f8f8ff,gold:ffd700,goldenrod:daa520,' +
  'gray:808080,green:008000,greenyellow:adff2f,grey:808080,honeydew:f0fff0,hotpink:ff69b4,indianred:cd5c5c,indigo:4b0082,ivory:fffff0,khaki:f0e68c,' +
  'lavender:e6e6fa,lavenderblush:fff0f5,lawngreen:7cfc00,lemonchiffon:fffacd,lightblue:add8e6,lightcoral:f08080,lightcyan:e0ffff,lightgoldenrodyellow:fafad2,' +
  'lightgray:d3d3d3,lightgreen:90ee90,lightgrey:d3d3d3,lightpink:ffb6c1,lightsalmon:ffa07a,lightseagreen:20b2aa,lightskyblue:87cefa,lightslategray:789,' +
  'lightslategrey:789,lightsteelblue:b0c4de,lightyellow:ffffe0,lime:0f0,limegreen:32cd32,linen:faf0e6,magenta:f0f,maroon:800000,mediumaquamarine:66cdaa,' +
  'mediumblue:0000cd,mediumorchid:ba55d3,mediumpurple:9370db,mediumseagreen:3cb371,mediumslateblue:7b68ee,mediumspringgreen:00fa9a,mediumturquoise:48d1cc,' +
  'mediumvioletred:c71585,midnightblue:191970,mintcream:f5fffa,mistyrose:ffe4e1,moccasin:ffe4b5,navajowhite:ffdead,navy:000080,oldlace:fdf5e6,olive:808000,' +
  'olivedrab:6b8e23,orange:ffa500,orangered:ff4500,orchid:da70d6,palegoldenrod:eee8aa,palegreen:98fb98,paleturquoise:afeeee,palevioletred:db7093,papayawhip:ffefd5,' +
  'peachpuff:ffdab9,peru:cd853f,pink:ffc0cb,plum:dda0dd,powderblue:b0e0e6,purple:800080,rebeccapurple:639,red:f00,rosybrown:bc8f8f,royalblue:4169e1,' +
  'saddlebrown:8b4513,salmon:fa8072,sandybrown:f4a460,seagreen:2e8b57,seashell:fff5ee,sienna:a0522d,silver:c0c0c0,skyblue:87ceeb,slateblue:6a5acd,slategray:708090,' +
  'slategrey:708090,snow:fffafa,springgreen:00ff7f,steelblue:4682b4,tan:d2b48c,teal:008080,thistle:d8bfd8,tomato:ff6347,turquoise:40e0d0,violet:ee82ee,wheat:f5deb3,' +
  'white:fff,whitesmoke:f5f5f5,yellow:ff0,yellowgreen:9acd32';
let named: Map<string, string> | null = null;

const parse = (hex: string): Rgb => [parseInt(hex.slice(0, 2), 16), parseInt(hex.slice(2, 4), 16), parseInt(hex.slice(4, 6), 16)];
const clamp = (v: number) => Math.min(255, Math.max(0, Math.round(v)));
const format = (rgb: Rgb): string => rgb.map((v) => clamp(v).toString(16).padStart(2, '0')).join('');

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

function fromHsl(h: number, s: number, l: number): Rgb {
  const a = s * Math.min(l, 1 - l);
  const f = (n: number) => {
    const k = (n + (((h % 1) + 1) % 1) * 12) % 12;
    return 255 * (l - a * Math.max(-1, Math.min(k - 3, 9 - k, 1)));
  };
  return [f(0), f(8), f(4)];
}

/** Darker by a share of the lightness (below 0) or lighter by a share of what is left of it. */
export function tinted(hex: string, tint: number): string {
  if (tint === 0) return hex;
  const [h, s, l] = toHsl(parse(hex));
  const t = Math.max(-1, Math.min(1, tint));
  return format(fromHsl(h, s, t < 0 ? l * (1 + t) : l * (1 - t) + t));
}

export function blend(a: string, b: string, share: number): string {
  const [x, y] = [parse(a), parse(b)];
  return format([0, 1, 2].map((i) => x[i] * (1 - share) + y[i] * share) as unknown as Rgb);
}

/** The colours of a file: its theme and its own palette, when it has one. */
export class Palette {
  private readonly _theme: readonly string[];
  private readonly _indexed: readonly string[] | null;

  constructor(theme: XmlNode | null, stylesheet: XmlNode | null) {
    const scheme = child(child(theme ?? undefined, 'themeElements'), 'clrScheme');
    const colors: string[] = [...THEME];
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
      const i = Number(indexed);
      const at = i < 8 ? i : i - 8;
      if (this._indexed) hex = this._indexed[i] ?? null;
      else if (Number.isInteger(at) && at >= 0 && at < 56) hex = INDEXED.slice(at * 6, at * 6 + 6) || null;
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
    for (const change of color.children) {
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

/**
 * The hex digits of a CSS colour; `solid` is false when it is partly
 * transparent (what is behind it is taken to be white). Null when it is
 * none a file can have (`transparent`, `inherit`).
 */
export function cssToHex(color: string): { hex: string; solid: boolean } | null {
  const text = color.trim().toLowerCase();
  if (!named) named = new Map(NAMED.split(',').map((pair) => pair.split(':') as [string, string]));
  const digits = text.startsWith('#') ? text.slice(1) : named.get(text);
  let rgb: Rgb;
  let alpha = 1;
  if (digits !== undefined) {
    if (!/^([0-9a-f]{3,4}|[0-9a-f]{6}|[0-9a-f]{8})$/.test(digits)) return null;
    const full = digits.length < 6 ? [...digits].map((c) => c + c).join('') : digits;
    rgb = parse(full);
    if (full.length === 8) alpha = parseInt(full.slice(6), 16) / 255;
  } else {
    const m = /^(rgb|hsl)a?\(([^)]{1,64})\)$/.exec(text);
    if (!m) return null;
    const parts = m[2].split(/[\s,/]+/).filter(Boolean);
    const value = (part: string, whole: number) => (part.endsWith('%') ? (parseFloat(part) / 100) * whole : parseFloat(part));
    if (parts.length < 3 || parts.some((p) => !Number.isFinite(parseFloat(p)))) return null;
    if (m[1] === 'rgb') rgb = [value(parts[0], 255), value(parts[1], 255), value(parts[2], 255)];
    else {
      const share = (part: string) => Math.min(1, Math.max(0, parseFloat(part) / 100));
      rgb = fromHsl(parseFloat(parts[0]) / 360, share(parts[1]), share(parts[2]));
    }
    if (parts[3] !== undefined) alpha = Math.min(1, Math.max(0, value(parts[3], 1)));
  }
  if (alpha === 0) return null;
  const hex = format(rgb);
  return { hex: alpha < 1 ? blend('ffffff', hex, alpha) : hex, solid: alpha === 1 };
}

/** A colour element with a hex colour: `<color rgb="FF…"/>`. */
export function colorElement(name: string, hex: string): string {
  return element(name, { rgb: `FF${hex.toUpperCase()}` });
}
