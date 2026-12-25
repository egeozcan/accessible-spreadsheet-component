/**
 * The colors a workbook can hold: hex, `rgb()` / `hsl()` with numbers, or a
 * keyword. They are set on other people's grids, so nothing else gets
 * through: loading, operations, the API, dialogs and pastes all ask here.
 */
import { hasOwn } from '../utils/json.js';

const STORABLE = /^(#[0-9a-fA-F]{3,8}|(rgba?|hsla?)\(\s*[-+0-9.%,\s/]*\)|[a-zA-Z]{1,32})$/;
const MAX_LENGTH = 64;

export function isStorableColor(value: unknown): value is string {
  return typeof value === 'string' && value.length <= MAX_LENGTH && STORABLE.test(value.trim());
}

type Triple = [number, number, number];

/** Linear light from 0 to 1 as a value of sRGB. */
const gamma = (c: number): number => (Math.abs(c) <= 0.0031308 ? c * 12.92 : Math.sign(c) * (1.055 * Math.abs(c) ** (1 / 2.4) - 0.055));

/** Oklab to linear sRGB (Ottosson). */
function fromOklab([L, a, b]: Triple): Triple {
  const l = (L + 0.3963377774 * a + 0.2158037573 * b) ** 3;
  const m = (L - 0.1055613458 * a - 0.0638541728 * b) ** 3;
  const s = (L - 0.0894841775 * a - 1.291485548 * b) ** 3;
  return [
    4.0767416621 * l - 3.3077115913 * m + 0.2309699292 * s,
    -1.2684380046 * l + 2.6097574011 * m - 0.3413193965 * s,
    -0.0041960863 * l - 0.7034186147 * m + 1.707614701 * s,
  ];
}

/** CIE Lab (D50, as in CSS) to linear sRGB. */
function fromLab([L, a, b]: Triple): Triple {
  const fy = (L + 16) / 116;
  const inverse = (f: number) => (f ** 3 > 216 / 24389 ? f ** 3 : (116 * f - 16) / (24389 / 27));
  const x = inverse(fy + a / 500) * 0.9642956764;
  const y = L > 8 ? fy ** 3 : L / (24389 / 27);
  const z = inverse(fy - b / 200) * 0.8251046025;
  return [
    3.1341359569958707 * x - 1.6173863321612538 * y - 0.4906619460083532 * z,
    -0.978795502912089 * x + 1.916254567259524 * y + 0.03344273116131949 * z,
    0.07195537988411677 * x - 0.2289768264158322 * y + 1.405386058324125 * z,
  ];
}

const polar = ([L, chroma, hue]: Triple): Triple => [L, chroma * Math.cos((hue * Math.PI) / 180), chroma * Math.sin((hue * Math.PI) / 180)];

/** How each function is computed, and what 100% is of its three numbers. */
const SPACES: Record<string, { full: Triple; linear: (color: Triple) => Triple }> = {
  oklab: { full: [1, 0.4, 0.4], linear: fromOklab },
  oklch: { full: [1, 0.4, 360], linear: (c) => fromOklab(polar(c)) },
  lab: { full: [100, 125, 125], linear: fromLab },
  lch: { full: [100, 150, 360], linear: (c) => fromLab(polar(c)) },
  'srgb-linear': { full: [1, 1, 1], linear: (c) => c },
};

const TURNS: Record<string, number> = { deg: 1, grad: 0.9, rad: 180 / Math.PI, turn: 360 };

/** A number of a color function; `none` is 0. NaN for anything else. */
function amount(text: string, full: number): number {
  if (text === 'none') return 0;
  const [, number, unit = ''] = /^([-+]?(?:\d+(?:\.\d+)?|\.\d+)(?:e[-+]?\d+)?)(%|[a-z]+)?$/.exec(text) ?? [];
  if (number === undefined) return NaN;
  if (unit === '%') return (Number(number) / 100) * full;
  if (unit === '') return Number(number);
  return full === 360 && unit in TURNS ? Number(number) * TURNS[unit] : NaN;
}

const hex = (part: number): string => Math.round(Math.min(1, Math.max(0, part)) * 255).toString(16).padStart(2, '0');

/**
 * A CSS color as one that can be stored: itself, or for `oklch()`, `oklab()`,
 * `lab()`, `lch()`, `color(srgb …)` and `color(srgb-linear …)` with numbers
 * its hex value in sRGB. A color sRGB doesn't have gets the nearest value of
 * each channel. Null for all others: they mean something only on their page.
 */
export function storableColor(value: string): string | null {
  if (value.length > 200) return null;
  if (isStorableColor(value)) return value;
  const [, name, inner] = /^\s*(oklch|oklab|lch|lab|color)\(([^()]*)\)\s*$/i.exec(value) ?? [];
  if (name === undefined) return null;
  const parts = inner.toLowerCase().split('/').map((part) => part.split(/\s+/).filter(Boolean));
  const space = name.toLowerCase() === 'color' ? (parts[0].shift() ?? '') : name.toLowerCase();
  const { full, linear } = space === 'srgb' ? { full: [1, 1, 1], linear: null } : (hasOwn(SPACES, space) ? SPACES[space] : { full: null, linear: null });
  if (!full || parts.length > 2 || parts[0].length !== 3 || (parts[1] && parts[1].length !== 1)) return null;
  const numbers = parts[0].map((part, i) => amount(part, full[i])) as Triple;
  const alpha = parts[1] ? amount(parts[1][0], 1) : 1;
  if (![...numbers, alpha].every(Number.isFinite)) return null;
  const channels = linear ? linear(numbers).map(gamma) : numbers;
  return `#${channels.map(hex).join('')}${alpha < 1 ? hex(alpha) : ''}`;
}
