/** What to call a color, for those who hear it: `#c00000` is "dark red". */
import { parseColor } from './contrast.js';

export const COLOR_WORDS = ['black', 'white', 'gray', 'red', 'orange', 'brown', 'yellow', 'green', 'teal', 'blue', 'purple', 'pink'] as const;
export type ColorWord = (typeof COLOR_WORDS)[number];

/** Upper ends of the hues, in degrees. */
const HUES: ReadonlyArray<readonly [below: number, word: ColorWord]> = [
  [16, 'red'],
  [45, 'orange'],
  [70, 'yellow'],
  [165, 'green'],
  [195, 'teal'],
  [262, 'blue'],
  [310, 'purple'],
  [340, 'pink'],
  [361, 'red'],
];

/** The nearest word for a color, `light` or `dark` where it is clearly so; null for one that can't be read. */
export function colorWord(color: string): { word: ColorWord; shade?: 'light' | 'dark' } | null {
  const rgb = parseColor(color);
  if (!rgb) return null;
  const [r, g, b] = rgb.map((c) => c / 255);
  const max = Math.max(r, g, b);
  const min = Math.min(r, g, b);
  const lightness = (max + min) / 2;
  const chroma = max - min;
  if (lightness <= 0.06) return { word: 'black' };
  if (lightness >= 0.97) return { word: 'white' };
  if (chroma < 0.08) return { word: 'gray', ...(lightness > 0.75 ? { shade: 'light' } : lightness < 0.35 ? { shade: 'dark' } : {}) };
  const sixth = max === r ? ((g - b) / chroma + 6) % 6 : max === g ? (b - r) / chroma + 2 : (r - g) / chroma + 4;
  const hue = sixth * 60;
  const word = HUES.find(([below]) => hue < below)![1];
  if (word === 'orange' && lightness < 0.42) return { word: 'brown', ...(lightness < 0.2 ? { shade: 'dark' } : {}) };
  // Pure colors are at 0.5, the web's green at 0.25
  if (lightness > 0.72) return { word, shade: 'light' };
  return lightness < (word === 'green' || word === 'teal' ? 0.2 : 0.4) ? { word, shade: 'dark' } : { word };
}
