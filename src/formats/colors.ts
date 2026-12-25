/** Colors of format codes: eight names and Excel's 56 numbered ones. */
import { COLOR_NAMES } from './syntax.js';

export interface FormatColor {
  /** As written in stored codes: `Red`, `Color 10` */
  name: string;
  /** `#rrggbb` */
  css: string;
}

const NAMED: Readonly<Record<(typeof COLOR_NAMES)[number], string>> = {
  Black: '#000000',
  Blue: '#0000ff',
  Cyan: '#00ffff',
  Green: '#00ff00',
  Magenta: '#ff00ff',
  Red: '#ff0000',
  White: '#ffffff',
  Yellow: '#ffff00',
};

/** Excel's default palette, `Color 1` to `Color 56`. */
const PALETTE =
  '000000 ffffff ff0000 00ff00 0000ff ffff00 ff00ff 00ffff 800000 008000 000080 808000 800080 008080 c0c0c0 808080 9999ff 993366 ' +
  'ffffcc ccffff 660066 ff8080 0066cc ccccff 000080 ff00ff ffff00 00ffff 800080 800000 008080 0000ff 00ccff ccffff ccffcc ffff99 ' +
  '99ccff ff99cc cc99ff ffcc99 3366ff 33cccc 99cc00 ffcc00 ff9900 ff6600 666699 969696 003366 339966 003300 333300 993300 993366 333399 333333';

const palette = PALETTE.split(' ');

/** A color by its name in stored codes, or null. */
export function formatColor(name: string): FormatColor | null {
  const known = COLOR_NAMES.find((n) => n === name);
  if (known) return { name: known, css: NAMED[known] };
  const index = Number(/^Color (\d+)$/.exec(name)?.[1] ?? 0);
  return index >= 1 && index <= palette.length ? { name, css: `#${palette[index - 1]}` } : null;
}
