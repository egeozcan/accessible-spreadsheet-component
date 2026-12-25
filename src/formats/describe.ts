/** A cell's format in words: "bold, red text, thick bottom border, format 0.00%". */
import type { Localization, MessageParams } from '../i18n/messages.js';
import type { FormatStrings } from '../i18n/ns/format.js';
import type { BorderEdge, CellFormat } from '../types.js';
import { BORDER_SIDES } from './borders.js';
import { colorWord } from './color-words.js';
import { localizeFormatCode } from './localize.js';
import { formatCodeOf } from './options.js';

type Text = { [K in keyof FormatStrings]: FormatStrings[K] extends string | { other: string } ? K : never }[keyof FormatStrings];

const say = (l10n: Localization, key: Text, params?: MessageParams) => l10n.t(l10n.strings.format[key], params);

/** What a color is called ("dark red"); its CSS text for one that can't be read. */
export function colorName(color: string, l10n: Localization): string {
  const found = colorWord(color);
  if (!found) return color;
  const name = l10n.t(l10n.strings.format.colors[found.word]);
  return found.shade ? say(l10n, found.shade === 'light' ? 'lightColor' : 'darkColor', { color: name }) : name;
}

/** "medium red" for a line: its style, with its color when it has one. */
export function edgeName(edge: BorderEdge, l10n: Localization): string {
  const style = l10n.t(l10n.strings.format.lineStyles[edge.style]);
  return edge.color === undefined ? style : say(l10n, 'coloredLine', { style, color: colorName(edge.color, l10n) });
}

/** Everything a format sets, each as a phrase of its own; empty for a cell without one. */
export function describeFormat(format: CellFormat | undefined, l10n: Localization): string[] {
  if (!format) return [];
  const out: string[] = [];
  for (const key of ['bold', 'italic', 'underline', 'strikethrough'] as const) if (format[key]) out.push(say(l10n, key));
  if (format.textColor) out.push(say(l10n, 'saidTextColor', { color: colorName(format.textColor, l10n) }));
  if (format.backgroundColor) out.push(say(l10n, 'saidFill', { color: colorName(format.backgroundColor, l10n) }));
  if (format.fontFamily) out.push(say(l10n, 'saidFont', { font: format.fontFamily }));
  if (format.fontSize) out.push(say(l10n, 'saidFontSize', { size: format.fontSize }));
  if (format.textAlign) out.push(say(l10n, ({ left: 'saidLeft', center: 'saidCenter', right: 'saidRight' } as const)[format.textAlign]));
  if (format.verticalAlign) out.push(say(l10n, ({ top: 'saidTop', middle: 'saidMiddle', bottom: 'saidBottom' } as const)[format.verticalAlign]));
  if (format.indent) out.push(say(l10n, 'saidIndent', { count: format.indent }));
  if (format.wrap) out.push(say(l10n, 'saidWrap'));
  const lines = BORDER_SIDES.flatMap((side) => (format.borders?.[side] ? [[side, edgeName(format.borders[side], l10n)] as const] : []));
  if (lines.length === 4 && lines.every(([, line]) => line === lines[0][1])) out.push(say(l10n, 'saidAllBorders', { line: lines[0][1] }));
  else for (const [side, line] of lines) out.push(say(l10n, ({ top: 'saidTopBorder', right: 'saidRightBorder', bottom: 'saidBottomBorder', left: 'saidLeftBorder' } as const)[side], { line }));
  if (format.numberFormat) {
    const code = formatCodeOf(format.numberFormat);
    out.push(say(l10n, 'saidNumberFormat', { code: l10n.explicit ? localizeFormatCode(code, l10n.locale) : code }));
  }
  return out;
}
