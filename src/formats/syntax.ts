/** How number format codes are written: the English words of stored codes, or a locale's own. */
import type { FormatCodeWords, LocaleDefinition } from '../locale/locale.js';

/** The color names of format codes, as stored. */
export const COLOR_NAMES = ['Black', 'Blue', 'Cyan', 'Green', 'Magenta', 'Red', 'White', 'Yellow'] as const;

export interface FormatCodeSyntax extends FormatCodeWords {
  decimal: string;
  group: string;
}

/** The syntax codes are stored in: that of an English Excel. `m` is a month, or minutes beside hours or seconds. */
export const CANONICAL_CODE_SYNTAX: FormatCodeSyntax = {
  decimal: '.',
  group: ',',
  year: 'y',
  month: 'm',
  day: 'd',
  hour: 'h',
  minute: 'm',
  second: 's',
  general: 'General',
  dayPeriod: 'AM/PM',
  colors: Object.fromEntries([...COLOR_NAMES, 'Color'].map((name) => [name, name])),
};

/** The syntax a locale's reader types codes in. */
export function codeSyntaxOf(locale: LocaleDefinition): FormatCodeSyntax {
  return { ...CANONICAL_CODE_SYNTAX, ...locale.formatCode, decimal: locale.number.decimal, group: locale.number.group };
}

/** Whether dates are written with the English letters, where `e`, `b` and `g` mean something too. */
export function hasEnglishLetters(syntax: FormatCodeSyntax): boolean {
  return (['year', 'month', 'day', 'hour', 'minute', 'second'] as const).every((unit) => syntax[unit] === CANONICAL_CODE_SYNTAX[unit]);
}
