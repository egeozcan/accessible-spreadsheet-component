/**
 * Format codes as a locale's reader writes them (Turkish `gg.aa.yyyy`,
 * `#.##0,00`) and back to the en-US form they are stored in. Like formulas,
 * codes are localised only where they are shown or typed, and in the TEXT
 * function of a workbook with a calculation locale.
 */
import { EN_US, type LocaleDefinition } from '../locale/locale.js';
import { type FormatCodeProblem, type FormatSection, type FormatToken, readFormatCode } from './code.js';
import { CANONICAL_CODE_SYNTAX, type FormatCodeSyntax, codeSyntaxOf } from './syntax.js';

/** Characters that mean something in a code of any syntax. */
const SPECIAL = /[0#?%@/;"\\_*[\]]/;

const dateLetters = ({ year, month, day, hour, minute, second }: FormatCodeSyntax): string[] =>
  [year, month, day, hour, minute, second].map((letter) => letter.toLowerCase());

/** Text that was unquoted in one syntax, for another: escaped where it would mean something there. */
function bareText(text: string, section: FormatSection, syntax: FormatCodeSyntax): string {
  const letters = [...dateLetters(syntax), 'e', 'b', 'g'];
  return [...text]
    .map((c) => {
      const digits = section.kind === 'number' || section.kind === 'scientific' || section.kind === 'fraction';
      const special = c === syntax.decimal || c === syntax.group ? digits : c !== '/' && c !== '%' && SPECIAL.test(c);
      return special || letters.includes(c.toLowerCase()) ? `\\${c}` : c;
    })
    .join('');
}

function print(token: FormatToken, section: FormatSection, syntax: FormatCodeSyntax): string {
  switch (token.t) {
    case 'text':
      return token.bare ? bareText(token.raw, section, syntax) : token.raw;
    case 'point':
      return syntax.decimal;
    case 'group':
    case 'scale':
      return syntax.group;
    case 'subsecond':
      return syntax.decimal + '0'.repeat(token.digits);
    case 'general':
      return syntax.general;
    case 'dayPeriod':
      return token.short ? token.raw : syntax.dayPeriod;
    case 'date': {
      // An era shows nothing, so nothing is lost where its letter is a day (Turkish `g`)
      if (token.unit === 'era') return dateLetters(syntax).includes('g') ? '' : token.raw;
      if (token.unit === 'buddhist' || (/^e/i.test(token.raw) && !dateLetters(syntax).includes('e'))) return token.raw;
      const letters = syntax[token.unit].repeat(token.length);
      return token.elapsed ? `[${letters}]` : letters;
    }
    case 'color': {
      const index = /^Color (\d+)$/.exec(token.color.name);
      return index ? `[${syntax.colors.Color ?? 'Color'} ${index[1]}]` : `[${syntax.colors[token.color.name] ?? token.color.name}]`;
    }
    case 'condition':
      return `[${token.op}${String(token.value).replace('.', syntax.decimal)}]`;
    default:
      return token.raw;
  }
}

function convert(code: string, from: FormatCodeSyntax, to: FormatCodeSyntax): { code: string; problem: FormatCodeProblem | null } {
  const parsed = readFormatCode(code, from);
  if ('reason' in parsed) return { code, problem: parsed };
  const sections = parsed.text ? [...parsed.numbers, parsed.text] : parsed.numbers;
  return { code: sections.map((s) => s.tokens.map((t) => print(t, s, to)).join('')).join(';'), problem: null };
}

/** A stored code as a locale's reader writes it: `yyyy-mm-dd` is `yyyy-aa-gg` in Turkish. A code that can't be read is left as it is. */
export function localizeFormatCode(code: string, locale: LocaleDefinition): string {
  return locale === EN_US ? code : convert(code, CANONICAL_CODE_SYNTAX, codeSyntaxOf(locale)).code;
}

const cache = new WeakMap<LocaleDefinition, Map<string, { code: string; problem: FormatCodeProblem | null }>>();

/**
 * A code typed in a locale, as it is stored. `problem` tells what can't be
 * read and where in the typed text; `code` is that text then.
 */
export function canonicalizeFormatCode(text: string, locale: LocaleDefinition): { code: string; problem: FormatCodeProblem | null } {
  let known = cache.get(locale);
  if (!known) cache.set(locale, (known = new Map()));
  let result = known.get(text);
  if (!result) {
    if (known.size >= 1000) known.clear();
    result = locale === EN_US ? { code: text, problem: problemOf(text) } : convert(text, codeSyntaxOf(locale), CANONICAL_CODE_SYNTAX);
    known.set(text, result);
  }
  return { ...result };
}

function problemOf(code: string): FormatCodeProblem | null {
  const parsed = readFormatCode(code);
  return 'reason' in parsed ? parsed : null;
}
