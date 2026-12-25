/**
 * Number format codes (`#,##0.00;[Red]-#,##0.00`, `d mmm yyyy h:mm AM/PM`):
 * read into sections and tokens once and cached by text. `render.ts` turns a
 * value into text with the result; `localize.ts` and `decimals.ts` write
 * codes back from it.
 */
import { languageOf } from './language.js';
import { formatColor, type FormatColor } from './colors.js';
import { CANONICAL_CODE_SYNTAX, COLOR_NAMES, type FormatCodeSyntax } from './syntax.js';

/** The longest code Excel (and so a workbook) accepts. */
export const MAX_FORMAT_CODE_LENGTH = 255;

/**
 * Why a code can't be read:
 * - `quote`, `bracket`: a `"` or `[` that is never closed
 * - `escape`: nothing after a `\`, `_` or `*`
 * - `unknown-bracket`: `[…]` holds no color, condition, currency or elapsed time
 * - `condition`: in a third or fourth section, or a second one in the same section
 * - `comma`: a thousands separator among the decimals
 * - `mixed`: a date, a number and `@` can't be in the same section
 * - `word`: letters in a date code that need quotes
 * - `sections`: more than four; `text-section`: `@` in a section that isn't the last
 * - `too-long`: more than 255 characters
 */
export type FormatCodeReason =
  | 'quote'
  | 'bracket'
  | 'escape'
  | 'unknown-bracket'
  | 'condition'
  | 'comma'
  | 'mixed'
  | 'word'
  | 'sections'
  | 'text-section'
  | 'too-long';

/** What is wrong with a code, and where (0-based index into it). */
export interface FormatCodeProblem {
  reason: FormatCodeReason;
  position: number;
}

export type ConditionOperator = '<' | '<=' | '>' | '>=' | '=' | '<>';

export type DateUnit = 'year' | 'month' | 'day' | 'hour' | 'minute' | 'second' | 'buddhist' | 'era';

type TokenKind =
  /** Shown as it is; `bare` when written without quotes or `\` */
  | { t: 'text'; text: string; bare: boolean }
  /** `[$€-407]`: a currency symbol (may be empty) and the language of the section's names */
  | { t: 'symbol'; text: string; language?: string }
  /** `_x`: a space as wide as x */
  | { t: 'space'; char: string }
  /** `*x`: x as often as the cell's width allows */
  | { t: 'fill'; char: string }
  | { t: 'digit'; char: '0' | '#' | '?'; part: 'int' | 'dec' | 'exp' | 'num' | 'den' }
  | { t: 'point' | 'group' | 'scale' | 'percent' | 'slash' | 'general' | 'at' | 'ignored' }
  /** `E+` shows the sign of every exponent, `E-` only a minus */
  | { t: 'exp'; plus: boolean }
  /** The fixed denominator of `# ?/16` */
  | { t: 'den'; value: number }
  | { t: 'date'; unit: DateUnit; length: number; elapsed: boolean }
  /** Fractions of a second: `.000` after `ss` */
  | { t: 'subsecond'; digits: number }
  | { t: 'dayPeriod'; short: boolean; upper: boolean }
  | { t: 'color'; color: FormatColor }
  | { t: 'condition'; op: ConditionOperator; value: number };

/** One part of a code, with its text (`raw`) and position. */
export type FormatToken = TokenKind & { raw: string; at: number };

export type SectionKind = 'general' | 'number' | 'scientific' | 'fraction' | 'date' | 'text' | 'literal';

export interface FormatSection {
  kind: SectionKind;
  tokens: readonly FormatToken[];
  color?: FormatColor;
  condition?: { op: ConditionOperator; value: number };
  /** BCP-47 tag of the language of its month and day names */
  language?: string;
  /** Thousands separators */
  group: boolean;
  /** Powers of ten the value is shown larger by: 2 for each `%`, -3 for each scaling comma */
  shift: number;
}

export interface ParsedFormat {
  code: string;
  /** What numbers are shown with, up to three; empty for a code that is only for text */
  numbers: readonly FormatSection[];
  /** What text is shown with; null for a code that shows it as it is */
  text: FormatSection | null;
}

class CodeError extends Error {
  constructor(readonly problem: FormatCodeProblem) {
    super(problem.reason);
  }
}

function fail(reason: FormatCodeReason, position: number): never {
  throw new CodeError({ reason, position });
}

/** Tokens as they come, before a section tells what its commas, points, slashes and `m`s mean. */
type RawToken =
  | FormatToken
  | ({ raw: string; at: number } & (
      | { t: 'comma' | 'decimal' | 'end' }
      /** Digits other than a leading 0: text, or a fixed denominator */
      | { t: 'number' }
      /** An unquoted letter that means nothing */
      | { t: 'letter' }
    ));

const startsWith = (code: string, i: number, word: string): boolean => code.slice(i, i + word.length).toLowerCase() === word.toLowerCase();

const CONDITION = /^(<=|>=|<>|=|<|>)\s*([-+]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[-+]?\d+)?)$/i;

function bracket(content: string, raw: string, at: number, syntax: FormatCodeSyntax): FormatToken {
  if (content.startsWith('$')) {
    const dash = content.indexOf('-');
    const text = dash < 0 ? content.slice(1) : content.slice(1, dash);
    const language = dash < 0 ? undefined : languageOf(content.slice(dash + 1));
    return { t: 'symbol', text, ...(language ? { language } : {}), raw, at };
  }
  const lower = content.toLowerCase();
  for (const unit of ['hour', 'minute', 'second'] as const) {
    if (lower !== '' && lower === syntax[unit].repeat(lower.length)) return { t: 'date', unit, length: lower.length, elapsed: true, raw, at };
  }
  const condition = CONDITION.exec(content.replace(syntax.decimal, '.'));
  if (condition) return { t: 'condition', op: condition[1] as ConditionOperator, value: Number(condition[2]), raw, at };
  for (const name of COLOR_NAMES) {
    if (lower === name.toLowerCase() || lower === syntax.colors[name]?.toLowerCase()) return { t: 'color', color: formatColor(name)!, raw, at };
  }
  const indexed = /^(\D+?)\s*(\d+)$/.exec(lower);
  if (indexed && (indexed[1] === 'color' || indexed[1] === syntax.colors.Color?.toLowerCase())) {
    const color = formatColor(`Color ${Number(indexed[2])}`);
    if (color) return { t: 'color', color, raw, at };
  }
  // Digits of other scripts: shown as European ones
  if (/^(dbnum|natnum)\d+/.test(lower)) return { t: 'ignored', raw, at };
  return fail('unknown-bracket', at);
}

function scan(code: string, syntax: FormatCodeSyntax): RawToken[] {
  const out: RawToken[] = [];
  // A locale's own letters go before the ones for Excel's other years
  const letters = new Map<string, DateUnit>([['e', 'year'], ['b', 'buddhist'], ['g', 'era']]);
  // The month last, so that a letter shared with the minutes is the month until its section says otherwise
  for (const unit of ['year', 'day', 'hour', 'minute', 'second', 'month'] as const) letters.set(syntax[unit].toLowerCase(), unit);
  let i = 0;
  const push = (length: number, token: TokenKind | { t: 'comma' | 'decimal' | 'end' | 'number' | 'letter' }): void => {
    out.push({ ...token, raw: code.slice(i, i + length), at: i } as RawToken);
    i += length;
  };
  while (i < code.length) {
    const c = String.fromCodePoint(code.codePointAt(i)!);
    const lower = c.toLowerCase();
    if (c === '"') {
      const end = code.indexOf('"', i + 1);
      if (end < 0) fail('quote', i);
      push(end + 1 - i, { t: 'text', text: code.slice(i + 1, end), bare: false });
    } else if (c === '\\' || c === '_' || c === '*') {
      if (i + 1 >= code.length) fail('escape', i);
      const char = String.fromCodePoint(code.codePointAt(i + 1)!);
      push(1 + char.length, c === '\\' ? { t: 'text', text: char, bare: false } : { t: c === '_' ? 'space' : 'fill', char });
    } else if (c === '[') {
      const end = code.indexOf(']', i);
      if (end < 0) fail('bracket', i);
      const raw = code.slice(i, end + 1);
      out.push(bracket(raw.slice(1, -1), raw, i, syntax));
      i = end + 1;
    } else if (c === ';') push(1, { t: 'end' });
    else if (c === '@') push(1, { t: 'at' });
    else if (c === '%') push(1, { t: 'percent' });
    else if (c === '/') push(1, { t: 'slash' });
    else if (c === syntax.decimal) push(1, { t: 'decimal' });
    else if (c === syntax.group) push(1, { t: 'comma' });
    else if (c === '0' || c === '#' || c === '?') push(1, { t: 'digit', char: c, part: 'int' });
    else if (/[1-9]/.test(c)) push(/^[1-9]+/.exec(code.slice(i))![0].length, { t: 'number' });
    else if (startsWith(code, i, syntax.general)) push(syntax.general.length, { t: 'general' });
    else if (startsWith(code, i, 'General')) push(7, { t: 'general' });
    else if (startsWith(code, i, syntax.dayPeriod)) push(syntax.dayPeriod.length, { t: 'dayPeriod', short: false, upper: true });
    else if (startsWith(code, i, 'AM/PM')) push(5, { t: 'dayPeriod', short: false, upper: true });
    else if (startsWith(code, i, 'A/P')) push(3, { t: 'dayPeriod', short: true, upper: c === 'A' });
    else if (lower === 'e' && /[-+]/.test(code[i + 1] ?? '')) push(2, { t: 'exp', plus: code[i + 1] === '+' });
    else {
      const unit = letters.get(lower);
      if (unit) {
        let length = 1;
        while (code[i + length]?.toLowerCase() === lower) length++;
        // `e` is the year in full
        push(length, { t: 'date', unit, length: lower === 'e' && unit === 'year' && syntax.year.toLowerCase() !== 'e' ? 4 : length, elapsed: false });
      } else push(c.length, /[a-z]/i.test(c) ? { t: 'letter' } : { t: 'text', text: c, bare: true });
    }
  }
  return out;
}

/** A token that means nothing special where it is, as text. */
const asText = ({ raw, at }: { raw: string; at: number }): FormatToken => ({ t: 'text', text: raw, bare: true, raw, at });

function readDate(tokens: RawToken[]): FormatToken[] {
  const out: FormatToken[] = [];
  /** The unit before this place, whatever text or `AM/PM` is between */
  let before: DateUnit | null = null;
  for (let i = 0; i < tokens.length; i++) {
    const token = tokens[i];
    switch (token.t) {
      case 'letter':
        if (tokens[i + 1]?.t === 'letter') fail('word', token.at);
        out.push(asText(token));
        break;
      case 'decimal': {
        const last = out[out.length - 1];
        let digits = 0;
        while (last?.t === 'date' && last.unit === 'second') {
          const next = tokens[i + 1 + digits];
          if (next?.t !== 'digit' || next.char !== '0') break;
          digits++;
        }
        if (digits > 3) fail('mixed', tokens[i + 4].at);
        if (digits > 0) {
          out.push({ t: 'subsecond', digits, raw: token.raw + '0'.repeat(digits), at: token.at });
          i += digits;
        } else out.push(asText(token));
        break;
      }
      case 'date': {
        let { unit } = token;
        if (unit === 'month' && token.length <= 2) {
          const after = tokens.slice(i + 1).find((t) => t.t === 'date' || t.t === 'digit');
          if (before === 'hour' || (after?.t === 'date' && after.unit === 'second')) unit = 'minute';
        }
        before = unit;
        out.push({ ...token, unit });
        break;
      }
      case 'digit':
      case 'general':
      case 'at':
        return fail('mixed', token.at);
      case 'comma':
      case 'slash':
      case 'percent':
      case 'exp':
      case 'number':
        out.push(asText(token));
        break;
      default:
        out.push(token as FormatToken);
    }
  }
  return out;
}

/** The slash of a fraction: digits before it, digits or a number after it. Else -1. */
const fractionSlash = (tokens: RawToken[]): number =>
  tokens.findIndex((t, i) => t.t === 'slash' && tokens[i - 1]?.t === 'digit' && (tokens[i + 1]?.t === 'digit' || tokens[i + 1]?.t === 'number'));

function readFraction(tokens: RawToken[], slash: number): FormatToken[] {
  let from = slash;
  while (tokens[from - 1]?.t === 'digit') from--;
  let to = slash + 1;
  let fixed = '';
  if (tokens[to].t === 'number') {
    while (tokens[to] && (tokens[to].t === 'number' || tokens[to].raw === '0')) fixed += tokens[to++].raw;
    if (fixed.length > 7) fail('mixed', tokens[slash + 1].at);
  } else while (tokens[to]?.t === 'digit') to++;
  const extra = tokens.slice(to).find((t) => t.t === 'digit' || t.t === 'decimal' || t.t === 'exp');
  if (extra) fail('mixed', extra.at);
  const digits = (list: RawToken[], part: 'num' | 'den') => list.map((t) => ({ ...t, part }) as FormatToken);
  return [
    ...readNumber(tokens.slice(0, from)),
    ...digits(tokens.slice(from, slash), 'num'),
    tokens[slash] as FormatToken,
    ...(fixed ? [{ t: 'den' as const, value: Number(fixed), raw: fixed, at: tokens[slash + 1].at }] : digits(tokens.slice(slash + 1, to), 'den')),
    ...readNumber(tokens.slice(to)),
  ];
}

function readNumber(tokens: RawToken[]): FormatToken[] {
  const out: FormatToken[] = [];
  let part: 'int' | 'dec' | 'exp' = 'int';
  let placed = false;
  tokens.forEach((token, i) => {
    switch (token.t) {
      case 'digit':
        placed = true;
        out.push({ ...token, part });
        break;
      case 'decimal':
        out.push(part === 'int' ? { ...token, t: 'point' } : asText(token));
        if (part === 'int') part = 'dec';
        break;
      case 'comma': {
        const last = out[out.length - 1]?.t;
        if (part === 'exp' || (last !== 'digit' && last !== 'group' && last !== 'scale')) {
          out.push(asText(token));
          break;
        }
        // Between digits: thousands separators. After the last one: shown in thousands
        const end = tokens.findIndex((t, j) => j > i && (t.t === 'decimal' || t.t === 'exp'));
        const more = tokens.slice(i + 1, end < 0 ? undefined : end).some((t) => t.t === 'digit');
        if (more && part === 'dec') fail('comma', token.at);
        out.push({ ...token, t: more ? 'group' : 'scale' });
        break;
      }
      case 'exp':
        if (!placed || part === 'exp' || tokens[i + 1]?.t !== 'digit') fail('mixed', token.at);
        part = 'exp';
        out.push(token);
        break;
      case 'general':
      case 'at':
        fail('mixed', token.at);
        break;
      case 'letter':
      case 'number':
      case 'slash':
        out.push(asText(token));
        break;
      default:
        out.push(token as FormatToken);
    }
  });
  return out;
}

/** A section without digits or dates: text around `General`, `@` or nothing. */
function readPlain(tokens: RawToken[]): FormatToken[] {
  const general = tokens.some((t) => t.t === 'general');
  return tokens.map((token) => {
    if (token.t === 'at' && general) fail('mixed', token.at);
    if (token.t === 'percent' && general) return token;
    if (token.t === 'letter' || token.t === 'number' || token.t === 'comma' || token.t === 'decimal' || token.t === 'slash' || token.t === 'percent' || token.t === 'exp') {
      return asText(token);
    }
    return token as FormatToken;
  });
}

function readSection(tokens: RawToken[], index: number): FormatSection {
  const has = (t: RawToken['t']) => tokens.some((token) => token.t === t);
  const slash = fractionSlash(tokens);
  const [kind, read]: [SectionKind, FormatToken[]] =
    has('date') || has('dayPeriod')
      ? ['date', readDate(tokens)]
      : has('digit')
        ? slash >= 0
          ? ['fraction', readFraction(tokens, slash)]
          : [has('exp') ? 'scientific' : 'number', readNumber(tokens)]
        : [has('general') ? 'general' : has('at') ? 'text' : 'literal', readPlain(tokens)];
  const section: FormatSection = { kind, tokens: read, group: false, shift: 0 };
  for (const token of read) {
    if (token.t === 'color') section.color ??= token.color;
    else if (token.t === 'symbol' && token.language) section.language ??= token.language;
    else if (token.t === 'group') section.group = true;
    else if (token.t === 'scale') section.shift -= 3;
    else if (token.t === 'percent') section.shift += 2;
    else if (token.t === 'condition') {
      if (index > 1 || section.condition) fail('condition', token.at);
      section.condition = { op: token.op, value: token.value };
    }
  }
  return section;
}

/** Read a code written in `syntax`. Not cached. */
export function readFormatCode(code: string, syntax: FormatCodeSyntax = CANONICAL_CODE_SYNTAX): ParsedFormat | FormatCodeProblem {
  try {
    if (code.length > MAX_FORMAT_CODE_LENGTH) fail('too-long', MAX_FORMAT_CODE_LENGTH);
    const parts: RawToken[][] = [[]];
    for (const token of scan(code, syntax)) {
      if (token.t !== 'end') parts[parts.length - 1].push(token);
      else if (parts.push([]) > 4) fail('sections', token.at);
    }
    const last = parts.length - 1;
    const sections = parts.map((tokens, i) => {
      const at = tokens.find((t) => t.t === 'at');
      if (at && i < last) fail('text-section', at.at);
      return readSection(tokens, i);
    });
    const text = sections.length === 4 || sections[last].kind === 'text' ? sections.pop()! : null;
    return { code, numbers: sections, text };
  } catch (e) {
    if (e instanceof CodeError) return e.problem;
    throw e;
  }
}

const cache = new Map<string, ParsedFormat | FormatCodeProblem>();
const CACHE_SIZE = 1000;

function read(code: string): ParsedFormat | FormatCodeProblem {
  let result = cache.get(code);
  if (!result) {
    if (cache.size >= CACHE_SIZE) cache.clear();
    result = readFormatCode(code);
    cache.set(code, result);
  }
  return result;
}

/** A stored code, read (once per text); null when it can't be (`formatCodeProblem()` says why). */
export function parseFormatCode(code: string): ParsedFormat | null {
  const result = read(code);
  return 'reason' in result ? null : result;
}

/** What is wrong with a stored code, and where; null for one that can be read. */
export function formatCodeProblem(code: string): FormatCodeProblem | null {
  const result = read(code);
  return 'reason' in result ? result : null;
}
