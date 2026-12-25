/** More or fewer decimals in a number format code, as the toolbar's buttons give them. */
import { type FormatSection, MAX_FORMAT_CODE_LENGTH, parseFormatCode } from './code.js';

/** How many decimals a section shows, or null for one that has none to change (dates, fractions, text). */
function decimalsOf(section: FormatSection): number | null {
  if (section.kind === 'general') return 0;
  if (section.kind !== 'number' && section.kind !== 'scientific') return null;
  return section.tokens.filter((t) => t.t === 'digit' && t.part === 'dec').length;
}

function withDecimals(section: FormatSection, count: number): string {
  const { tokens } = section;
  const added = count === 0 ? '' : `.${'0'.repeat(count)}`;
  if (section.kind === 'general') return tokens.map((t) => (t.t === 'general' ? `0${added}` : t.raw)).join('');
  const isDecimal = (i: number) => tokens[i].t === 'digit' && (tokens[i] as { part: string }).part === 'dec';
  const now = decimalsOf(section)!;
  const point = tokens.findIndex((t) => t.t === 'point');
  // Where new zeros go: after the last decimal, else the point, else the last digit before any scaling comma
  const last = tokens.reduce((at, t, i) => (isDecimal(i) || (t.t === 'digit' && t.part === 'int') || t.t === 'point' ? i : at), -1);
  let seen = 0;
  return tokens
    .map((token, i) => {
      if (i === point && count === 0) return '';
      if (isDecimal(i) && ++seen > count) return '';
      if (i !== last || count <= now) return token.raw;
      return token.raw + (point < 0 ? added : '0'.repeat(count - now));
    })
    .join('');
}

/**
 * A code with `delta` more (negative: fewer) decimals in each of its number
 * sections, and how many the first of them has then. Null for a code without
 * decimals to change: dates, fractions, text.
 *
 * @param max - The most decimals to go up to; a code that has more keeps them
 */
export function changeCodeDecimals(code: string, delta: number, max = 30): { code: string; decimals: number } | null {
  const parsed = parseFormatCode(code);
  if (!parsed) return null;
  let decimals: number | null = null;
  const sections = parsed.numbers.map((section) => {
    const now = decimalsOf(section);
    const next = now === null ? null : Math.max(0, Math.min(Math.max(max, now), now + delta));
    decimals ??= next;
    return next === null || next === now ? section.tokens.map((t) => t.raw).join('') : withDecimals(section, next);
  });
  if (decimals === null) return null;
  if (parsed.text) sections.push(parsed.text.tokens.map((t) => t.raw).join(''));
  const changed = sections.join(';');
  return changed.length > MAX_FORMAT_CODE_LENGTH ? { code, decimals: decimalsOf(parsed.numbers[0]) ?? 0 } : { code: changed, decimals };
}
