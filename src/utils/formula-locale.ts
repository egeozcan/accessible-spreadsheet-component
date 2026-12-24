/**
 * Formula text in a locale's syntax and back. Stored formulas are canonical
 * (`=SUM(A1,1.5)`, `{1,2;3,4}`); a Turkish reader writes `=SUM(A1;1,5)` and
 * `{1\2;3\4}`. Only number literals and separators change: strings, quoted
 * sheet names, identifiers (`T.TEST`, `KDV_Oranı`), error literals, function
 * names and TRUE/FALSE are copied as they are.
 *
 * The scanner is lenient and never throws, because half-typed and invalid
 * formulas are stored too.
 */
import { ERROR_CODE_LIST, IDENT_RE, MAX_STORED_FORMULA_LENGTH, structEnd } from '../engine/parser.js';
import { CANONICAL_FORMULA_SYNTAX, type FormulaSyntax, type LocaleDefinition } from '../locale/locale.js';

/** Something in locale formula text that has no canonical meaning. */
export interface FormulaTextProblem {
  /**
   * `stray-decimal-separator`: the locale's decimal separator outside a
   * number, typically an argument separator pasted from en-US
   * (`=IF(A1>0,1,2)` in tr)
   */
  code: 'stray-decimal-separator';
  /** Offset of the character in the text */
  index: number;
}

const IDENT = new RegExp(IDENT_RE.source, IDENT_RE.flags);

function isDigit(ch: string | undefined): boolean {
  return ch !== undefined && ch >= '0' && ch <= '9';
}

function sameSyntax(a: FormulaSyntax, b: FormulaSyntax): boolean {
  return a.decimal === b.decimal && a.argSep === b.argSep && a.arrayCol === b.arrayCol && a.arrayRow === b.arrayRow;
}

/** Whether a value (an operand, not an operator or a closing bracket) starts at `i`, after any spaces. */
function startsValueAfter(text: string, i: number): boolean {
  i = afterSpaces(text, i);
  if (i >= text.length) return false;
  return !/[)}+\-*/^&=<>%;:,!\\]/.test(text[i]);
}

/** Index after a literal opened by `quote` at `start` (a doubled quote escapes it), or the end of an unterminated one. */
function skipQuoted(text: string, start: number, quote: string): number {
  let i = start + 1;
  while (i < text.length) {
    if (text[i] === quote) {
      if (text[i + 1] === quote) {
        i += 2;
        continue;
      }
      return i + 1;
    }
    i++;
  }
  return i;
}

/** `structEnd()` of every `[` from `at` on that is closed. */
function structEnds(text: string, at: number): Map<number, number> {
  const ends = new Map<number, number>();
  const open: number[] = [];
  for (let i = at; i < text.length; i++) {
    const ch = text[i];
    if (ch === "'") i++;
    else if (ch === '[') open.push(i);
    else if (ch === ']' && open.length > 0) ends.set(open.pop()!, i + 1);
  }
  return ends;
}

/** Where the next character is that isn't a space. */
function afterSpaces(text: string, i: number): number {
  while (i < text.length && /\s/.test(text[i])) i++;
  return i;
}

function convertStruct(text: string, from: FormulaSyntax, to: FormulaSyntax): string {
  if (from.argSep === to.argSep) return text;
  let out = '';
  let depth = 0;
  /** The last character that isn't a space */
  let before = '';
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (ch === "'") {
      out += text.slice(i, i + 2);
      before = '';
      i++;
      continue;
    }
    if (ch === '[') depth++;
    else if (ch === ']') depth--;
    const between = ch === from.argSep && depth === 1 && before === ']' && text[afterSpaces(text, i + 1)] === '[';
    out += between ? to.argSep : ch;
    if (!/\s/.test(ch)) before = ch;
  }
  return out;
}

/**
 * Rewrite formula text from one syntax to the other. `problems`, when given,
 * collects the `from` decimal separators found outside numbers.
 */
function convert(text: string, from: FormulaSyntax, to: FormulaSyntax, problems?: FormulaTextProblem[]): string {
  let out = '';
  let i = 0;
  /** Open `(` and `{`, innermost last: separators inside `{` are array separators */
  const stack: string[] = [];
  /** How many of each are in it */
  const open: Record<string, number> = { '(': 0, '{': 0 };
  /** Where brackets end, once one was found that doesn't: looking from each of many takes too long */
  let ends: Map<number, number> | null = null;
  /** Whether the last significant thing was an operand, after which a value cannot start */
  let afterOperand = false;

  while (i < text.length) {
    const ch = text[i];
    const inArray = stack[stack.length - 1] === '{';

    if (/\s/.test(ch)) {
      out += ch;
      i++;
      continue;
    }

    if (ch === '"' || ch === "'") {
      const end = skipQuoted(text, i, ch);
      out += text.slice(i, end);
      i = end;
      // A quoted sheet name is followed by `!` and a reference; a string is a value
      afterOperand = ch === '"';
      continue;
    }

    // The brackets of a structured reference: column names are never changed, only
    // what separates one inner bracket from the next (`Sales[[#Headers],[Amount]]`)
    let end = -1;
    if (ch === '[') {
      end = ends ? (ends.get(i) ?? -1) : structEnd(text, i);
      if (end < 0) ends ??= structEnds(text, i);
    }
    if (end > 0) {
      out += convertStruct(text.slice(i, end), from, to);
      i = end;
      afterOperand = true;
      continue;
    }

    // Separators. In an array, a separator that could also start an identifier
    // (`\` in tr) is one only after a value: `{1\2}` but `{\name}`.
    if (inArray && (ch === from.arrayCol || ch === from.arrayRow)) {
      IDENT.lastIndex = i;
      if (afterOperand || !IDENT.test(text)) {
        out += ch === from.arrayCol ? to.arrayCol : to.arrayRow;
        i++;
        afterOperand = false;
        continue;
      }
    } else if (!inArray && ch === from.argSep) {
      out += to.argSep;
      i++;
      afterOperand = false;
      continue;
    }

    // Numbers: digits, or the decimal separator and a digit where a value can start
    if (isDigit(ch) || (ch === from.decimal && isDigit(text[i + 1]) && !afterOperand)) {
      let j = i;
      while (isDigit(text[j])) j++;
      // A decimal separator belongs to the number when a digit follows it, or
      // when what follows cannot start another value (`1,)`, `1,+2`): tr
      // `0,$B2` and `1, 2` are a number and a stray `,`, not `0.` and `$B2`
      if (text[j] === from.decimal && (isDigit(text[j + 1]) || /^[eE][+-]?[0-9]/.test(text.slice(j + 1, j + 4)) || !startsValueAfter(text, j + 1))) {
        j++;
        while (isDigit(text[j])) j++;
      }
      let number = text.slice(i, j);
      const exp = /^[eE][+-]?[0-9]+/.exec(text.slice(j));
      if (exp) j += exp[0].length;
      number = number.replace(from.decimal, to.decimal) + (exp ? exp[0] : '');
      out += number;
      i = j;
      afterOperand = true;
      continue;
    }

    if (ch === from.decimal) {
      problems?.push({ code: 'stray-decimal-separator', index: i });
      out += ch;
      i++;
      afterOperand = false;
      continue;
    }

    if (ch === '#') {
      const rest = text.slice(i, i + 8).toUpperCase();
      const code = ERROR_CODE_LIST.find((c) => rest.startsWith(c));
      const length = code ? code.length : 1;
      out += text.slice(i, i + length);
      i += length;
      // An error literal is a value; a lone `#` is the spill operator after one (`A1#`)
      afterOperand = !!code || afterOperand;
      continue;
    }

    IDENT.lastIndex = i;
    const ident = IDENT.exec(text);
    if (ident) {
      out += ident[0];
      i += ident[0].length;
      afterOperand = true;
      continue;
    }

    if (ch === '(' || ch === '{') {
      stack.push(ch);
      open[ch]++;
    } else if (ch === ')' || ch === '}') {
      const opener = ch === ')' ? '(' : '{';
      if (open[opener] > 0) {
        let closed: string;
        do open[(closed = stack.pop()!)]--;
        while (closed !== opener);
      }
    }
    out += ch;
    i++;
    afterOperand = ch === ')' || ch === '}' || ch === '%';
  }
  return out;
}

/**
 * A canonical formula as a reader of `locale` writes it: `=SUM(A1,1.5)` is
 * `=SUM(A1;1,5)` in tr, `={1,2;3,4}` is `={1\2;3\4}`. Text that is not a
 * formula (no leading `=`) is returned as it is, and so is everything in
 * en-US and text that is too long to be a formula.
 */
export function localizeFormula(canonical: string, locale: LocaleDefinition): string {
  if (!canonical.startsWith('=') || canonical.length > MAX_STORED_FORMULA_LENGTH || sameSyntax(locale.formula, CANONICAL_FORMULA_SYNTAX)) return canonical;
  return convert(canonical, CANONICAL_FORMULA_SYNTAX, locale.formula);
}

/**
 * Formula text written in `locale`'s syntax as the canonical formula to store,
 * with what in it has no canonical meaning. Never throws: invalid and
 * half-typed formulas are converted as far as they go. In tr, a `,` that
 * cannot be a decimal separator (`=IF(A1>0,1,2)`, pasted from en-US) is kept
 * as `,` and reported, so an editor can ask for `;` instead of storing it.
 */
export function canonicalizeFormula(
  text: string,
  locale: LocaleDefinition
): { text: string; problems: FormulaTextProblem[] } {
  if (!text.startsWith('=') || text.length > MAX_STORED_FORMULA_LENGTH || sameSyntax(locale.formula, CANONICAL_FORMULA_SYNTAX)) return { text, problems: [] };
  const problems: FormulaTextProblem[] = [];
  return { text: convert(text, locale.formula, CANONICAL_FORMULA_SYNTAX, problems), problems };
}
