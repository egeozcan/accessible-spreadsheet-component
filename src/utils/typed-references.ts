/**
 * The references in formula text that is still being typed. The tokenizer
 * reads nothing of `=B3&"`, `=B3+'Oth` or `=B3+$`; here everything up to what
 * can't be read counts, so that what is typed can follow its cells while rows,
 * columns and sheets change.
 */
import { type Token, ERROR_CODE_LIST, structEnd, tokenizeFormula } from '../engine/parser.js';

/** Text from `start` to `end` */
export interface TextSpan {
  start: number;
  end: number;
}

const WORD = String.raw`[\p{L}\p{N}_$.\\]+`;
const STRING = /"[^"]*(?:""[^"]*)*"/y;
/** `Sheet2!A1:B2`, `'My sheet'!A:A`, a name, a number. What follows a `:` is another one when it has a sheet of its own */
const OPERAND = new RegExp(String.raw`(?:'[^']+(?:''[^']*)*'!|[\p{L}_][\p{L}\p{N}_.]*!)?${WORD}(?::${WORD}(?![\p{L}\p{N}_$.\\!]))?`, 'uy');
const RANGE_END = new RegExp(String.raw`:${WORD}$`, 'u');
const CALL = /[ \t]*\(/y;

const matchAt = (re: RegExp, text: string, at: number): string => {
  re.lastIndex = at;
  return re.exec(text)?.[0] ?? '';
};

function tokensOf(text: string): Token[] | null {
  try {
    return tokenizeFormula(text);
  } catch {
    return null;
  }
}

/**
 * Where the references are in formula text (`=...`, canonical) that may be
 * unfinished, in order. A string, a quoted sheet name or a bracket that isn't
 * closed ends the search: what looks like a reference in it is text.
 */
export function typedReferences(formula: string): TextSpan[] {
  if (!formula.startsWith('=')) return [];
  const spans = (tokens: Token[], from: number) => tokens.flatMap((t) => (t.type === 'REF' ? [{ start: from + t.start, end: from + t.end }] : []));
  const whole = tokensOf(formula.slice(1));
  if (whole) return spans(whole, 1);
  const out: TextSpan[] = [];
  for (let i = 1; i < formula.length; ) {
    const ch = formula[i];
    if (ch === '"') {
      const string = matchAt(STRING, formula, i);
      if (!string) return out;
      i += string.length;
    } else if (ch === '[') {
      const end = structEnd(formula, i);
      if (end < 0) return out;
      i = end;
    } else if (ch === '#') {
      const rest = formula.slice(i, i + 8).toUpperCase();
      i += ERROR_CODE_LIST.find((code) => rest.startsWith(code))?.length ?? 1;
    } else {
      let operand = matchAt(OPERAND, formula, i);
      if (!operand) {
        if (ch === "'") return out;
        i++;
        continue;
      }
      if (formula[i + operand.length] === '!') {
        // A sheet's name, with no reference yet
        i += operand.length + 1;
        continue;
      }
      // Whether it is a reference can depend on whether it is called: `LOG10(`
      const read = (text: string, end = i + text.length) => tokensOf(text + matchAt(CALL, formula, end));
      const unended = operand.replace(RANGE_END, '');
      let tokens = read(operand);
      // `B3:$`, on its way to `B3:$B$4`
      if (!tokens && unended !== operand) tokens = read((operand = unended));
      out.push(...spans(tokens ?? [], i));
      i += operand.length;
    }
  }
  return out;
}

/**
 * Formula text with each reference replaced by what `move` makes of it
 * (`=B3` to `=B4`), and all the rest left as it is.
 *
 * @param marks - Places in the text, like the caret: they stay beside the same characters
 * @param formula - The canonical form of `text`, when that is written in a reader's syntax: the same length, with other separators
 */
export function moveTypedReferences(text: string, move: (reference: string) => string, marks: readonly number[] = [], formula = text): { text: string; marks: number[] } {
  let out = '';
  let last = 0;
  const places = [...marks];
  for (const { start, end } of typedReferences(formula)) {
    const moved = move(`=${formula.slice(start, end)}`).slice(1);
    if (moved === formula.slice(start, end)) continue;
    out += text.slice(last, start);
    marks.forEach((mark, i) => {
      if (mark >= end) places[i] = mark - end + out.length + moved.length;
      else if (mark > start) places[i] = out.length + Math.min(mark - start, moved.length);
    });
    out += moved;
    last = end;
  }
  return { text: out + text.slice(last), marks: places };
}
