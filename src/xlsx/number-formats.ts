/**
 * Number formats: the grid's five kinds as format codes, and codes as the
 * nearest of the five. The converter asks only here.
 */
import type { NumberFormatOptions } from '../types.js';

/** The codes that files leave out, by id (ECMA-376 18.8.30). */
const BUILTIN: Readonly<Record<number, string>> = {
  0: 'General',
  1: '0',
  2: '0.00',
  3: '#,##0',
  4: '#,##0.00',
  5: '"$"#,##0_);\\("$"#,##0\\)',
  6: '"$"#,##0_);[Red]\\("$"#,##0\\)',
  7: '"$"#,##0.00_);\\("$"#,##0.00\\)',
  8: '"$"#,##0.00_);[Red]\\("$"#,##0.00\\)',
  9: '0%',
  10: '0.00%',
  11: '0.00E+00',
  12: '# ?/?',
  13: '# ??/??',
  // Shown in the date order of the reader's system; this is what it is in the file's own language
  14: 'm/d/yyyy',
  15: 'd-mmm-yy',
  16: 'd-mmm',
  17: 'mmm-yy',
  18: 'h:mm AM/PM',
  19: 'h:mm:ss AM/PM',
  20: 'h:mm',
  21: 'h:mm:ss',
  22: 'm/d/yyyy h:mm',
  37: '#,##0_);\\(#,##0\\)',
  38: '#,##0_);[Red]\\(#,##0\\)',
  39: '#,##0.00_);\\(#,##0.00\\)',
  40: '#,##0.00_);[Red]\\(#,##0.00\\)',
  41: '_(* #,##0_);_(* \\(#,##0\\);_(* "-"_);_(@_)',
  42: '_("$"* #,##0_);_("$"* \\(#,##0\\);_("$"* "-"_);_(@_)',
  43: '_(* #,##0.00_);_(* \\(#,##0.00\\);_(* "-"??_);_(@_)',
  44: '_("$"* #,##0.00_);_("$"* \\(#,##0.00\\);_("$"* "-"??_);_(@_)',
  45: 'mm:ss',
  46: '[h]:mm:ss',
  47: 'mm:ss.0',
  48: '##0.0E+0',
  49: '@',
};

/** The code a format id stands for without being listed, or undefined. */
export function builtinCode(id: number): string | undefined {
  return Object.prototype.hasOwnProperty.call(BUILTIN, id) ? BUILTIN[id] : undefined;
}

/** The id of a code that needs no listing: those that are the same in every language. */
export function builtinId(code: string): number | undefined {
  for (const id of [0, 1, 2, 3, 4, 9, 10, 11]) if (BUILTIN[id] === code) return id;
  return undefined;
}

const digits = (options: NumberFormatOptions, separated: boolean): string => {
  const decimals = Math.min(20, Math.max(0, Math.trunc(options.decimals ?? 2)));
  return (separated ? '#,##0' : '0') + (decimals > 0 ? `.${'0'.repeat(decimals)}` : '');
};
const quote = (text: string) => (text.includes('"') ? [...text].map((c) => `\\${c}`).join('') : `"${text}"`);

const DATE_TOKENS = /YYYY|YY|MM|M|DD|D|HH|H|mm|ss/g;

/** The format code of a format. */
export function formatCodeOf(options: NumberFormatOptions): string {
  switch (options.type) {
    case 'number':
      return digits(options, options.thousandsSep !== false);
    case 'currency': {
      const symbol = options.currencySymbol ?? '$';
      return (symbol ? quote(symbol) : '') + digits(options, options.thousandsSep !== false);
    }
    case 'percent':
      return `${digits(options, false)}%`;
    case 'scientific':
      return `${digits(options, false)}E+00`;
    case 'date': {
      const pattern = options.datePattern ?? 'YYYY-MM-DD';
      let out = '';
      let last = 0;
      const literal = (text: string) => text.replace(/[^/: ]+| +/g, (part) => (part.length === 1 && !/[\p{L}\p{N}]/u.test(part) ? `\\${part}` : /^ +$/.test(part) ? part.replace(/ /g, '\\ ') : quote(part)));
      for (const m of pattern.matchAll(DATE_TOKENS)) {
        out += literal(pattern.slice(last, m.index)) + m[0].toLowerCase();
        last = m.index! + m[0].length;
      }
      return out + literal(pattern.slice(last)) || 'General';
    }
  }
}

interface Piece {
  /** What it is: text to show, a date or time token, digits and their signs, or something with no counterpart */
  kind: 'text' | 'date' | 'digits' | 'other';
  text: string;
}

/** A code's first section (positive numbers) in pieces, and what the others are. */
function readCode(code: string): { pieces: Piece[]; rest: string } {
  const pieces: Piece[] = [];
  const push = (kind: Piece['kind'], text: string) => {
    const last = pieces[pieces.length - 1];
    if (last?.kind === kind && kind !== 'date' && kind !== 'other') last.text += text;
    else pieces.push({ kind, text });
  };
  let i = 0;
  while (i < code.length && code[i] !== ';') {
    const c = code[i];
    if (c === '"') {
      const end = code.indexOf('"', i + 1);
      push('text', code.slice(i + 1, end < 0 ? code.length : end));
      i = end < 0 ? code.length : end + 1;
    } else if (c === '\\') {
      push('text', code[i + 1] ?? '');
      i += 2;
    } else if (c === '_' || c === '*') {
      if (c === '*') push('other', c);
      i += 2;
    } else if (c === '[') {
      const end = code.indexOf(']', i);
      const inside = code.slice(i + 1, end < 0 ? code.length : end);
      if (inside.startsWith('$')) {
        const symbol = inside.slice(1).split('-')[0];
        if (symbol) push('text', symbol);
      } else if (/^(h+|m+|s+)$/i.test(inside)) {
        push('other', inside);
        push('date', inside.toLowerCase());
      } else push('other', inside);
      i = end < 0 ? code.length : end + 1;
    } else if (/[ymdhs]/i.test(c)) {
      let end = i + 1;
      while (code[end]?.toLowerCase() === c.toLowerCase()) end++;
      push('date', code.slice(i, end).toLowerCase());
      i = end;
    } else if (/^(AM\/PM|A\/P)/i.test(code.slice(i, i + 5))) {
      push('other', 'AM/PM');
      i += code[i + 1] === '/' ? 3 : 5;
    } else if (/^E[+-]/i.test(code.slice(i, i + 2))) {
      push('digits', code.slice(i, i + 2).toUpperCase());
      i += 2;
    } else if (/[0#?.,%]/.test(c)) {
      push('digits', c);
      i++;
    } else {
      push(/[@A-Za-z]/.test(c) ? 'other' : 'text', c);
      i++;
    }
  }
  return { pieces, rest: code.slice(i) };
}

/** A format code as the grid can show it. */
export interface ReadFormat {
  /** Undefined: shown as it is */
  options?: NumberFormatOptions;
  /** False when something shown differently in the file has no counterpart */
  exact: boolean;
  /** Whether it shows a date or a time */
  date: boolean;
}

/** The nearest format of the grid to a format code. */
export function optionsForCode(code: string): ReadFormat {
  const trimmed = code.trim();
  if (/^general$/i.test(trimmed) || trimmed === '' || trimmed === '@') return { exact: true, date: false };
  const { pieces, rest } = readCode(code);
  if (pieces.some((p) => p.kind === 'date')) return readDate(pieces, rest);
  const number = pieces.filter((p) => p.kind === 'digits');
  if (number.length === 0) return { exact: false, date: false };
  const text = number.map((p) => p.text).join('');
  // Fractions
  if (pieces.some((p) => p.kind === 'text' && p.text.includes('/'))) return { exact: false, date: false };
  const decimals = Math.min(20, (/\.([0#?]*)/.exec(text)?.[1] ?? '').length);
  const separated = /[0#?],[0#?]/.test(text);
  const options: NumberFormatOptions = { type: 'number' };
  const symbol = pieces.filter((p) => p.kind === 'text').map((p) => p.text).join('');
  if (/E[+-]/.test(text)) options.type = 'scientific';
  else if (text.includes('%')) options.type = 'percent';
  else {
    // A sign on its own can be a currency; words around a number are something else
    if (/\p{Sc}|^\s*\p{L}{1,3}\.?\s*$/u.test(symbol)) {
      options.type = 'currency';
      const leading = pieces[0].kind === 'text' ? pieces[0].text : symbol.trim();
      if (leading !== '$') options.currencySymbol = leading.slice(0, 8);
    }
    if (!separated) options.thousandsSep = false;
  }
  if (decimals !== 2) options.decimals = decimals;
  // The same when it is written again, and nothing but a minus sign for negative numbers
  const shape = (c: string) => readCode(c).pieces.map((p) => p.text).join('\u0000');
  const again = formatCodeOf(options);
  const positive = code.slice(0, code.length - rest.length);
  const exact = shape(positive) === shape(again) && (rest === '' || shape(rest.slice(1)) === shape(`-${again}`) || rest === ';@');
  return { options, exact, date: false };
}

function readDate(pieces: Piece[], rest: string): ReadFormat {
  let exact = rest === '' || rest === ';@';
  let pattern = '';
  const tokens = pieces.filter((p) => p.kind === 'date');
  const isMinutes = (piece: Piece): boolean => {
    const at = tokens.indexOf(piece);
    return tokens[at - 1]?.text.startsWith('h') || tokens[at + 1]?.text.startsWith('s');
  };
  for (const piece of pieces) {
    const { kind, text } = piece;
    if (kind === 'text') pattern += text;
    else if (kind === 'other') exact = false;
    else if (kind === 'digits') {
      // Fractions of a second; a full stop or comma is what it looks like
      if (/^[.,]$/.test(text)) pattern += text;
      else exact = false;
    } else {
      const length = Math.min(text.length, 4);
      const minutes = text[0] === 'm' && isMinutes(piece);
      let token = '';
      if (text[0] === 'y') token = length > 2 ? 'YYYY' : 'YY';
      else if (minutes) token = 'mm';
      else if (text[0] === 's') token = 'ss';
      else if (length <= 2) token = text.toUpperCase();
      else if (text[0] === 'm') token = 'MM';
      else if (text[0] === 'h') token = 'HH';
      if (token.toLowerCase() !== text) exact = false;
      pattern += token;
    }
  }
  pattern = pattern.replace(/^[\s,]+|\s+$/g, '').slice(0, 64);
  return { options: { type: 'date', datePattern: pattern || 'YYYY-MM-DD' }, exact, date: true };
}
