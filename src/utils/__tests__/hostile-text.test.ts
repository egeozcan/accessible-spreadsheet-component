import { describe, expect, it } from 'vitest';
import { expectLinear } from '../../__tests__/growth.js';
import { excerpt } from '../../comments/words.js';
import { parseColor } from '../../formats/contrast.js';
import { parseFormatCode } from '../../formats/code.js';
import { TR_TR } from '../../locale/locale.js';
import { parseDelimited } from '../delimited.js';
import { literalFor } from '../literal.js';
import { canonicalLiteral, parseInput, parseLocalInput } from '../input-parse.js';
import { lineBreaks, onOneLine, plainBreaks, saidLines } from '../line-breaks.js';
import { seriesFor } from '../series.js';

/** Texts of one or two characters many times over, with something at the end that keeps them from being what they start as. */
const TEXTS = ['1', '1,', '.1', '1.', ' ', '\t', '\n', '\r\n ', 'a ', '%', '% ', '-', '"', "'", '(', 'a1', '9 ', '₺', '$', '#', '1:', '1-', 'é'].flatMap((unit) =>
  ['', '%', '$', '₺', 'rgb(', '="'].flatMap((start) => ['', 'x', '.', '%'].map((end) => (n: number) => start + unit.repeat(n) + end))
);

/** All of them at once: that one of them takes long is enough. */
const all = (read: (text: string) => unknown) => expectLinear((n) => TEXTS.forEach((text) => void read(text(n))), 5000);

describe('text from outside is read in the time its length takes', () => {
  it.each<[string, (text: string) => unknown]>([
    ['typed input', parseInput],
    ['typed input in a locale', (text) => parseLocalInput(text, TR_TR)],
    ['a pasted value', (text) => canonicalLiteral(text, TR_TR)],
    ['a value as it is stored', (text) => literalFor(text, 'text')],
    ['a color', parseColor],
    ['a format code', parseFormatCode],
    ['the cells of a fill', (text) => seriesFor([{ raw: text, number: null, isDate: false }])],
    ['lines', (text) => [plainBreaks(text), onOneLine(text), lineBreaks(text), saidLines(text)]],
    ['a comment', (text) => excerpt(text, 100)],
    ['tab separated text', (text) => parseDelimited(text, '\t')],
  ])('%s', (_what, read) => all(read));

  it('still reads what it did', () => {
    expect(['12.', '.5', '-1.5', '1.5e3', '1..5', '.', '1e'].map((text) => canonicalLiteral(text, TR_TR))).toEqual(['="12."', '=".5"', '="-1.5"', '="1.5e3"', '1..5', '.', '1e']);
    expect(['%15', '% 15', '-%15', '%-15', '% - 15', '-%-15'].map((text) => parseLocalInput(text, TR_TR)?.value)).toEqual(['0.15', '0.15', '-0.15', '-0.15', '-0.15', undefined]);
    const next = (...raws: string[]) => seriesFor(raws.map((raw) => ({ raw, number: null, isDate: false })))?.(raws.length);
    expect([next('Item 9'), next('Q09'), next('a1b2', 'a1b4'), next('Item 1', 'Other 2')]).toEqual(['Item 10', 'Q10', 'a1b6', undefined]);
    expect(parseColor('rgb(1, 2.5%, .5 / 50%)')).toEqual([1, 6, 1]);
  });
});
