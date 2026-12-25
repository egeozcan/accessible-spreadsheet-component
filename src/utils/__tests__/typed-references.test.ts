import fc from 'fast-check';
import { describe, expect, it } from 'vitest';
import type { SortOperation, StructureOperation } from '../../collab/operations.js';
import { moveOpenText } from '../../grid/open-text.js';
import { TR_TR } from '../../locale/locale.js';
import { canonicalizeFormula, localizeFormula } from '../formula-locale.js';
import { typedReferences } from '../typed-references.js';

const refs = (formula: string) => typedReferences(formula).map(({ start, end }) => formula.slice(start, end));

describe('references in what is being typed', () => {
  it('are found up to what can not be read', () => {
    expect(refs('=B3&"')).toEqual(['B3']);
    expect(refs('=IF(B3>2,"yes","n')).toEqual(['B3']);
    expect(refs("=B3+'Oth")).toEqual(['B3']);
    expect(refs('=B3+Other!')).toEqual(['B3']);
    expect(refs('=B3+#')).toEqual(['B3']);
    expect(refs('=B3+$')).toEqual(['B3']);
    expect(refs('=B3:$')).toEqual(['B3']);
    expect(refs('=B3:$B')).toEqual(['B3']);
    expect(refs('=Main!B3:$')).toEqual(['Main!B3']);
    expect(refs('=B3+Sales[')).toEqual(['B3']);
  });

  it('are not looked for in a string, a sheet name or a bracket that is open', () => {
    expect(refs('=B3&"see B4 and B5')).toEqual(['B3']);
    expect(refs("=B3+'Q1 B4")).toEqual(['B3']);
    expect(refs('=B3+Sales[Q1')).toEqual(['B3']);
    expect(refs('=B3+Q1!')).toEqual(['B3']);
    expect(refs('=B3&"a ""B4"" ')).toEqual(['B3']);
  });

  it('are found after what is wrong in the middle', () => {
    expect(refs('=IF($,B3,A1:B2)')).toEqual(['B3', 'A1:B2']);
    expect(refs("=$+LOG10(B3)+'It''s'!A1:B2&\"B9\"+A1:Main!B2+Sales[B7]+1:3")).toEqual(['B3', "'It''s'!A1:B2", 'A1', 'Main!B2', '1:3']);
    expect(refs('no B3')).toEqual([]);
  });
});

/** A piece of a formula; a reference is moved as a whole, and can't be known before it is all there */
type Piece = { text: string; ref?: boolean };
const cell = fc.record({ col: fc.constantFrom('A', 'B', '$C', 'AB'), row: fc.integer({ min: 1, max: 60 }), abs: fc.boolean() }).map((c) => `${c.col}${c.abs ? '$' : ''}${c.row}`);
const ref: fc.Arbitrary<Piece> = fc
  .tuple(fc.constantFrom('', '', 'Main!', "'My sheet'!", "'It''s B4'!", 'Q1!'), fc.oneof(cell, fc.tuple(cell, cell).map((c) => c.join(':')), fc.constantFrom('A:B', '3:$9')))
  .map(([sheet, text]) => ({ text: sheet + text, ref: true }));
const literal: fc.Arbitrary<Piece> = fc
  .constantFrom('"x"', '"see B4"', '"a ""B4"" b"', "\"it's\"", '""', '1.5', '2E3', 'TRUE', 'Sales[Amount]', 'Sales[[#Headers],[B7]:[B9]]', 'Sales[@[It\'\'s]]', '#N/A', '#REF!', '#DIV/0!', 'rate', '{1,2;3,4}', '-7%', 'A1#')
  .map((text) => (text === 'A1#' ? { text, ref: true } : { text }));
const operand: fc.Arbitrary<Piece[]> = fc.letrec<{ operand: Piece[] }>((tie) => ({
  operand: fc.oneof(
    { depthSize: 'small', withCrossShrink: true },
    fc.oneof(ref, literal).map((p) => [p]),
    fc.tuple(tie('operand'), fc.constantFrom('+', '&', '>=', '<>', ' * ', '-', '^', '='), tie('operand')).map(([a, op, b]) => [...a, { text: op }, ...b]),
    fc.tuple(fc.constantFrom('SUM(', 'IF( ', '(', 'LOG10('), fc.array(tie('operand'), { minLength: 1, maxLength: 3 })).map(([name, args]) => [
      // `LOG10` reads as a cell before its bracket is there
      { text: name, ref: name === 'LOG10(' },
      ...args.flatMap((arg, i) => (i ? [{ text: ',' }, ...arg] : arg)),
      { text: ')' },
    ])
  ),
})).operand;

const names = { sheetName: (id: string) => ({ m: 'Main', s: 'My sheet', i: "It's B4", q: 'Q1' })[id] };
const over = fc.oneof(
  fc.record({ sheet: fc.constantFrom('m', 's', 'i', 'q'), axis: fc.constantFrom('row' as const, 'col' as const), kind: fc.constantFrom('insert' as const, 'delete' as const), index: fc.integer({ min: 0, max: 12 }), count: fc.integer({ min: 1, max: 3 }) }).map(
    (op): StructureOperation => ({ type: 'structure', ...op })
  ),
  fc.constantFrom('m', 's', 'i').map((sheet) => ({ type: 'renameSheet' as const, sheet, name: 'New one' })),
  fc.constant<SortOperation>({ type: 'sort', sheet: 'm', range: { start: { row: 38, col: 0 }, end: { row: 40, col: 30 } }, keys: [{ col: 0, direction: 'ascending' }], hasHeader: false, targets: [38, 39, 40], order: [40, 39, 38] })
);

describe('a formula that is half typed when cells move', () => {
  it.each([['', null], [' in Turkish', TR_TR]])('is what the whole one becomes, up to there%s', (_, locale) => {
    fc.assert(
      fc.property(operand, over, (pieces, op) => {
        const move = (text: string, marks: number[] = []) => moveOpenText({ sheet: 'm', key: '40:25', text, marks }, op, names, locale);
        const written = (text: string) => (locale ? localizeFormula(text, locale) : text);
        const formula = written('=' + pieces.map((p) => p.text).join(''));
        const whole = move(formula);
        if (!whole) return;
        // The whole one moves as a stored one does
        const canonical = (text: string) => (locale ? canonicalizeFormula(text, locale).text : text);
        expect(canonical(whole.text)).toBe(moveOpenText({ sheet: 'm', key: '40:25', text: canonical(formula), marks: [] }, op, names, null)!.text);
        let [from, to] = [1, 1];
        for (const piece of pieces) {
          const start = from;
          from += piece.text.length;
          to = move(formula, [from])!.marks[0];
          for (let cut = piece.ref ? from : start + 1; cut <= from; cut++) {
            const typed = move(formula.slice(0, cut), [cut])!;
            const rest = whole.text.slice(to - (from - cut));
            expect(typed.text + rest).toBe(whole.text);
            expect(typed.marks).toEqual([typed.text.length]);
          }
        }
      }),
      { numRuns: 400 }
    );
  });

  it('is never more than its references changed, whatever is typed', () => {
    const op: StructureOperation = { type: 'structure', sheet: 'm', axis: 'row', kind: 'insert', index: 0, count: 1 };
    const junk = fc.array(fc.constantFrom('B3', 'A1:', '$', '#', '"', "'", '!', '[', ']', '(', ')', '{', 'Main!', 'x', '.', '1', '\\', ' ', ':', 'ı', '¤', '@')).map((parts) => '=' + parts.join(''));
    fc.assert(
      fc.property(junk, fc.nat(40), (text, at) => {
        const mark = Math.min(at, text.length);
        const moved = moveOpenText({ sheet: 'm', key: '5:1', text, marks: [mark] }, op, names, null)!;
        const bare = (part: string) => part.replace(/\d+/g, '').toUpperCase();
        expect(bare(moved.text)).toBe(bare(text));
        expect(bare(moved.text.slice(0, moved.marks[0]))).toBe(bare(text.slice(0, mark)));
      }),
      { numRuns: 2000 }
    );
  });
});
