import { describe, expect, it } from 'vitest';
import fc from 'fast-check';
import type { SelectionRange, SheetValidation } from '../../types.js';
import { refToCoord } from '../../types.js';
import { inRange } from '../../objects/collection.js';
import { testContext } from '../../objects/__tests__/context.js';
import { VALIDATIONS, carve, formulaAt, ruleAt } from '../rule.js';

const range = (text: string): SelectionRange => {
  const [a, b = a] = text.split(':');
  return { start: refToCoord(a), end: refToCoord(b) };
};
const rule = (id: string, ranges: string, more: Partial<SheetValidation> = {}): SheetValidation => ({
  id,
  ranges: ranges.split(' ').map(range),
  type: 'custom',
  formula1: '=A1>0',
  ...more,
});

describe('normalizing a rule', () => {
  const read = (input: object) => {
    const ctx = testContext();
    return { out: VALIDATIONS.normalize({ id: 'v', ranges: [range('A1:A9')], ...input }, ctx), problems: ctx.problems };
  };

  it('keeps what the type uses and leaves out defaults', () => {
    const { out } = read({
      type: 'whole',
      operator: 'between',
      formula1: '=1',
      formula2: '=9',
      values: ['x'],
      ignoreBlank: true,
      dropdown: true,
      prompt: { title: 'T', text: 'Say 1 to 9', more: 1 },
      error: { style: 'stop' },
      other: 1,
    });
    expect(out).toEqual({ id: 'v', ranges: [range('A1:A9')], type: 'whole', formula1: '=1', formula2: '=9', prompt: { title: 'T', text: 'Say 1 to 9' } });
    expect(read({ type: 'decimal', operator: 'lessThan', formula1: '=1', formula2: '=9' }).out).not.toHaveProperty('formula2');
    expect(read({ type: 'list', values: ['a', 'b'], dropdown: false, ignoreBlank: false }).out).toMatchObject({ values: ['a', 'b'], dropdown: false, ignoreBlank: false });
    expect(read({ type: 'any', prompt: { text: 'Hi' }, error: { style: 'warning', text: 'No' } }).out).toMatchObject({
      prompt: { text: 'Hi' },
      error: { style: 'warning', text: 'No' },
    });
  });

  it.each([
    [{ type: 'whole', formula1: '=1' }, 'o.formula2'],
    [{ type: 'custom' }, 'o.formula1'],
    [{ type: 'custom', formula1: 'A1' }, 'o.formula1'],
    [{ type: 'list', values: [] }, 'o.values'],
    [{ type: 'list' }, 'o.formula1'],
    [{ type: 'color' }, 'o.type'],
    [{ type: 'any', ranges: [] }, 'o.ranges'],
    [{ type: 'any', ranges: [range('A1:AZ1')] }, 'o.ranges[0]'],
  ])('refuses %j', (input, path) => {
    const { out, problems } = read(input);
    expect(out).toBeNull();
    expect(problems.join()).toContain(path);
  });
});

describe('structure changes', () => {
  const del = (r: SheetValidation, index: number, count: number, axis: 'row' | 'col' = 'row') => VALIDATIONS.adjust(r, { axis, kind: 'delete', index, count }, 'S');

  it('move ranges and formulas, those with the sheet name too', () => {
    const out = VALIDATIONS.adjust(rule('a', 'B2:B5 D2:D5', { formula1: '=AND(B2>A2,S!$C$9>0)' }), { axis: 'row', kind: 'insert', index: 0, count: 2 }, 'S')!;
    expect(out.ranges).toEqual(['B4:B7', 'D4:D7'].map(range));
    expect(out.formula1).toBe('=AND(B4>A4,S!$C$11>0)');
  });

  it('write the formulas for the first cell that is left', () => {
    expect(del(rule('a', 'B2:B5', { formula1: '=B2>A2' }), 1, 2)).toMatchObject({ ranges: [range('B2:B3')], formula1: '=B2>A2' });
    // The first range is deleted: they are written for the second
    expect(del(rule('a', 'B2:B3 D6:D9', { formula1: '=B2>A2' }), 1, 2)).toMatchObject({ ranges: [range('D4:D7')], formula1: '=D4>C4' });
    expect(del(rule('a', 'B2:B5'), 1, 4)).toBeNull();
  });

  it('give the same rule when nothing moves', () => {
    const r = rule('a', 'B2:B5');
    expect(VALIDATIONS.adjust(r, { axis: 'row', kind: 'insert', index: 20, count: 1 }, 'S')).toBe(r);
    expect(VALIDATIONS.fit(r, 100, 100)).toBe(r);
    expect(VALIDATIONS.fit(r, 3, 100)!.ranges).toEqual([range('B2:B3')]);
    expect(VALIDATIONS.fit(r, 1, 100)).toBeNull();
  });
});

describe('carve()', () => {
  it('takes cells out, and the formulas still say the same of each cell', () => {
    expect(carve(rule('a', 'A1:A9', { formula1: '=A1>$B$1' }), range('A1:C3'))).toMatchObject({ ranges: [range('A4:A9')], formula1: '=A4>$B$1' });
    const r = rule('a', 'A1:A9');
    expect(carve(r, range('B1:B9'))).toBe(r);
    expect(carve(r, range('A1:B20'))).toBeNull();
  });

  it('writes them for a range they can be written for', () => {
    // A cell above A5: from A1 there is none
    const out = carve(rule('a', 'A5:A9 A1:A3 C7:C8', { formula1: '=A4=1' }), range('A5:A9'))!;
    expect(out).toMatchObject({ formula1: '=C6=1', ranges: [range('C7:C8'), range('A1:A3')] });
  });

  const box = fc
    .tuple(fc.nat(9), fc.nat(9), fc.nat(5), fc.nat(5))
    .map(([row, col, h, w]): SelectionRange => ({ start: { row: row + 2, col: col + 2 }, end: { row: row + h + 2, col: col + w + 2 } }));

  it('leaves every other cell its rule, with the same formula', () => {
    fc.assert(
      fc.property(fc.array(box, { minLength: 1, maxLength: 4 }), box, (ranges, cut) => {
        const before: SheetValidation = { id: 'a', type: 'custom', ranges, formula1: '=SUM(A1:$B2)>C$1' };
        // Written for its first cell, two rows and columns away from any edge
        before.formula1 = formulaAt({ ...before, ranges: [{ start: { row: 2, col: 2 }, end: { row: 2, col: 2 } }] }, before.formula1!, ranges[0].start);
        const after = carve(before, cut);
        for (let row = 2; row < 18; row++) {
          for (let col = 2; col < 18; col++) {
            const had = ranges.some((r) => inRange(r, row, col));
            const has = after?.ranges.some((r) => inRange(r, row, col)) ?? false;
            expect(has).toBe(had && !inRange(cut, row, col));
            if (has) expect(formulaAt(after!, after!.formula1!, { row, col })).toBe(formulaAt(before, before.formula1!, { row, col }));
          }
        }
      })
    );
  });
});

describe('ruleAt()', () => {
  it('gives the rule with the lowest id', () => {
    const list = [rule('a', 'A5:A9 C1'), rule('b', 'A1:A6'), rule('c', 'A1:Z50')];
    const at = (ref: string) => ruleAt(list, refToCoord(ref))?.id;
    expect([at('A5'), at('A1'), at('C1'), at('D1'), at('A60')]).toEqual(['a', 'b', 'a', 'c', undefined]);
    expect(ruleAt([], { row: 0, col: 0 })).toBeNull();
  });
});
