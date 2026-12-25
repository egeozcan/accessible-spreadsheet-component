import { describe, expect, it } from 'vitest';
import { TR_TR } from '../../locale/locale.js';
import { cycleReference, isReferencePosition, shiftFormula } from '../formula-text.js';

describe('isReferencePosition', () => {
  it('is after an operator, a bracket or a separator of a formula', () => {
    for (const text of ['=', '=A1+', '=SUM(', '=SUM(A1,', '=SUM(A1, ', '={1;', '=A1<']) {
      expect(isReferencePosition(text, text.length, null), text).toBe(true);
    }
    for (const text of ['', 'A+', '=A1', '=SUM(A1)', '="x"']) expect(isReferencePosition(text, text.length, null), text).toBe(false);
    expect(isReferencePosition('=A1+B1', 4, null)).toBe(true);
    expect(isReferencePosition('=A1', 0, null)).toBe(false);
  });

  it('takes the separators of the locale', () => {
    expect(isReferencePosition('=TOPLA(A1;', 10, TR_TR)).toBe(true);
    expect(isReferencePosition('=TOPLA(1,', 9, TR_TR)).toBe(false);
  });
});

describe('cycleReference', () => {
  it('goes through the four modes', () => {
    let text = '=A1';
    const seen: string[] = [];
    for (let i = 0; i < 4; i++) seen.push((text = cycleReference(text, text.length)!.text));
    expect(seen).toEqual(['=$A$1', '=A$1', '=$A1', '=A1']);
  });

  it('changes the reference at the caret, or just before it', () => {
    expect(cycleReference('=A1+B2', 2)).toEqual({ text: '=$A$1+B2', start: 1, before: 2, after: 4 });
    expect(cycleReference('=A1+B2', 6)?.text).toBe('=A1+$B$2');
    expect(cycleReference('=A1+B2+1', 8)).toBeNull();
    expect(cycleReference('=LOG10(1)', 6)).toBeNull();
  });
});

describe('shiftFormula', () => {
  it('shifts relative references of formulas only', () => {
    expect(shiftFormula('=A1+$B$2', 1, 1)).toBe('=B2+$B$2');
    expect(shiftFormula('A1', 1, 1)).toBe('A1');
  });
});
