import { describe, it, expect } from 'vitest';
import { adjustFormulaForStructureChange as adjust } from '../references.js';
import { nextSheetName, validateSheetName } from '../sheet-names.js';

const insertRow = { axis: 'row' as const, kind: 'insert' as const, index: 1, count: 1 };

describe('Turkish İ in reference rewriting', () => {
  it('moves references to a sheet written in any case of İ, keeping ı apart', () => {
    expect(adjust("='İSTANBUL'!A5+A5", insertRow, { formulaSheet: 'Ozet', changedSheet: 'istanbul' })).toBe(
      "='İSTANBUL'!A6+A5"
    );
    expect(adjust('=A5', insertRow, { formulaSheet: 'İstanbul', changedSheet: 'ISTANBUL' })).toBe('=A6');
    expect(adjust('=A5', insertRow, { formulaSheet: 'ıstanbul', changedSheet: 'ISTANBUL' })).toBe('=A5');
  });
});

describe('Turkish İ in sheet names', () => {
  it('finds duplicates folding İ, keeping ı apart', () => {
    expect(validateSheetName('istanbul', ['İstanbul'])).toBe('There is already a sheet named "istanbul"');
    expect(validateSheetName('İSTANBUL', ['istanbul'])).toBe('There is already a sheet named "İSTANBUL"');
    expect(validateSheetName('ıstanbul', ['İstanbul'])).toBeNull();
  });

  it('skips names that are taken in any case', () => {
    expect(nextSheetName(['SHEET1'])).toBe('Sheet2');
  });
});
