import { describe, it, expect } from 'vitest';
import {
  adjustFormulaForStructureChange as adjust,
  renameIsCaptured,
  renameNameInFormula,
  shiftFormulaReferences,
} from '../references.js';
import { nextSheetName, validateSheetName } from '../sheet-names.js';

const insertRow = { axis: 'row' as const, kind: 'insert' as const, index: 1, count: 1 };
const deleteRow = { axis: 'row' as const, kind: 'delete' as const, index: 1, count: 1 };

describe('Unicode names and Turkish İ in reference rewriting', () => {
  it('renames a Unicode name written in any case of İ, keeping ı apart', () => {
    expect(renameNameInFormula('=A1*KDV_Oranı+kdv_oranı', 'KDV_Oranı', 'Vergi')).toBe('=A1*Vergi+Vergi');
    expect(renameNameInFormula('=İNDİRİM+indirim+INDIRIM', 'İndirim', 'Iskonto')).toBe('=Iskonto+Iskonto+Iskonto');
    expect(renameNameInFormula('=KDV_ORANI', 'KDV_Oranı', 'Vergi')).toBe('=KDV_ORANI');
    expect(renameNameInFormula('=İkiKat(2)', 'ikikat', 'Üçkat')).toBe('=Üçkat(2)');
    expect(renameNameInFormula('="KDV_Oranı"&KDV_Oranı', 'KDV_Oranı', 'Vergi')).toBe('="KDV_Oranı"&Vergi');
  });

  it('sees a rename captured by a LET variable that differs only in İ', () => {
    expect(renameIsCaptured('=LET(vergi,1,KDV_Oranı+vergi)', 'KDV_Oranı', 'VERGİ')).toBe(true);
    expect(renameIsCaptured('=LET(vergı,1,KDV_Oranı+vergı)', 'KDV_Oranı', 'VERGI')).toBe(false);
    // ıf is no IF, so a call of it can be renamed to ıf
    const isFunction = (name: string) => name === 'IF';
    expect(renameIsCaptured('=double(1)', 'double', 'ıf', isFunction)).toBe(false);
    expect(renameIsCaptured('=double(1)', 'double', 'if', isFunction)).toBe(true);
  });

  it('keeps Unicode names and unquoted Unicode sheet names through structure changes', () => {
    expect(adjust('=SUM(KDV_Oranı,A5)*Şube2', insertRow)).toBe('=SUM(KDV_Oranı,A6)*Şube2');
    expect(adjust('=Satış!A5+İndirim', deleteRow, { formulaSheet: 'Özet', changedSheet: 'satış' })).toBe(
      '=Satış!A4+İndirim'
    );
    expect(adjust('=İSTANBUL!A5+A5', insertRow, { formulaSheet: 'Özet', changedSheet: 'istanbul' })).toBe(
      '=İSTANBUL!A6+A5'
    );
    expect(adjust('=A5', insertRow, { formulaSheet: 'İstanbul', changedSheet: 'ISTANBUL' })).toBe('=A6');
    expect(adjust('=A5', insertRow, { formulaSheet: 'ıstanbul', changedSheet: 'ISTANBUL' })).toBe('=A5');
    expect(shiftFormulaReferences('=Satış!A1*KDV_Oranı', 1, 0)).toBe('=Satış!A2*KDV_Oranı');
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
