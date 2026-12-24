import { describe, expect, it } from 'vitest';
import { type SelectionRange, type SheetValidation, refToCoord } from '../../types.js';
import { oneSheet, run, workbookView } from '../../objects/__tests__/view.js';
import { changeValidation, removeValidation, setValidation } from '../commands.js';

const at = (ref: string): SelectionRange => {
  const [a, b = a] = ref.split(':');
  return { start: refToCoord(a), end: refToCoord(b) };
};
const rule = (id: string, ...ranges: string[]): SheetValidation => ({ id, ranges: ranges.map(at), type: 'whole', operator: 'greaterThan', formula1: '=A1' });

describe('validation commands', () => {
  const wb = oneSheet({ validations: [rule('a', 'B1:B9'), rule('b', 'D1')] });

  it('put a rule on part of another, which keeps the rest', () => {
    const next = run(wb, setValidation(workbookView(wb), 's', rule('c', 'B4:D4', 'D1')));
    expect(next.sheets[0].validations!.map((r) => [r.id, r.ranges])).toEqual([
      ['a', [at('B1:B3'), at('B5:B9')]],
      ['c', [at('B4:D4'), at('D1')]],
    ]);
  });

  it('replace a rule with the same id, also by fewer cells', () => {
    const next = run(wb, setValidation(workbookView(wb), 's', rule('a', 'B2')));
    expect(next.sheets[0].validations![0].ranges).toEqual([at('B2')]);
  });

  it('change a rule on the cells it has by now', () => {
    const next = run(wb, changeValidation('s', 'a', (r) => ({ ...r, ranges: [at('J9')], formula1: '=5' })));
    expect(next.sheets[0].validations![0]).toEqual({ ...rule('a', 'B1:B9'), formula1: '=5' });
    expect(changeValidation('s', 'gone', (r) => r).plan(workbookView(wb))).toBeNull();
  });

  it('take validation out of a range', () => {
    expect(run(wb, removeValidation('s', at('A3:Z99'))).sheets[0].validations!.map((r) => r.ranges)).toEqual([[at('B1:B2')], [at('D1')]]);
    expect(run(wb, removeValidation('s', at('A1:J20'))).sheets[0].validations).toBeUndefined();
    expect(removeValidation('s', at('H1')).plan(workbookView(wb))).toBeNull();
  });

  it('follow rows inserted before they are made, formulas of other sheets too', () => {
    const two = { ...wb, sheets: [...wb.sheets, { id: 'o', name: 'O', rows: 9, cols: 9, cells: {} }] };
    const insert = { axis: 'row' as const, kind: 'insert' as const, index: 0, count: 1 };
    const command = setValidation(workbookView(two), 's', { ...rule('c', 'F1'), formula1: '=O!A1' });
    expect(run(two, command.follow!('s', insert)!).sheets[0].validations![2]).toMatchObject({ ranges: [at('F2')], formula1: '=O!A1' });
    expect(run(two, command.follow!('o', insert)!).sheets[0].validations![2]).toMatchObject({ ranges: [at('F1')], formula1: '=O!A2' });
  });
});
