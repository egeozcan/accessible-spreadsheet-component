// @vitest-environment node
import { describe, expect, it } from 'vitest';
import { type DataTableInputs, dataTable, isDataTable, readDataTable } from '../data-table.js';
import { area, at, testBook } from './helpers.js';

/** Inputs in B1 and B2; a formula in D4, values in E4:G4 and D5:D7. */
const CELLS = { B1: '2', B2: '3', D4: '=B1*10+B2', E4: '1', F4: '2', G4: '3', D5: '7', D6: '8', D7: '9' };

function make(range: string, inputs: DataTableInputs, more: Record<string, string> = {}, without: string[] = []) {
  const cells: Record<string, string> = { ...CELLS, ...more };
  for (const ref of without) delete cells[ref];
  const { view, engine } = testBook(cells);
  const result = dataTable(view, view.sheet('main')!, area(range), inputs);
  if ('problem' in result) return result;
  // What the formula fills is what was selected
  const { cell, formula } = result;
  const data = engine.getSheetData('Main');
  const key = `${cell.row}:${cell.col}`;
  data.set(key, { rawValue: formula, displayValue: '', type: 'text' });
  engine.updateData(data, [key], 'Main');
  engine.recalculateAffected([key], 'Main');
  const { start, end } = area(range);
  expect(engine.spillRange(key, 'Main')).toEqual({ rows: end.row - start.row, cols: end.col - start.col });
  return result;
}

describe('the formula of a data table', () => {
  const both = { row: at('B1'), col: at('B2') };

  it('names the inputs, and no size where the values end', () => {
    expect(make('D4:G7', both)).toEqual({ cell: at('E5'), formula: '=TABLE(B1,B2)' });
    expect(make('D4:G7', { col: at('B2') })).toMatchObject({ formula: '=TABLE(,B2)' });
    expect(make('D4:G7', { row: { ...at('B1'), sheet: 'main' }, col: null })).toMatchObject({ formula: '=TABLE(B1,)' });
  });

  it('has a size where the selection ends elsewhere than the values', () => {
    expect(make('D4:G6', both)).toMatchObject({ formula: '=TABLE(B1,B2,2)' });
    expect(make('D4:F7', both)).toMatchObject({ formula: '=TABLE(B1,B2,,2)' });
    expect(make('D4:H8', both)).toMatchObject({ formula: '=TABLE(B1,B2,4,4)' });
    expect(make('D4:G7', both, {}, ['F4'])).toMatchObject({ formula: '=TABLE(B1,B2,,3)' });
  });

  it('counts spilled values', () => {
    expect(make('D4:G7', both, { D5: '=SEQUENCE(3)' }, ['D6', 'D7'])).toMatchObject({ formula: '=TABLE(B1,B2)' });
  });

  it('can be made again where it is', () => {
    expect(make('D4:G7', both, { E5: '=TABLE(B2,B1)' })).toMatchObject({ formula: '=TABLE(B1,B2)' });
    expect(make('D4:G7', both, { E5: '=table( B2 , B1 , 2 )' })).toMatchObject({ formula: '=TABLE(B1,B2)' });
  });

  it.each([
    ['a single row', 'D4:G4', both, {}, { problem: 'too-small' }],
    ['no input', 'D4:G7', {}, {}, { problem: 'no-input' }],
    ['an input on another sheet', 'D4:G7', { row: { ...at('B1'), sheet: 'other' } }, {}, { problem: 'input-sheet', input: 'row' }],
    ['an input in the table', 'D4:G7', { row: at('B1'), col: at('F6') }, {}, { problem: 'input-inside', input: 'col' }],
    ['no formula in the corner', 'D4:G7', both, { D4: '' }, { problem: 'no-formula', range: area('D4') }],
    ['no formulas above', 'D4:G7', { col: at('B2') }, { E4: '', F4: '', G4: '' }, { problem: 'no-formula', range: area('E4:G4') }],
    ['no values above', 'D4:G7', both, { E4: '', F4: '', G4: '' }, { problem: 'no-values', input: 'row', range: area('E4:G4') }],
    ['no values to the left', 'D4:G7', both, { D5: '', D6: '', D7: '' }, { problem: 'no-values', input: 'col', range: area('D5:D7') }],
    ['a value in the way', 'D4:G7', both, { F6: 'x' }, { problem: 'occupied', room: { cell: at('F6') } }],
    ['a value in the way of the table there', 'D4:G7', both, { E5: '=TABLE(B2,B1)', F6: 'x' }, { problem: 'occupied', room: { cell: at('F6') } }],
    ['another spill in the way', 'D4:G7', both, { F5: '=SEQUENCE(2)' }, { problem: 'occupied', room: { cell: at('F5') } }],
  ])('refuses %s', (_, range, inputs, more, problem) => {
    expect(make(range, inputs, more, Object.keys(more).filter((ref) => (more as Record<string, string>)[ref] === ''))).toEqual(problem);
  });
});

describe('changing a data table', () => {
  it('reads the inputs of a formula, as references or names', () => {
    expect(readDataTable('=TABLE(B1,B2)')).toEqual({ row: 'B1', col: 'B2' });
    expect(readDataTable('= table(, $B$2, , 3)')).toEqual({ row: null, col: 'B2' });
    expect(readDataTable('=TABLE(rate,)')).toEqual({ row: 'rate', col: null });
  });

  it('leaves alone what it can’t show', () => {
    for (const formula of ['=SUM(B1,B2)', '=TABLE(OFFSET(A1,1,1),B2)', '=TABLE(B1:B2,B3)', '=TABLE(,)', '=TABLE(B1,B2)+1', '=TABLE(', 'TABLE(B1,B2)']) {
      expect(readDataTable(formula), formula).toBeNull();
    }
    expect(isDataTable('=TABLES(1)')).toBe(false);
  });

  it('takes the place of its own results only', () => {
    const { view } = testBook({ ...CELLS, E5: '=TABLE(B1,B2)', G7: 'x' });
    const sheet = view.sheet('main')!;
    const inputs = { row: at('B1'), col: at('B2') };
    const own = (cell: { row: number; col: number }) => cell.row === 4 && cell.col === 4;
    expect(dataTable(view, sheet, area('D4:F6'), inputs, own)).toEqual({ cell: at('E5'), formula: '=TABLE(B1,B2,2,2)' });
    expect(dataTable(view, sheet, area('D4:F6'), inputs, () => false)).toEqual({ problem: 'occupied', room: { cell: at('E5') } });
    expect(dataTable(view, sheet, area('D4:G7'), inputs, own)).toEqual({ problem: 'occupied', room: { cell: at('G7') } });
  });
});
