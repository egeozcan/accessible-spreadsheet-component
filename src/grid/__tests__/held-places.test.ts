import { describe, expect, it, vi } from 'vitest';
import { TR_TR } from '../../locale/locale.js';
import { parseA1Range } from '../../utils/conditional-format.js';
import { HeldPlaces, type PlaceChange, movedText } from '../held-places.js';

const cell = (row: number, col: number) => ({ start: { row, col }, end: { row, col } });
const rows = (index: number, count: number, kind: 'insert' | 'delete' = 'insert', sheet = 's1'): PlaceChange => ({ type: 'structure', sheet, kind, axis: 'row', index, count });
const why = () => 'Bo deleted it';

describe('held places', () => {
  it('go along with rows and columns of their sheet', () => {
    const places = new HeldPlaces();
    const place = places.hold('s1', { start: { row: 2, col: 1 }, end: { row: 4, col: 1 } });
    places.follow(rows(0, 2), why);
    places.follow(rows(0, 5, 'insert', 's2'), why);
    places.follow(rows(4, 1, 'delete'), why);
    expect(place.range).toEqual({ start: { row: 4, col: 1 }, end: { row: 5, col: 1 } });
    expect(place.cell).toEqual({ row: 4, col: 1 });
    expect(place.gone).toBe('');
  });

  it('say once why they are gone, and stay where they were', () => {
    const places = new HeldPlaces();
    const gone = vi.fn();
    const place = places.hold('s1', cell(3, 0), { gone });
    const other = places.hold('s2', cell(3, 0), { gone });
    places.follow(rows(2, 3, 'delete'), why);
    places.follow(rows(0, 1), why);
    expect(gone).toHaveBeenCalledTimes(1);
    expect(place).toMatchObject({ gone: 'Bo deleted it', cell: { row: 3, col: 0 } });
    places.follow({ type: 'removeSheet', sheet: 's2' }, () => 'the sheet went');
    expect(other.gone).toBe('the sheet went');
  });

  it('go along with the content of a cell in a sort only when asked to', () => {
    const places = new HeldPlaces();
    const content = places.hold('s1', cell(1, 0), { sorted: true });
    const place = places.hold('s1', cell(1, 0));
    const outside = places.hold('s1', cell(1, 5), { sorted: true });
    const range = { start: { row: 0, col: 0 }, end: { row: 2, col: 1 } };
    places.follow({ type: 'sort', sheet: 's1', range, keys: [{ col: 0, direction: 'ascending' }], hasHeader: false, targets: [0, 1, 2], order: [2, 0, 1] } as PlaceChange, why);
    expect([content.cell.row, place.cell.row, outside.cell.row]).toEqual([2, 1, 1]);
  });

  it('stay in a reloaded workbook where it still has such cells', () => {
    const places = new HeldPlaces();
    const [there, outside, missing] = [places.hold('s1', cell(1, 1)), places.hold('s1', cell(50, 1)), places.hold('s3', cell(0, 0))];
    places.fit((sheet) => (sheet === 's1' ? { rows: 10, cols: 5 } : undefined), () => 'reloaded');
    expect([there.gone, outside.gone, missing.gone]).toEqual(['', 'reloaded', 'reloaded']);
  });
});

describe('what is typed in a dialog', () => {
  const names = (id: string) => ({ s1: 'Data', s2: 'Other, two' })[id];
  const moving = (change: PlaceChange, shown = 'Data', locale: typeof TR_TR | null = null) => movedText(change, shown, names, locale)!;

  it('has its references where their cells are now, with or without "="', () => {
    const move = moving(rows(0, 1));
    expect(move('A1:B4', 'cells')).toBe('A2:B5');
    expect(move('$A$1', 'cells')).toBe('$A$2');
    expect(move("B2, 'Other, two'!B2 ,Data!C3", 'cells')).toBe("B3, 'Other, two'!B2 ,Data!C4");
    expect(move('=SUM(A1:A3)*2', 'formula')).toBe('=SUM(A2:A4)*2');
    expect(move('SUM(A1:A3)', 'formula')).toBe('SUM(A2:A4)');
    expect(move('Sales', 'cells')).toBe('Sales');
    expect(move('A1:', 'cells')).toBe('A2:');
    expect(move('A1:B', 'cells')).toBe('A2:B');
    expect(move('A1#', 'cells')).toBe('A2#');
    expect(move("B2, 'Other, tw", 'cells')).toBe("B3, 'Other, tw");
    expect(move('', 'cells')).toBe('');
    expect(move('=B2&"see B3', 'formula')).toBe('=B3&"see B3');
    expect(move("B2+'Oth", 'formula')).toBe("B3+'Oth");
  });

  it('is left alone when it is text, or on another sheet', () => {
    const move = moving(rows(0, 1));
    for (const value of ['10:30', '12', '-3', '2026-01-05', '15%', 'Q4', 'Jan2', 'A2 is ok', 'B1']) expect(move(value, 'text')).toBe(value);
    expect(move('=B1', 'text')).toBe('=B2');
    expect(move(' =B1', 'text')).toBe(' =B2');
    for (const value of ['A2 is ok', 'see B2', '(B2)', "'B2", "A 'B2"]) expect(move(value, 'cells')).toBe(value);
    expect(moving(rows(0, 1), 'Other, two')('A1', 'cells')).toBe('A1');
    expect(moving(rows(0, 1), 'Other, two')('A1', 'formula', { sheet: 'Data' })).toBe('A2');
  });

  it('says #REF! where cells are deleted, unless it is for cells of which some are left', () => {
    const move = moving(rows(1, 1, 'delete'));
    expect(move('A2', 'cells')).toBe('#REF!');
    expect(move('=B2>1', 'formula')).toBe('=#REF!>1');
    expect(move('=B2>1', 'formula', { at: parseA1Range('A2:A5') })).toBe('=B2>1');
  });

  it('follows the names of sheets', () => {
    const move = moving({ type: 'renameSheet', sheet: 's1', from: 'Data', name: 'New data' });
    expect(move('Data!A1, B2', 'cells')).toBe("'New data'!A1, B2");
    expect(move('Data', 'sheet')).toBe('New data');
    expect(move('=Data!A1', 'formula')).toBe("='New data'!A1");
  });

  it('stays in the syntax it was typed in', () => {
    const move = moving(rows(0, 1), 'Data', TR_TR);
    expect(move('=TOPLA(A1;1,5)', 'formula')).toBe('=TOPLA(A2;1,5)');
    expect(move('=topla( C1 ; 1,5)', 'formula')).toContain('C2');
    expect(move('=topla( Other!C1 ; 1,5)', 'formula')).toBe('=topla( Other!C1 ; 1,5)');
  });
});
