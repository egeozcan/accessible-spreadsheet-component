import { describe, expect, it } from 'vitest';
import type { SortOperation, StructureOperation } from '../../collab/operations.js';
import { TR_TR } from '../../locale/locale.js';
import { type OpenText, moveOpenText } from '../open-text.js';

const names = { sheetName: (id: string) => (id === 'm' ? 'Main' : 'Other') };
const rows = (kind: 'insert' | 'delete', index: number, sheet = 'm'): StructureOperation => ({ type: 'structure', sheet, axis: 'row', kind, index, count: 1 });
const open = (text: string, marks: number[] = []): OpenText => ({ sheet: 'm', key: '5:1', text, marks });
const move = (o: OpenText, over: StructureOperation | SortOperation) => {
  const moved = moveOpenText(o, over, names, null);
  return moved && [moved.key, moved.text, moved.marks];
};

describe('text being typed when rows and columns move', () => {
  it('goes with its cell, and its references with theirs', () => {
    expect(move(open('half'), rows('insert', 2))).toEqual(['6:1', 'half', []]);
    expect(move(open('=B9+B2'), rows('insert', 2))).toEqual(['6:1', '=B10+B2', []]);
    expect(move(open('=B2'), rows('insert', 8))).toEqual(['5:1', '=B2', []]);
  });

  it('on another sheet stays, with references to the one that changes', () => {
    expect(move(open('=B9+Other!B9'), rows('insert', 2, 'o'))).toEqual(['5:1', '=B9+Other!B10', []]);
  });

  it('ends with its row', () => {
    expect(move(open('half'), rows('delete', 5))).toBeNull();
  });

  it('follows its row in a sort', () => {
    const sort: SortOperation = { type: 'sort', sheet: 'm', range: { start: { row: 4, col: 0 }, end: { row: 5, col: 2 } }, keys: [{ col: 0, direction: 'ascending' }], hasHeader: false, targets: [4, 5], order: [5, 4] };
    expect(move(open('half'), sort)).toEqual(['4:1', 'half', []]);
  });

  it('keeps the places in it where they are in what is typed', () => {
    // =B9+B9 with the second one being picked, and the caret at its end
    expect(move(open('=B9+B9', [4, 6, 6]), rows('insert', 2))).toEqual(['6:1', '=B10+B10', [5, 8, 8]]);
  });

  it('stays as typed where it is no formula yet, and in the language of the reader', () => {
    expect(move(open('=SUM(B9;'), rows('insert', 8))![1]).toMatch(/^=SUM\(B(9|10);$/);
    expect(moveOpenText(open('=TOPLA(B9;1,5)'), rows('insert', 2), names, TR_TR)!.text).toBe('=TOPLA(B10;1,5)');
  });
});
