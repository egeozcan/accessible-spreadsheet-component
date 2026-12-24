import { describe, expect, it } from 'vitest';
import type { CellCoord } from '../../types.js';
import { type Intent, inTurn, stepsAfter } from '../proposals.js';
import type { CommandBatch } from '../state-types.js';

const at: CellCoord = { row: 0, col: 0 };
const place = { anchor: at, head: at, active: null };
const batch = (n: number, ...cells: Array<[key: string, before: string, after: string]>): CommandBatch => ({
  n,
  sheetId: 1,
  deltas: cells.map(([id, before, after]) => ({ id, before, after })),
  selectionBefore: place,
  selectionAfter: place,
  operation: 'edit',
});
const numbers = ({ undo, redo }: { undo: CommandBatch[]; redo: CommandBatch[] }) => [undo.map((b) => b.n), redo.map((b) => b.n)];
const insertion = (n: number): Intent => ({ kind: 'structure', sheet: 1, change: { axis: 'row', kind: 'insert', index: 1, count: 1 }, n });

describe('the history while changes wait for the server', () => {
  it('has a change where it was asked for, once it is made', () => {
    const [first, made, second, third] = [batch(1), batch(2), batch(3, ['1:0', '', 'a'], ['2:0', '', 'b']), batch(4)];
    const history = { undo: [first, second, made], redo: [third] };
    expect(numbers(inTurn(history, made, (b) => b))).toEqual([[1, 2, 3], [4]]);
    // What it deleted can only be undone after it
    expect(numbers(inTurn(history, made, (b) => (b === second ? null : b)))).toEqual([[1, 3, 2], []]);
    expect(numbers(inTurn(history, made, (b) => (b === second ? { ...b, deltas: b.deltas.slice(1) } : b)))).toEqual([[1, 3, 2], []]);
  });

  it('counts what can still be redone after what waits', () => {
    const steps = (redo: number[], ...waiting: Intent[]) => stepsAfter([batch(1)], redo.map((n) => batch(n)), waiting);
    expect(steps([2], insertion(3))).toEqual({ undo: 2, redo: 0 });
    expect(steps([4], insertion(3))).toEqual({ undo: 2, redo: 1 });
    expect(steps([], insertion(3), { kind: 'step', step: 'undo', n: 4 })).toEqual({ undo: 1, redo: 1 });
    expect(steps([], { kind: 'step', step: 'undo', n: 2 }, insertion(3))).toEqual({ undo: 1, redo: 0 });
  });
});
