import { describe, expect, it } from 'vitest';
import { type CellData, type SelectionRange, parseKey, refToCoord } from '../../types.js';
import { AxisLayout } from '../axis-layout.js';
import { type FillSheet, fillDownTarget, fillTargetFor, planAutoFill, planAutoSum, planFill, seedLines } from '../fill.js';
import type { CellUpdate } from '../state-types.js';

const range = (text: string): SelectionRange => {
  const [a, b = a] = text.split(':');
  return { start: refToCoord(a), end: refToCoord(b) };
};

function sheet(cells: Record<string, string>, hidden: number[] = []): FillSheet & { isNumber(r: number, c: number): boolean } {
  const at = new Map(
    Object.entries(cells).map(([ref, rawValue]) => {
      const { row, col } = refToCoord(ref);
      return [`${row}:${col}`, { rawValue, displayValue: rawValue, type: 'text' } as CellData];
    })
  );
  const number = (raw?: string) => (raw && !raw.startsWith('=') && !Number.isNaN(Number(raw)) ? Number(raw) : null);
  return {
    rows: new AxisLayout({ count: 20, size: 28, hidden: [new Set(hidden)] }),
    cols: 5,
    locale: null,
    isFilled: (r, c) => at.has(`${r}:${c}`),
    source: (key) => at.get(key),
    literalNumber: (cell) => number(cell?.rawValue),
    isNumber: (r, c) => number(at.get(`${r}:${c}`)?.rawValue) !== null,
  };
}

const written = (updates: CellUpdate[] | null) =>
  updates?.map(({ id, value }) => {
    const { row, col } = parseKey(id);
    return `${String.fromCharCode(65 + col)}${row + 1} ${value}`;
  });

describe('planFill', () => {
  it('copies the first line into the others, shifting references', () => {
    expect(written(planFill(sheet({ A1: '=B1', B1: 'x' }), range('A1:B3'), 'down'))).toEqual(['A2 =B2', 'B2 x', 'A3 =B3', 'B3 x']);
    expect(written(planFill(sheet({ A1: '=A$2' }), range('A1:C1'), 'right'))).toEqual(['B1 =B$2', 'C1 =C$2']);
  });

  it('copies from the line before when only one is selected, past hidden rows', () => {
    expect(written(planFill(sheet({ A1: 'x', A2: 'hidden' }, [1]), range('A3'), 'down'))).toEqual(['A3 x']);
    expect(planFill(sheet({ A1: 'x' }), range('A1'), 'down')).toBeNull();
    expect(planFill(sheet({ A1: 'x' }), range('A1'), 'right')).toBeNull();
  });

  it('leaves hidden rows out', () => {
    expect(written(planFill(sheet({ A1: '=B1' }, [1]), range('A1:A3'), 'down'))).toEqual(['A3 =B3']);
  });
});

describe('seedLines', () => {
  it('counts the leading lines with data', () => {
    expect(seedLines(sheet({ A1: '1', B2: '2', A4: '4' }), range('A1:B5'), 'down')).toEqual({ seeds: 2, of: 5, last: 1 });
    expect(seedLines(sheet({ A1: '1' }), range('A1:C1'), 'right')).toEqual({ seeds: 1, of: 3, last: 0 });
    expect(seedLines(sheet({}), range('A1:A2'), 'down')).toMatchObject({ seeds: 0, of: 2 });
    expect(seedLines(sheet({ A1: '1', A3: '3' }, [1]), range('A1:A3'), 'down')).toEqual({ seeds: 2, of: 2, last: 2 });
  });
});

describe('fillTargetFor', () => {
  it('extends the source along the axis the pointer went further on', () => {
    const source = range('B2:C3');
    expect(fillTargetFor(source, 2, 2)).toBeNull();
    expect(fillTargetFor(source, 5, 3)).toEqual(range('B2:C6'));
    expect(fillTargetFor(source, 0, 1)).toEqual(range('B1:C3'));
    expect(fillTargetFor(source, 3, 4)).toEqual(range('B2:E3'));
    expect(fillTargetFor(source, 1, 0)).toEqual(range('A2:C3'));
  });
});

describe('fillDownTarget', () => {
  it('goes as far as the data beside it, and stops above filled cells', () => {
    const beside = { A1: '1', A2: '2', A3: '3', A4: '4' };
    expect(fillDownTarget(sheet(beside), range('B1'))).toEqual(range('B1:B4'));
    expect(fillDownTarget(sheet({ ...beside, B4: 'x' }), range('B1'))).toEqual(range('B1:B3'));
    expect(fillDownTarget(sheet({ B1: '1', B2: '2' }), range('A1'))).toEqual(range('A1:A2'));
    expect(fillDownTarget(sheet({ A1: '1' }), range('B1'))).toBeNull();
  });
});

describe('planAutoFill', () => {
  it('continues a series, backwards too', () => {
    expect(written(planAutoFill(sheet({ A2: '3', A3: '4' }), range('A2:A3'), range('A2:A5')))).toEqual(['A4 5', 'A5 6']);
    expect(written(planAutoFill(sheet({ A2: '3', A3: '4' }), range('A2:A3'), range('A1:A3')))).toEqual(['A1 2']);
  });

  it('repeats anything else, shifting formulas by how far they move', () => {
    expect(written(planAutoFill(sheet({ A1: '=B1', A2: 'x' }), range('A1:A2'), range('A1:A4')))).toEqual(['A3 =B3', 'A4 x']);
    expect(written(planAutoFill(sheet({ A1: '=B1' }, [1]), range('A1'), range('A1:A3')))).toEqual(['A3 =B3']);
  });
});

describe('planAutoSum', () => {
  const sum = (cells: Record<string, string>, over: string, hidden?: number[]) => {
    const on = sheet(cells, hidden);
    const plan = planAutoSum(on, range(over), on.isNumber);
    return 'updates' in plan ? written(plan.updates) : plan;
  };

  it('sums what is above a cell, or to its left', () => {
    expect(sum({ A1: '1', A2: '2' }, 'A3')).toEqual({ edit: '=SUM(A1:A2)' });
    expect(sum({ A1: '1', B1: '2' }, 'C1')).toEqual({ edit: '=SUM(A1:B1)' });
    expect(sum({}, 'C3')).toEqual({ edit: '=SUM()' });
  });

  it('sums each column of a range in its empty last row, or below it', () => {
    expect(sum({ A1: '1', B2: '2' }, 'A1:B3')).toEqual(['A3 =SUM(A1:A2)', 'B3 =SUM(B1:B2)']);
    expect(sum({ A1: '1', A2: '2' }, 'A1:A2')).toEqual(['A3 =SUM(A1:A2)']);
    expect(sum({ A20: '2' }, 'A19:A20')).toEqual({ problem: 'noRoomBelow' });
  });

  it('sums one row to its right', () => {
    expect(sum({ A1: '1', B1: '2' }, 'A1:C1')).toEqual(['C1 =SUM(A1:B1)']);
    expect(sum({ A1: '1', B1: '2' }, 'A1:B1')).toEqual(['C1 =SUM(A1:B1)']);
    expect(sum({ E1: '2' }, 'D1:E1')).toEqual({ problem: 'noRoomRight' });
  });
});
