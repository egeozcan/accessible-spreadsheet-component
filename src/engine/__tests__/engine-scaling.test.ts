// @vitest-environment node
import { describe, expect, it } from 'vitest';
import { EvalTimeoutError, FormulaEngine, HeadlessWorkbook, type Workbook, type WorkbookCell } from '../../engine.js';
import type { GridData } from '../../types.js';

function makeDataSheet(rows: number, cols: number, seed = 1): Record<string, WorkbookCell> {
  const cells: Record<string, WorkbookCell> = {};
  for (let r = 0; r < rows; r++) {
    cells[`${r}:0`] = { rawValue: `K${r}` };
    for (let c = 1; c < cols; c++) {
      cells[`${r}:${c}`] = { rawValue: String((r + 1) * (c + seed)) };
    }
  }
  return cells;
}

function makeWorkbook(rowsPerSheet: number, dataSheets = 2, formulasPerSheet = 100): Workbook {
  const sheets: Workbook['sheets'] = [];
  for (let s = 0; s < dataSheets; s++) {
    sheets.push({
      id: `d${s}`,
      name: `Data${s}`,
      rows: rowsPerSheet,
      cols: 5,
      local: true,
      cells: {},
    });
  }
  const summaryCells: Record<string, WorkbookCell> = {};
  let row = 0;
  for (let s = 0; s < dataSheets; s++) {
    for (let f = 0; f < formulasPerSheet; f++) {
      const target = (f * 7) % rowsPerSheet;
      summaryCells[`${row}:0`] = { rawValue: `=SUM(Data${s}!B${target + 1}:E${Math.min(rowsPerSheet, target + 20)})` };
      summaryCells[`${row}:1`] = { rawValue: `=SUM(Data${s}!B:B)` };
      row++;
    }
  }
  sheets.push({
    id: 'summary',
    name: 'Summary',
    rows: Math.max(100, row + 10),
    cols: 10,
    cells: summaryCells,
  });
  return { format: 'y11n-workbook', version: 1, sheets };
}

describe('FormulaEngine deadline', () => {
  it('aborts with EvalTimeoutError when the deadline has already passed', () => {
    const engine = new FormulaEngine({ deadline: Date.now() - 1 });
    expect(() => engine.evaluate('=1+1')).toThrow(EvalTimeoutError);
  });

  it('cannot be swallowed by IFERROR or IFNA', () => {
    const engine = new FormulaEngine({ deadline: Date.now() - 1 });
    expect(() => engine.evaluate('=IFERROR(1+1, 0)')).toThrow(EvalTimeoutError);
    expect(() => engine.evaluate('=IFNA(1+1, 0)')).toThrow(EvalTimeoutError);
  });

  it('allows clearing or extending a deadline with setDeadline()', () => {
    const engine = new FormulaEngine({ deadline: Date.now() - 1 });
    expect(() => engine.evaluate('=2+2')).toThrow(EvalTimeoutError);
    engine.setDeadline(null);
    expect(engine.evaluate('=2+2').displayValue).toBe('4');
    engine.setDeadline(Date.now() + 60_000);
    expect(engine.evaluate('=3+3').displayValue).toBe('6');
  });

  it('threads deadline through HeadlessWorkbook.load()', () => {
    const wb: Workbook = {
      format: 'y11n-workbook',
      version: 1,
      sheets: [{ id: 's1', name: 'Sheet1', rows: 10, cols: 10, cells: { '0:0': { rawValue: '=1+1' } } }],
    };
    expect(() => HeadlessWorkbook.load(wb, { deadline: Date.now() - 1 })).toThrow(EvalTimeoutError);
    const ok = HeadlessWorkbook.load(wb, { deadline: Date.now() + 60_000 });
    expect(ok.cell('s1', 'A1')?.value).toBe(2);
  });
});

describe('FormulaEngine incremental refresh & spatial range index', () => {
  it('setSheetCells refreshes only formulas affected by that sheet', () => {
    let callsA = 0;
    let callsB = 0;
    const wb: Workbook = {
      format: 'y11n-workbook',
      version: 1,
      sheets: [
        { id: 'da', name: 'DataA', rows: 10, cols: 2, local: true, cells: {} },
        { id: 'db', name: 'DataB', rows: 10, cols: 2, local: true, cells: {} },
        {
          id: 'calc',
          name: 'Calc',
          rows: 10,
          cols: 4,
          cells: {
            '0:0': { rawValue: '=COUNTA_FN(SUM(DataA!A1:A5))' },
            '1:0': { rawValue: '=COUNTB_FN(SUM(DataB!A1:A5))' },
          },
        },
      ],
    };
    const book = HeadlessWorkbook.load(wb, {
      functions: {
        COUNTA_FN: (_ctx, v) => {
          callsA++;
          return Number(v);
        },
        COUNTB_FN: (_ctx, v) => {
          callsB++;
          return Number(v);
        },
      },
      sheetCells: {
        da: { '0:0': { rawValue: '10' }, '1:0': { rawValue: '20' } },
        db: { '0:0': { rawValue: '5' }, '1:0': { rawValue: '7' } },
      },
    });
    expect(book.cell('calc', 'A1')?.value).toBe(30);
    expect(book.cell('calc', 'A2')?.value).toBe(12);
    expect(callsA).toBe(1);
    expect(callsB).toBe(1);

    // Refreshing DataA must recompute A1 (depends on DataA) and leave A2 (depends only on DataB) untouched
    book.setSheetCells('da', { '0:0': { rawValue: '100' }, '1:0': { rawValue: '200' } });
    expect(book.cell('calc', 'A1')?.value).toBe(300);
    expect(book.cell('calc', 'A2')?.value).toBe(12);
    expect(callsA).toBe(2);
    expect(callsB).toBe(1);
  });

  it('tracks bounded, tall, wide-row and wide-block range dependencies accurately', () => {
    const engine = new FormulaEngine();
    const data: GridData = new Map();
    // Bounded narrow-col (> 64 cells, <= 1024 rows)
    data.set('0:0', { rawValue: '1', displayValue: '1', type: 'number' });
    data.set('100:0', { rawValue: '2', displayValue: '2', type: 'number' });
    // Wide narrow-row (> 16 cols, <= 16 rows)
    data.set('5:25', { rawValue: '10', displayValue: '10', type: 'number' });
    // Wide & tall (> 16 cols, > 16 rows)
    data.set('30:25', { rawValue: '50', displayValue: '50', type: 'number' });
    // Tall narrow-col (> 1024 rows)
    data.set('1200:2', { rawValue: '7', displayValue: '7', type: 'number' });

    data.set('0:30', { rawValue: '=SUM(A1:A150)', displayValue: '', type: 'text' });
    data.set('1:30', { rawValue: '=SUM(A6:Z6)', displayValue: '', type: 'text' });
    data.set('2:30', { rawValue: '=SUM(A1:Z40)', displayValue: '', type: 'text' });
    data.set('3:30', { rawValue: '=SUM(C1:C1500)', displayValue: '', type: 'text' });

    engine.setSheetSize(2000, 40);
    engine.setData(data);
    engine.recalculate();
    expect(data.get('0:30')?.displayValue).toBe('3');
    expect(data.get('1:30')?.displayValue).toBe('10');
    expect(data.get('2:30')?.displayValue).toBe('61');
    expect(data.get('3:30')?.displayValue).toBe('7');

    // Edit each region and verify targeted recalculateAffected updates the right dependents
    data.set('100:0', { rawValue: '20', displayValue: '20', type: 'number' });
    engine.recalculateAffected(['100:0']);
    expect(data.get('0:30')?.displayValue).toBe('21');

    data.set('5:25', { rawValue: '15', displayValue: '15', type: 'number' });
    engine.recalculateAffected(['5:25']);
    expect(data.get('1:30')?.displayValue).toBe('15');
    expect(data.get('2:30')?.displayValue).toBe('66');

    data.set('1200:2', { rawValue: '17', displayValue: '17', type: 'number' });
    engine.recalculateAffected(['1200:2']);
    expect(data.get('3:30')?.displayValue).toBe('17');
  });

  // Setup and six timed loads take about 9 s on hosted runners. Allow for that
  // work separately from the scaling ratio asserted below.
  it('scales linearly from 10k to 20k rows (ratio < 2.6x)', () => {
    const prepare = (rows: number) => ({
      wb: makeWorkbook(rows, 2, 120),
      sheetCells: {
        d0: makeDataSheet(rows, 5, 1),
        d1: makeDataSheet(rows, 5, 2),
      },
      refreshed: makeDataSheet(rows, 5, 3),
    });

    const run = (fixture: ReturnType<typeof prepare>): number => {
      const t0 = performance.now();
      const book = HeadlessWorkbook.load(fixture.wb, { sheetCells: fixture.sheetCells });
      const first = book.cell('summary', 'B1')?.value;
      expect(typeof first).toBe('number');
      book.setSheetCells('d0', fixture.refreshed);
      const second = book.cell('summary', 'B1')?.value;
      expect(second).not.toBe(first);
      return performance.now() - t0;
    };

    // Warm up JIT
    run(prepare(1_000));

    const f10k = prepare(10_000);
    const f20k = prepare(20_000);

    // Interleave pairs so parallel worker load affects both sizes evenly
    const ratios: number[] = [];
    for (let i = 0; i < 3; i++) {
      const t10k = run(f10k);
      const t20k = run(f20k);
      ratios.push(t20k / Math.max(t10k, 1));
    }
    ratios.sort((a, b) => a - b);
    expect(ratios[1]).toBeLessThan(2.6);
  }, 30_000);
});
