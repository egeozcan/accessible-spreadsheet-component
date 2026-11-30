// @vitest-environment node
/**
 * applyOperations must cost the workbook once plus each operation, never the
 * workbook per operation (a copy of a sheet per op would make a server's
 * compaction quadratic). Measured by counting rather than timing, so a loaded
 * machine cannot turn it red:
 *
 * - the input sheet's cells are a Proxy that counts whole-record enumerations
 *   (`ownKeys`: `for…in`, spread, `Object.keys`/`entries`) and cell reads;
 * - `CellGrid` (a sheet's cells while they change) counts the grids made and
 *   the records written out of them.
 *
 * A copy of a sheet per operation is an enumeration of its record, or a grid
 * made or written out, per operation. The bench (`npm run bench`) reports the
 * absolute times.
 */
import { describe, expect, it, vi } from 'vitest';
import type { Workbook, WorkbookCell } from '../../engine/workbook.js';
import type { Transaction } from '../operations.js';
import { applyOperations } from '../apply.js';
import { ROWS, COLS, bigWorkbook, opLog } from './workload.js';

const grids = vi.hoisted(() => ({ made: 0, written: 0 }));

vi.mock('../cell-grid.js', async (importOriginal) => {
  const original = await importOriginal<typeof import('../cell-grid.js')>();
  class CountedGrid extends original.CellGrid {
    constructor(cells: Record<string, WorkbookCell>) {
      super(cells);
      grids.made++;
    }
    override toRecord(): Record<string, WorkbookCell> {
      grids.written++;
      return super.toRecord();
    }
  }
  return { ...original, CellGrid: CountedGrid };
});

const CELLS = ROWS * COLS;

interface Measured {
  /** Enumerations of the data sheet's whole input record */
  enumerated: number;
  /** Cells read from it */
  read: number;
  /** CellGrids made, on any sheet */
  made: number;
  /** CellGrid records written out */
  written: number;
  input: Workbook;
  result: Workbook;
}

/** applyOperations on the big workbook, its data sheet's cells behind a counting Proxy. */
function measure(log: Transaction[]): Measured {
  const input = bigWorkbook();
  let enumerated = 0;
  let read = 0;
  const data = input.sheets[0];
  data.cells = new Proxy(data.cells, {
    ownKeys(target) {
      enumerated++;
      return Reflect.ownKeys(target);
    },
    get(target, key, receiver) {
      if (typeof key === 'string') read++;
      return Reflect.get(target, key, receiver);
    },
  });
  grids.made = 0;
  grids.written = 0;
  const result = applyOperations(input, log);
  return { enumerated, read, made: grids.made, written: grids.written, input, result };
}

const cellWrites = (log: Transaction[]) =>
  log.reduce((n, t) => n + t.ops.reduce((m, op) => m + (op.type === 'setCells' ? op.cells.length : 0), 0), 0);

describe('applyOperations scaling', () => {
  it('reads the data sheet once and makes one grid per touched sheet, however many operations', () => {
    for (const count of [1, 500, 1000]) {
      const log = opLog(count);
      const m = measure(log);
      // Enumerated once: to build its rows (a structure change) or to write the result
      expect(m.enumerated, `${count} operations: enumerations of the data sheet`).toBe(1);
      // Data, and Lookup whose formulas refer to it: each made into a grid once and written once
      expect(m.made, `${count} operations: grids made`).toBeGreaterThanOrEqual(1);
      expect(m.made, `${count} operations: grids made`).toBeLessThanOrEqual(2);
      expect(m.written, `${count} operations: grids written`).toBe(m.made);
      // Work linear in operations: each cell read about once, plus a few reads per write
      expect(m.read, `${count} operations: cells read`).toBeLessThanOrEqual(CELLS + 4 * cellWrites(log) + 100);
      expect(m.result.sheets[0].cells).not.toBe(m.input.sheets[0].cells);
    }
  }, 60_000);

  it('does not copy a sheet per operation that touches it', () => {
    const cells = opLog(1000).filter((t) => t.ops[0].type === 'setCells');
    expect(cells.length).toBeGreaterThan(900);
    const one = measure(cells.slice(0, 1));
    const all = measure(cells);
    // Hundreds of edits cost what one does: one grid, the sheet read once when it is written out
    expect(one).toMatchObject({ enumerated: 1, made: 1, written: 1 });
    expect(all).toMatchObject({ enumerated: 1, made: 1, written: 1 });
    expect(all.read - one.read).toBeLessThanOrEqual(4 * cellWrites(cells));
  }, 60_000);
});
