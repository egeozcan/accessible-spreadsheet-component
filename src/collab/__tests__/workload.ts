/**
 * Workloads for the applyOperations bench and scaling test: a workbook of
 * 200 000 stored cells (a tenth of them formulas) and a log of operations as
 * co-editors produce them: mostly cell edits, now and then a row inserted or
 * deleted, a sort, a width, a name.
 */
import type { Workbook, WorkbookCell } from '../../engine/workbook.js';
import type { Operation, Transaction } from '../operations.js';

export const ROWS = 10_000;
export const COLS = 20;

export function bigWorkbook(): Workbook {
  const cells: Record<string, WorkbookCell> = {};
  for (let r = 0; r < ROWS; r++) {
    for (let c = 0; c < COLS; c++) {
      cells[`${r}:${c}`] = c === COLS - 1 ? { rawValue: `=SUM(A${r + 1}:S${r + 1})` } : { rawValue: String(r * COLS + c) };
    }
  }
  const lookup: Record<string, WorkbookCell> = {};
  for (let r = 0; r < 100; r++) lookup[`${r}:0`] = { rawValue: `=Data!B${r * 50 + 1}*2` };
  return {
    format: 'y11n-workbook',
    version: 1,
    sheets: [
      { id: 'data', name: 'Data', rows: ROWS + 2_000, cols: COLS, cells, frozenRows: 1, colWidths: { '0': 120 } },
      { id: 'lookup', name: 'Lookup', rows: 200, cols: 4, cells: lookup },
    ],
    names: [{ name: 'Totals', refersTo: '=Data!$T$2:$T$10000', sheet: 'data' }],
  };
}

/** `count` transactions of one operation each; structural ones are a few in a hundred. */
export function opLog(count: number, seed = 1): Transaction[] {
  let state = seed;
  const random = (n: number) => {
    state = (state * 1_103_515_245 + 12_345) % 2_147_483_648;
    return state % n;
  };
  const out: Transaction[] = [];
  for (let i = 0; i < count; i++) {
    let op: Operation;
    if (i % 100 === 50) op = { type: 'structure', sheet: 'data', axis: 'row', kind: i % 200 === 50 ? 'insert' : 'delete', index: 1 + random(ROWS - 10), count: 1 };
    else if (i % 100 === 75) {
      const start = 1 + random(ROWS - 30);
      const targets = Array.from({ length: 20 }, (_, k) => start + k);
      op = {
        type: 'sort',
        sheet: 'data',
        range: { start: { row: start, col: 0 }, end: { row: start + 19, col: COLS - 1 } },
        keys: [{ col: 0, direction: 'descending' }],
        hasHeader: false,
        targets,
        order: [...targets].reverse(),
      };
    } else if (i % 100 === 90) op = { type: 'setColumnWidths', sheet: 'data', columns: [{ col: random(COLS), width: 40 + random(100) }] };
    else {
      const cells = Array.from({ length: 5 }, (_, k) => ({
        key: `${random(ROWS)}:${(k * 3 + random(3)) % COLS}`,
        value: random(4) === 0 ? `=A${1 + random(ROWS)}*2` : String(random(1000)),
        ...(random(5) === 0 ? { format: { bold: true } } : {}),
      }));
      op = { type: 'setCells', sheet: 'data', cells };
    }
    out.push({ id: `c${i % 7}:${i}`, ops: [op], sequenced: op.type !== 'setCells' && op.type !== 'setColumnWidths', source: 'remote', applied: true });
  }
  return out;
}
