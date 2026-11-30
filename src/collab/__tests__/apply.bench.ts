/**
 * `npm run bench`: applyOperations on 200 000 stored cells (a tenth of them
 * formulas), as a server compacting its log every 500 operations does it.
 * The target is well under 250 ms for 500 operations.
 */
import { test } from 'vitest';
import { applyOperations } from '../apply.js';
import { bigWorkbook, opLog } from './workload.js';

const workbook = bigWorkbook();
const log500 = opLog(500);
const log1000 = opLog(1000);
const cellsOnly = log500.filter((t) => t.ops[0].type === 'setCells');
const structureOnly = log500.filter((t) => t.ops[0].type === 'structure');

test('applyOperations, 200k cells', async ({ bench }) => {
  await bench.compare(
    bench('500 operations (cell edits, a few structure changes and sorts)', () => {
      applyOperations(workbook, log500);
    }),
    bench('1000 operations', () => {
      applyOperations(workbook, log1000);
    }),
    bench(`${cellsOnly.length} cell edits`, () => {
      applyOperations(workbook, cellsOnly);
    }),
    bench(`${structureOnly.length} row insertions and deletions`, () => {
      applyOperations(workbook, structureOnly);
    })
  );
}, 300_000);
