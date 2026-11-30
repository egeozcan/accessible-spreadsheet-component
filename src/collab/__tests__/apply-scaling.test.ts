// @vitest-environment node
/**
 * applyOperations must cost the workbook once plus each operation, never the
 * workbook per operation (a deep clone per op would make a server's
 * compaction quadratic). Twice the operations on the same 200 000 cells must
 * take well under twice as long plus the fixed cost; the bench
 * (`npm run bench`) reports the absolute times.
 */
import { describe, expect, it } from 'vitest';
import { applyOperations } from '../apply.js';
import { bigWorkbook, opLog } from './workload.js';

/** The fastest of a few runs: the least disturbed by whatever else the machine does. */
function fastest(run: () => void, times = 3): number {
  let best = Infinity;
  for (let i = 0; i < times; i++) {
    const start = performance.now();
    run();
    best = Math.min(best, performance.now() - start);
  }
  return best;
}

describe('applyOperations scaling', () => {
  it('takes less than 2.6 times as long for 1000 operations as for 500', () => {
    const workbook = bigWorkbook();
    const short = opLog(500);
    const long = opLog(1000);
    applyOperations(workbook, short); // warm up
    const t500 = fastest(() => applyOperations(workbook, short));
    const t1000 = fastest(() => applyOperations(workbook, long));
    expect(t1000 / t500).toBeLessThan(2.6);
  }, 60_000);

  it('does not copy a sheet per operation that touches it', () => {
    const workbook = bigWorkbook();
    const cells = opLog(1000).filter((t) => t.ops[0].type === 'setCells');
    const one = fastest(() => applyOperations(workbook, cells.slice(0, 1)));
    const all = fastest(() => applyOperations(workbook, cells));
    // Hundreds of edits cost about what one does: the copy, once
    expect(all / one).toBeLessThan(2.6);
  }, 60_000);
});
