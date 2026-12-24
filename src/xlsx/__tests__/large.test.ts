/** Time grows with the size of a file, not faster. */
import { describe, expect, it } from 'vitest';
import type { WorkbookCell } from '../../types.js';
import { readXlsx, writeXlsx } from '../../xlsx.js';

/** `rows` rows of 20 cells: numbers, texts, formulas and formats. */
function book(rows: number) {
  const cells: Record<string, WorkbookCell> = {};
  for (let r = 0; r < rows; r++) {
    for (let c = 0; c < 20; c++) {
      const rawValue = c === 0 ? `Text ${r}` : c === 5 ? `=B${r + 1}*2` : String(r * c + 0.5);
      cells[`${r}:${c}`] = c === 1 ? { rawValue, format: { numberFormat: { type: 'number', decimals: 1 } } } : { rawValue };
    }
  }
  return { format: 'y11n-workbook' as const, version: 1 as const, sheets: [{ id: 'a', name: 'Big', rows: rows + 1, cols: 20, cells }] };
}

describe('large sheets', () => {
  it('of 200,000 cells are written and read in seconds, with turns for others in between', async () => {
    let turns = 0;
    const workbook = book(10_000);
    const started = Date.now();
    const { bytes } = await writeXlsx(workbook);
    const written = Date.now();
    const seen: number[] = [];
    const { workbook: read } = await readXlsx(bytes, {
      onProgress(done) {
        seen.push(done);
        turns++;
      },
    });
    const done = Date.now();
    expect(Object.keys(read.sheets[0].cells)).toHaveLength(200_000);
    expect(read.sheets[0].cells['9999:5']).toEqual({ rawValue: '=B10000*2' });
    expect(turns).toBeGreaterThan(5);
    expect(seen).toEqual([...seen].sort((a, b) => a - b));
    expect(seen[seen.length - 1]).toBe(1);
    expect(written - started).toBeLessThan(20_000);
    expect(done - written).toBeLessThan(15_000);
  }, 60_000);

  it('can be stopped', async () => {
    const { bytes } = await writeXlsx(book(500));
    const signal = { aborted: false, reason: new Error('Enough') };
    await expect(readXlsx(bytes, { signal, onProgress: () => (signal.aborted = true) })).rejects.toBe(signal.reason);
    await expect(writeXlsx(book(500), { signal })).rejects.toBe(signal.reason);
  });

  it('can be stopped while it computes, right after', async () => {
    const signal = { aborted: false, reason: new Error('Enough') };
    const seen: number[] = [];
    const workbook = book(1);
    workbook.sheets[0].cells['0:0'] = { rawValue: '=STOP()' };
    const functions = { STOP: () => ((signal.aborted = true), 1) };
    await expect(writeXlsx(workbook, { signal, functions, onProgress: (done) => seen.push(done) })).rejects.toBe(signal.reason);
    expect(Math.max(0, ...seen)).toBeLessThan(0.3);
  });
});
