/** Time grows with the size of a file, not faster. */
import { describe, expect, it } from 'vitest';
import type { WorkbookCell } from '../../types.js';
import { readXlsx, writeXlsx } from '../../xlsx.js';
import { DEFAULT_BUDGET } from '../budget.js';
import { SCALE } from './hostile-files.js';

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

/** Workbooks that people have, and that are much to compute: as many formulas as would take seconds, not minutes. `XLSX_SCALE=1` runs them at full size, else a quarter of the rows. */
const ROWS = SCALE < 1 ? 0.25 : 1;
const HEAVY: Record<string, [rows: number, cell: (row: number, all: number) => string[]]> = {
  'running totals': [20_000, (r) => [String(r), `=SUM(A$1:A${r})`]],
  'long running totals': [100_000, (r) => [String(r / 3), `=SUM(A$1:A${r})`]],
  'how often each number is there': [20_000, (r, all) => [String(r % 5000), `=COUNTIF(A$1:A$${all},A${r})`]],
  'which texts are there again': [20_000, (r) => [`name ${r % 5000}`, `=IF(COUNTIF(A$1:A${r},A${r})>1,"again","")`]],
  'sums by two criteria': [50_000, (r, all) => [`k${r % 3000}`, String(r % 12), String(r), ...(r <= 3000 * ROWS ? [`=SUMIFS(C$1:C$${all},A$1:A$${all},"k${r}",B$1:B$${all},">3")`] : [])]],
  lookups: [20_000, (r, all) => [String(r), `v${r}`, `=VLOOKUP(${(r * 7919) % all},A$1:B$${all},2,FALSE)`, `=INDEX(B:B,MATCH(${(r * 7919) % all},A:A,0))`]],
  'lookups of texts': [10_000, (r, all) => [`item ${r}`, `v${r}`, `=VLOOKUP("item ${(r * 7919) % all}",A$1:B$${all},2,FALSE)`]],
  'lookups of texts in a long list': [100_000, (r, all) => [`item ${(r * 7919) % all}`, `=INDEX(A:A,MATCH("Item ${r - 1}",A:A,0))`]],
  'products of conditions': [10_000, (r, all) => [String(r % 50), String(r), ...(r <= 2000 * ROWS ? [`=SUMPRODUCT((A$1:A$${all}=${r % 50})*(B$1:B$${all}>${r})*B$1:B$${all})`] : [])]],
  ranks: [20_000, (r, all) => [String((r * 7919) % 20_011), `=RANK(A${r},A$1:A$${all})`]],
  'a quarter million of small formulas': [25_000, (r) => [String(r), ...[...'ABCDEFGHI'].map((col, i) => `=${col}${r}*1.1+${i}`)]],
};

describe('workbooks that take long to compute', { timeout: 120_000 }, () => {
  it.each(Object.entries(HEAVY))('are within what writing may cost: %s', async (_, [rows, make]) => {
    const all = rows * ROWS;
    const cells = Object.fromEntries(Array.from({ length: all }, (_, r) => make(r + 1, all).map((rawValue, c) => [`${r}:${c}`, { rawValue }])).flat());
    // What some of them take grows with the square of their rows
    const limits = { memory: DEFAULT_BUDGET.memory * ROWS, work: DEFAULT_BUDGET.work * ROWS ** 2 };
    const { report } = await writeXlsx({ format: 'y11n-workbook', version: 1, sheets: [{ id: 'a', name: 'Big', rows: all, cols: 12, cells }] }, { limits });
    expect(report).toEqual([]);
  });
});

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
