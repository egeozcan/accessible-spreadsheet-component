// @vitest-environment jsdom
/**
 * Everything undone is the workbook at the start, whatever was done while
 * rows, columns and sorts waited for a slow server or were refused by it: a
 * property test of one user's changes of all kinds, and the cases it was
 * written for.
 */
import fc from 'fast-check';
import { afterEach, describe, expect, it, vi } from 'vitest';
import type { Workbook } from '../../engine/workbook.js';
import type { Y11nSpreadsheet } from '../../y11n-spreadsheet.js';
import { type World, converged, shared, world } from './harness.js';

declare const process: { env: Record<string, string | undefined> };

vi.setConfig({ testTimeout: 600_000 });

const INITIAL: Workbook = {
  format: 'y11n-workbook',
  version: 1,
  sheets: [
    {
      id: 'm',
      name: 'Main',
      rows: 16,
      cols: 8,
      cells: Object.fromEntries(
        Array.from({ length: 10 }, (_, r) => [
          [`${r}:0`, { rawValue: r ? `r${r}` : 'Id' }],
          [`${r}:1`, { rawValue: r ? String((r * 7) % 10) : 'Qty' }],
          [`${r}:2`, { rawValue: r ? `=B${r + 1}*2` : 'Calc' }],
        ]).flat()
      ),
    },
    { id: 'o', name: 'Other', rows: 8, cols: 4, cells: { '0:0': { rawValue: '=Main!B4+1' }, '1:0': { rawValue: 'x' } } },
  ],
};

type Selecting = { _selection: { moveTo(row: number, col: number, extend?: boolean): void } };

async function select(g: Y11nSpreadsheet, row: number, col: number, toRow = row, toCol = col): Promise<void> {
  const { _selection: selection } = g as unknown as Selecting;
  selection.moveTo(row, col);
  selection.moveTo(toRow, toCol, true);
  g.requestUpdate();
  await g.updateComplete;
}

/** What a sheet stores, whatever the order its cells were written in. */
function stored(w: World): Workbook {
  const book = shared(w.clients[0].grid.getWorkbook());
  for (const sheet of book.sheets) sheet.cells = Object.fromEntries(Object.entries(sheet.cells).sort());
  return book;
}

/** Undo (redo) all there is, now and then before the server answered to the last one. */
async function all(w: World, step: 'undo' | 'redo'): Promise<void> {
  const g = w.clients[0].grid;
  for (let i = 0; step === 'undo' ? g.canUndo : g.canRedo; i++) {
    expect(i).toBeLessThan(80);
    g[step]();
    if (i % 3 !== 1) await w.settle();
    await g.updateComplete;
  }
  await w.settle();
}

type Change = (g: Y11nSpreadsheet, at: { row: number; col: number }, n: number, id: string) => unknown;

const author = { name: 'Ana' };
/** What the user does, `n` (0 to 3) choosing how */
const CHANGES: Record<string, Change> = {
  write: (g, start, n, id) => g.fromCSV([`v${id}`, '""', `=B${start.row + 1}+A1`, `=SUM(B${start.row}:B${start.row + 2})`][n], { start }),
  format: (g, start, n) => g.setRangeFormat({ start, end: { row: start.row + n, col: start.col } }, { bold: n % 2 === 0, italic: n > 1 }),
  borders: async (g, { row, col }, n) => {
    await select(g, row, col, row + n, col);
    g.setSelectionBorders((['all', 'none', 'outline', 'bottom'] as const)[n]);
  },
  width: (g, { col }, n) => g.setColumnWidth(col, [60, 120, null, 90][n]!),
  height: (g, { row }, n) => g.setRowHeights({ [row]: [40, 60, null, 30][n], [row + 1]: 44 }),
  hide: (g, { row, col }, n) => (n % 2 ? g.hideRows(row, 1) : g.hideColumns(col, 1)),
  unhide: (g, _at, n) => (n % 2 ? g.unhideRows() : g.unhideColumns()),
  rule: (g, start, n) =>
    g.addConditionalFormat({
      range: { start, end: { row: start.row + n, col: start.col } },
      condition: { type: 'formula', formula: `=$B${start.row + 1}>1` },
      format: { italic: true },
    }),
  comment: (g, at, _n, id) => g.addComment(at, id, { author }),
  merge: (g, { row }, n) => g.mergeCells({ start: { row, col: 4 }, end: { row: row + n, col: 5 } }, 'cells'),
  validation: (g, start, n) => g.addValidation({ ranges: [{ start, end: { row: start.row + n, col: start.col } }], type: 'whole', operator: 'greaterThan', formula1: '=B2' } as never),
  insertRow: async (g, { row }, n) => {
    await select(g, row, 0);
    g.insertRowsAtSelection(n % 2 ? 'above' : 'below');
  },
  deleteRow: async (g, { row }) => {
    if (g.rows < 14) return;
    await select(g, row, 0);
    g.deleteSelectedRows();
  },
  insertCol: async (g, { col }, n) => {
    await select(g, 0, col);
    g.insertColumnsAtSelection(n % 2 ? 'left' : 'right');
  },
  deleteCol: async (g, { col }) => {
    if (g.cols < 6) return;
    await select(g, 0, col);
    g.deleteSelectedColumns();
  },
  sort: async (g, _at, n) => {
    await select(g, 1, 0, 9, 3);
    g.sortSelection(n % 2 ? 'ascending' : 'descending');
  },
  undo: (g) => g.undo(),
  redo: (g) => g.redo(),
};

/** Changes, waiting ones twice, and what the server does meanwhile */
const kinds = [...Object.keys(CHANGES), 'insertRow', 'deleteRow', 'write', 'undo', 'answer', 'answer', 'answer', 'settle', 'refuse', 'stale'];
const step = fc.record({ t: fc.constantFrom(...kinds), row: fc.integer({ min: 1, max: 10 }), col: fc.nat(5), n: fc.nat(3) });

afterEach(() => {
  document.body.innerHTML = '';
});

describe('a change in a row that is being deleted', () => {
  const inRow = { row: 3, col: 4 };
  const over = { start: { row: 2, col: 4 }, end: { row: 4, col: 5 } };
  const condition = { type: 'cellValue', operator: 'greaterThan', value: 1 } as const;
  const cases: Record<string, (g: Y11nSpreadsheet) => unknown> = {
    'a cleared cell': (g) => g.fromCSV('""', { start: { row: 3, col: 0 } }),
    'a comment': (g) => g.addComment(inRow, 'hello', { author }),
    'a merge over it': (g) => g.mergeCells(over),
    'its height': (g) => g.setRowHeights({ 3: 50 }),
    'the height of others too': (g) => g.setRowHeights({ 2: 50, 3: 50, 4: 50 }),
    'a rule on it': (g) => g.addConditionalFormat({ range: { start: inRow, end: inRow }, condition, format: { bold: true } }),
    'a rule over it': (g) => g.addConditionalFormat({ range: over, condition, format: { bold: true } }),
    'the format of others too': (g) => g.setRangeFormat(over, { bold: true }),
    'a formula that reads it': (g) => g.fromCSV('=B4', { start: { row: 7, col: 3 } }),
  };
  for (const [name, change] of Object.entries(cases)) {
    it.each(['nothing', 'an insertion'])(`${name}, with %s waiting too, is undone without a trace`, async (second) => {
      const w = await world(INITIAL, ['Ana']);
      const g = w.clients[0].grid;
      const start = stored(w);
      await select(g, 3, 0);
      g.deleteSelectedRows();
      if (second !== 'nothing') {
        await select(g, 1, 0);
        g.insertRowsAtSelection('above');
      }
      change(g);
      await w.settle();
      expect(g.rows).toBe(second === 'nothing' ? 15 : 16);
      const end = stored(w);
      await all(w, 'undo');
      expect(stored(w)).toEqual(start);
      await all(w, 'redo');
      expect(stored(w)).toEqual(end);
      converged(w, INITIAL);
    });
  }
});

describe('everything undone', () => {
  it('is the workbook at the start, whatever waited, and everything redone what it was', async () => {
    await fc.assert(
      fc.asyncProperty(fc.array(step, { minLength: 3, maxLength: 16 }), async (steps) => {
        document.body.innerHTML = '';
        // Rows, columns and sorts: a write that is refused is known to what was written over it
        let refusals = 0;
        const w = await world(INITIAL, ['Ana'], { authorize: ({ sequenced }) => (sequenced && refusals > 0 && refusals-- ? 'DENIED' : null) });
        const { grid: g, connection } = w.clients[0];
        const start = stored(w);
        for (const [i, { t, row, col, n }] of steps.entries()) {
          if (t === 'settle') await w.settle();
          else if (t === 'answer') void (n % 2 ? w.sequencer.process(1) : connection.deliver(1));
          else if (t === 'refuse') refusals = 1;
          else if (t === 'stale') w.sequencer.rejectNext('STALE_BASE', connection.connectionId);
          else {
            try {
              await CHANGES[t](g, { row, col }, n, String(i));
            } catch (error) {
              // Over a merge, or off the sheet by now
              if (!(error instanceof RangeError || error instanceof TypeError)) throw error;
            }
          }
          await g.updateComplete;
        }
        refusals = 0;
        await w.settle();
        converged(w, INITIAL);
        // The workbook was loaded again, without the history
        if (w.clients[0].resyncs > 0) return;
        const [end, redoable] = [stored(w), g.canRedo];
        await all(w, 'undo');
        expect(stored(w), 'all undone').toEqual(start);
        if (!redoable) {
          await all(w, 'redo');
          expect(stored(w), 'all redone').toEqual(end);
        }
        converged(w, INITIAL);
      }),
      { numRuns: Number(process.env.FC_RUNS ?? 40), seed: Number(process.env.FC_SEED ?? 20261226) }
    );
  });
});
