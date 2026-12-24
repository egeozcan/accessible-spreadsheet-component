// @vitest-environment jsdom
/**
 * Convergence: three grids co-editing through CollabSession and the memory
 * sequencer, under seeded random interleavings of local edits, formats,
 * widths, heights, hidden lines, borders, merged cells, filters, row/column changes, sorts, sheet changes, undo and redo, partial
 * deliveries, server processing and forced refusals. At quiescence every
 * grid stores the same workbook (filters and protection are each reader's
 * own and left out), and it is the server's log replayed on the initial
 * workbook with the headless `applyOperations()`.
 *
 * `FC_SEED` / `FC_RUNS` reproduce or widen a run.
 */
import { afterEach, describe, expect, it } from 'vitest';
import fc from 'fast-check';
import type { Workbook } from '../../engine/workbook.js';
import type { Y11nSpreadsheet } from '../../y11n-spreadsheet.js';
import { applyOperations } from '../apply.js';
import type { Transaction } from '../operations.js';
import { type World, focusProblems, shared, world } from './harness.js';

declare const process: { env: Record<string, string | undefined> };

const INITIAL: Workbook = {
  format: 'y11n-workbook',
  version: 3,
  sheets: [
    {
      id: 'm',
      name: 'Main',
      rows: 12,
      cols: 5,
      cells: {
        '0:0': { rawValue: 'Item' },
        '0:1': { rawValue: 'Qty' },
        '1:0': { rawValue: 'Pen', format: { borders: { top: { style: 'thin' } } } },
        '1:1': { rawValue: '12' },
        '2:0': { rawValue: 'Ink' },
        '2:1': { rawValue: '30' },
        '3:0': { rawValue: 'Cap' },
        '3:1': { rawValue: '7' },
        '4:1': { rawValue: '=SUM(B2:B4)' },
        '5:2': { rawValue: '=B2*2', format: { bold: true } },
        '7:0': { rawValue: 'City' },
        '7:1': { rawValue: 'Sold' },
        '7:2': { rawValue: 'Twice' },
        '8:0': { rawValue: 'Bursa' },
        '8:1': { rawValue: '4' },
        '8:2': { rawValue: '=Towns[@Sold]*2' },
        '6:3': { rawValue: '=SUM(Towns[Sold])' },
      },
      tables: [
        {
          id: 't',
          name: 'Towns',
          range: { start: { row: 7, col: 0 }, end: { row: 8, col: 2 } },
          totalsRow: false,
          style: { name: 'blue', bandedRows: true, bandedColumns: false, firstColumn: false, lastColumn: false },
        },
      ],
      colWidths: { '1': 90 },
      rowHeights: { '2': 40, '8': 50 },
      hiddenRows: [[5, 5]],
      merges: [{ id: 'mg', range: { start: { row: 10, col: 2 }, end: { row: 11, col: 3 } } }],
      comments: [
        { id: 'n1', cell: { row: 2, col: 0 }, author: { name: 'Ann' }, text: 'Hi', at: '2026-01-05T14:30:00Z' },
        { id: 'n2', cell: { row: 8, col: 1 }, author: { name: 'Bo' }, text: 'Ho', at: '2026-01-05T14:31:00Z' },
      ],
      validations: [{ id: 'v', ranges: [{ start: { row: 3, col: 1 }, end: { row: 3, col: 1 } }], type: 'whole', operator: 'greaterThan', formula1: '=B2' }],
    },
    { id: 'o', name: 'Other', rows: 6, cols: 3, cells: { '0:0': { rawValue: '=Main!B3+1' } } },
  ],
};

type Internals = {
  _selection: { moveTo(row: number, col: number, extend?: boolean): void };
  _undo(): boolean;
  _redo(): boolean;
  _handleSheetAdd(): void;
  _handleSheetRename(e: CustomEvent<{ id: number; name: string }>): void;
  _activeSheetId: number;
};
const inner = (g: Y11nSpreadsheet) => g as unknown as Internals;

type Command =
  | { t: 'edit'; c: number; row: number; col: number; value: string }
  | { t: 'format'; c: number; row: number; col: number }
  | { t: 'width'; c: number; col: number; width: number | null }
  | { t: 'rows'; c: number; kind: 'insert' | 'delete'; row: number }
  | { t: 'cols'; c: number; kind: 'insert' | 'delete'; col: number }
  | { t: 'sort'; c: number; descending: boolean }
  | { t: 'addSheet'; c: number }
  | { t: 'renameSheet'; c: number; name: string }
  | { t: 'undo'; c: number }
  | { t: 'redo'; c: number }
  | { t: 'deliver'; c: number; n: number }
  | { t: 'process'; n: number }
  | { t: 'reject'; c: number; reason: 'DENIED' | 'STALE_BASE' }
  | { t: 'insertRows'; c: number; row: number }
  | { t: 'type'; c: number; row: number; col: number; value: string }
  | { t: 'renameTable'; c: number; name: string }
  | { t: 'totals'; c: number; on: boolean }
  | { t: 'addRow'; c: number }
  | { t: 'addTable'; c: number; row: number }
  | { t: 'removeTable'; c: number }
  | { t: 'addChart'; c: number; row: number }
  | { t: 'changeChart'; c: number; title: string }
  | { t: 'removeChart'; c: number }
  | { t: 'sparklines'; c: number; row: number }
  | { t: 'removeSparklines'; c: number; row: number }
  | { t: 'height'; c: number; row: number; height: number | null }
  | { t: 'hide'; c: number; axis: 'row' | 'col'; line: number; count: number }
  | { t: 'unhide'; c: number; axis: 'row' | 'col'; line: number }
  | { t: 'defaults'; c: number; size: number | null }
  | { t: 'borders'; c: number; row: number; col: number; on: boolean }
  | { t: 'merge'; c: number; row: number; col: number; rows: number; cols: number; across: boolean }
  | { t: 'unmerge'; c: number; row: number; col: number }
  | { t: 'filterTable'; c: number; value: string | null }
  | { t: 'resync'; c: number };

const client = fc.integer({ min: 0, max: 2 });
const command: fc.Arbitrary<Command> = fc.oneof(
  { weight: 5, arbitrary: fc.record({ t: fc.constant('edit' as const), c: client, row: fc.integer({ min: 0, max: 9 }), col: fc.integer({ min: 0, max: 3 }), value: fc.constantFrom('1', '2', 'x', '=A2&"!"', '=SUM(B1:B6)', '=Other!A1', '') }) },
  { weight: 2, arbitrary: fc.record({ t: fc.constant('format' as const), c: client, row: fc.integer({ min: 0, max: 9 }), col: fc.integer({ min: 0, max: 3 }) }) },
  { weight: 1, arbitrary: fc.record({ t: fc.constant('width' as const), c: client, col: fc.integer({ min: 0, max: 4 }), width: fc.constantFrom(60, 120, null) }) },
  { weight: 2, arbitrary: fc.record({ t: fc.constant('rows' as const), c: client, kind: fc.constantFrom('insert' as const, 'delete' as const), row: fc.integer({ min: 0, max: 8 }) }) },
  { weight: 1, arbitrary: fc.record({ t: fc.constant('cols' as const), c: client, kind: fc.constantFrom('insert' as const, 'delete' as const), col: fc.integer({ min: 0, max: 3 }) }) },
  { weight: 1, arbitrary: fc.record({ t: fc.constant('sort' as const), c: client, descending: fc.boolean() }) },
  { weight: 3, arbitrary: fc.record({ t: fc.constant('merge' as const), c: client, row: fc.integer({ min: 0, max: 6 }), col: fc.integer({ min: 0, max: 3 }), rows: fc.integer({ min: 0, max: 2 }), cols: fc.integer({ min: 0, max: 2 }), across: fc.boolean() }) },
  { weight: 1, arbitrary: fc.record({ t: fc.constant('unmerge' as const), c: client, row: fc.integer({ min: 0, max: 8 }), col: fc.integer({ min: 0, max: 3 }) }) },
  { weight: 1, arbitrary: fc.record({ t: fc.constant('addSheet' as const), c: client }) },
  { weight: 1, arbitrary: fc.record({ t: fc.constant('renameSheet' as const), c: client, name: fc.constantFrom('Ref', 'Notes', 'Other') }) },
  { weight: 3, arbitrary: fc.record({ t: fc.constant('undo' as const), c: client }) },
  { weight: 2, arbitrary: fc.record({ t: fc.constant('redo' as const), c: client }) },
  { weight: 5, arbitrary: fc.record({ t: fc.constant('deliver' as const), c: client, n: fc.integer({ min: 1, max: 4 }) }) },
  { weight: 4, arbitrary: fc.record({ t: fc.constant('process' as const), n: fc.integer({ min: 1, max: 3 }) }) },
  { weight: 1, arbitrary: fc.record({ t: fc.constant('reject' as const), c: client, reason: fc.constantFrom('DENIED' as const, 'STALE_BASE' as const) }) },
  // Programmatic: applied at once, so a refusal makes the client reload
  { weight: 1, arbitrary: fc.record({ t: fc.constant('insertRows' as const), c: client, row: fc.integer({ min: 0, max: 8 }) }) },
  // Typed by the user in and around the table: header renames, growth and column fills are proposals
  { weight: 6, arbitrary: fc.record({ t: fc.constant('type' as const), c: client, row: fc.integer({ min: 6, max: 11 }), col: fc.integer({ min: 0, max: 3 }), value: fc.constantFrom('7', 'Net', 'Izmir', '=[@Sold]+1', '=SUM(Towns[Sold])', '') }) },
  { weight: 1, arbitrary: fc.record({ t: fc.constant('renameTable' as const), c: client, name: fc.constantFrom('Towns', 'Cities') }) },
  { weight: 1, arbitrary: fc.record({ t: fc.constant('totals' as const), c: client, on: fc.boolean() }) },
  { weight: 1, arbitrary: fc.record({ t: fc.constant('addRow' as const), c: client }) },
  { weight: 1, arbitrary: fc.record({ t: fc.constant('addTable' as const), c: client, row: fc.integer({ min: 0, max: 9 }) }) },
  { weight: 1, arbitrary: fc.record({ t: fc.constant('removeTable' as const), c: client }) },
  { weight: 1, arbitrary: fc.record({ t: fc.constant('addChart' as const), c: client, row: fc.integer({ min: 0, max: 9 }) }) },
  { weight: 1, arbitrary: fc.record({ t: fc.constant('changeChart' as const), c: client, title: fc.constantFrom('A', 'B') }) },
  { weight: 1, arbitrary: fc.record({ t: fc.constant('removeChart' as const), c: client }) },
  { weight: 1, arbitrary: fc.record({ t: fc.constant('sparklines' as const), c: client, row: fc.integer({ min: 0, max: 7 }) }) },
  { weight: 1, arbitrary: fc.record({ t: fc.constant('removeSparklines' as const), c: client, row: fc.integer({ min: 0, max: 7 }) }) },
  { weight: 2, arbitrary: fc.record({ t: fc.constant('height' as const), c: client, row: fc.integer({ min: 0, max: 9 }), height: fc.constantFrom(40, 60, null) }) },
  { weight: 2, arbitrary: fc.record({ t: fc.constant('hide' as const), c: client, axis: fc.constantFrom('row' as const, 'col' as const), line: fc.integer({ min: 0, max: 8 }), count: fc.integer({ min: 1, max: 3 }) }) },
  { weight: 2, arbitrary: fc.record({ t: fc.constant('unhide' as const), c: client, axis: fc.constantFrom('row' as const, 'col' as const), line: fc.integer({ min: 0, max: 8 }) }) },
  { weight: 1, arbitrary: fc.record({ t: fc.constant('defaults' as const), c: client, size: fc.constantFrom(30, 44, null) }) },
  { weight: 2, arbitrary: fc.record({ t: fc.constant('borders' as const), c: client, row: fc.integer({ min: 0, max: 7 }), col: fc.integer({ min: 0, max: 2 }), on: fc.boolean() }) },
  { weight: 1, arbitrary: fc.record({ t: fc.constant('filterTable' as const), c: client, value: fc.constantFrom('Bursa', 'x', null) }) },
  { weight: 1, arbitrary: fc.record({ t: fc.constant('resync' as const), c: client }) }
);

function select(g: Y11nSpreadsheet, r1: number, c1: number, r2 = r1, c2 = c1): void {
  inner(g)._selection.moveTo(r1, c1);
  inner(g)._selection.moveTo(r2, c2, true);
}

async function typeInto(g: Y11nSpreadsheet, row: number, col: number, text: string): Promise<void> {
  select(g, row, col);
  g.requestUpdate();
  await g.updateComplete;
  const grid = g.shadowRoot!.querySelector('.ls-grid')!;
  grid.dispatchEvent(new KeyboardEvent('keydown', { key: 'F2', bubbles: true, composed: true }));
  await g.updateComplete;
  const editor = g.shadowRoot!.querySelector<HTMLInputElement>('#editor');
  if (!editor) return;
  editor.value = text;
  editor.dispatchEvent(new Event('input', { bubbles: true }));
  editor.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true, composed: true }));
}

async function run(w: World, cmd: Command): Promise<void> {
  if (cmd.t === 'process') {
    w.sequencer.process(cmd.n);
    return;
  }
  const c = w.clients[cmd.c];
  const g = c.grid;
  // Work on Main; a client may be looking at another sheet
  if (g.sheets.includes('Main') && cmd.t !== 'deliver' && cmd.t !== 'reject' && cmd.t !== 'resync' && cmd.t !== 'undo' && cmd.t !== 'redo') g.activateSheet('Main');
  const rows = g.rows;
  const cols = g.cols;
  switch (cmd.t) {
    case 'edit':
      if (cmd.row < rows && cmd.col < cols) g.fromCSV(cmd.value === '' ? '""' : cmd.value, { start: { row: cmd.row, col: cmd.col } });
      break;
    case 'format':
      if (cmd.row < rows && cmd.col < cols) g.setCellFormat(`${cmd.row}:${cmd.col}`, { italic: true });
      break;
    case 'width':
      if (cmd.col < cols) g.setColumnWidths({ [cmd.col]: cmd.width });
      break;
    case 'rows':
      if (cmd.row < rows) {
        select(g, cmd.row, 0);
        if (cmd.kind === 'insert') g.insertRowsAtSelection('above');
        else if (rows > 2) g.deleteSelectedRows();
      }
      break;
    case 'cols':
      if (cmd.col < cols) {
        select(g, 0, cmd.col);
        if (cmd.kind === 'insert') g.insertColumnsAtSelection('left');
        else if (cols > 2) g.deleteSelectedColumns();
      }
      break;
    case 'sort':
      select(g, 1, 0, Math.min(6, rows - 1), Math.min(2, cols - 1));
      g.sortSelection(cmd.descending ? 'descending' : 'ascending');
      break;
    case 'merge':
      try {
        g.mergeCells({ start: { row: cmd.row, col: cmd.col }, end: { row: cmd.row + cmd.rows, col: cmd.col + cmd.cols } }, cmd.across ? 'across' : 'center');
      } catch (e) {
        // A single cell, a table in the way, or not on the sheet any more
        if (!(e instanceof RangeError)) throw e;
      }
      break;
    case 'unmerge':
      if (cmd.row < rows && cmd.col < cols) g.unmergeCells({ start: { row: cmd.row, col: cmd.col }, end: { row: cmd.row, col: cmd.col } });
      break;
    case 'addSheet':
      inner(g)._handleSheetAdd();
      break;
    case 'renameSheet': {
      const sheet = g.sheets[g.sheets.length - 1];
      g.activateSheet(sheet);
      inner(g)._handleSheetRename(new CustomEvent('sheet-rename', { detail: { id: inner(g)._activeSheetId, name: cmd.name } }));
      break;
    }
    case 'undo':
      inner(g)._undo();
      break;
    case 'redo':
      inner(g)._redo();
      break;
    case 'deliver':
      c.connection.deliver(cmd.n);
      break;
    case 'reject':
      w.sequencer.rejectNext(cmd.reason, c.connection.connectionId);
      break;
    case 'insertRows':
      if (cmd.row < rows) g.insertRows(cmd.row, 1);
      break;
    case 'type':
      if (cmd.row < rows && cmd.col < cols) await typeInto(g, cmd.row, cmd.col, cmd.value);
      break;
    case 'renameTable':
    case 'totals':
    case 'removeTable': {
      const table = g.getTables()[0];
      if (!table) break;
      if (cmd.t === 'removeTable') g.removeTable(table.id);
      else if (cmd.t === 'totals') g.updateTable(table.id, { totalsRow: cmd.on });
      else if (!g.getTables().some((t) => t.name === cmd.name)) g.updateTable(table.id, { name: cmd.name });
      break;
    }
    case 'addRow': {
      const table = g.getTables()[0];
      if (!table) break;
      select(g, table.range.start.row, 0);
      g.addTableRow();
      break;
    }
    case 'addTable':
      try {
        g.addTable({ start: { row: cmd.row, col: 0 }, end: { row: cmd.row + 1, col: 1 } });
      } catch (e) {
        // No room for a table there
        if (!(e instanceof RangeError)) throw e;
      }
      break;
    case 'addChart':
      if (cmd.row + 1 < rows && cols > 1) g.addChart({ source: `$A$${cmd.row + 1}:$B$${cmd.row + 2}` });
      break;
    case 'changeChart':
    case 'removeChart': {
      const chart = g.getCharts()[0];
      if (!chart) break;
      if (cmd.t === 'removeChart') g.removeChart(chart.id);
      else g.updateChart(chart.id, { title: cmd.title });
      break;
    }
    case 'sparklines':
      if (cmd.row + 1 < rows && cols > 2) g.addSparklines({ range: { start: { row: cmd.row, col: 2 }, end: { row: cmd.row + 1, col: 2 } }, source: `A${cmd.row + 1}:B${cmd.row + 1}` });
      break;
    case 'removeSparklines':
      if (cmd.row < rows && cols > 2) g.removeSparklines({ start: { row: cmd.row, col: 2 }, end: { row: cmd.row, col: 2 } });
      break;
    case 'height':
      if (cmd.row < rows) g.setRowHeight(cmd.row, cmd.height);
      break;
    case 'hide':
    case 'unhide': {
      const count = Math.min(cmd.t === 'hide' ? cmd.count : 1, (cmd.axis === 'row' ? rows : cols) - cmd.line);
      if (count > 0) g[`${cmd.t}${cmd.axis === 'row' ? 'Rows' : 'Columns'}`](cmd.line, count);
      break;
    }
    case 'defaults':
      g.setDefaultSizes({ rowHeight: cmd.size });
      break;
    case 'borders':
      if (cmd.row + 1 < rows && cmd.col + 1 < cols) {
        select(g, cmd.row, cmd.col, cmd.row + 1, cmd.col + 1);
        g.setSelectionBorders(cmd.on ? 'all' : 'none');
      }
      break;
    case 'filterTable': {
      // Each reader's own, but it decides which rows a sort moves
      const table = g.getTables()[0];
      if (!table) break;
      if (cmd.value === null) g.removeFilter({ table: table.name });
      else g.setFilter(table.range, [{ col: table.range.start.col, values: [cmd.value] }]);
      break;
    }
    case 'resync':
      w.sequencer.requestResync(c.connection.connectionId);
      break;
  }
  await g.updateComplete;
}

afterEach(() => {
  document.body.innerHTML = '';
});

describe('convergence', () => {
  it('every grid ends with the same workbook, the log replayed', async () => {
    const seed = Number(process.env.FC_SEED ?? 20261130);
    const numRuns = Number(process.env.FC_RUNS ?? 40);
    const replay = process.env.FC_REPLAY ? [[JSON.parse(process.env.FC_REPLAY) as Command[]]] : undefined;
    await fc.assert(
      fc.asyncProperty(fc.array(command, { minLength: 5, maxLength: 40 }), async (commands) => {
        document.body.innerHTML = '';
        const w = await world(INITIAL, ['Ana', 'Bo', 'Cy']);
        for (const cmd of commands) {
          await run(w, cmd);
          // Each has one tab stop, a cell that is shown
          for (const { grid, name } of w.clients) {
            await grid.updateComplete;
            expect(focusProblems(grid, false), `${name} after ${cmd.t}`).toEqual([]);
          }
        }
        await w.settle();
        const log: Transaction[] = w.sequencer.log.map((t) => ({ id: `seq:${t.seq}`, ops: t.ops, sequenced: t.sequenced, source: 'remote', applied: true }));
        const expected = shared(applyOperations(INITIAL, log));
        if (process.env.FC_DUMP) {
          const fs = (await import(/* @vite-ignore */ 'node:fs' as string)) as { writeFileSync(path: string, text: string): void };
          fs.writeFileSync(process.env.FC_DUMP, JSON.stringify({ expected, log, grids: w.clients.map((c) => shared(c.grid.getWorkbook())) }, null, 1));
        }
        for (const c of w.clients) expect(shared(c.grid.getWorkbook()), c.name).toEqual(expected);
      }),
      { seed, numRuns, endOnFailure: !process.env.FC_SHRINK, examples: replay as [Command[]][] | undefined }
    );
  }, 600_000);
});
