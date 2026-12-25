// @vitest-environment jsdom
/**
 * Actions a user takes while others of theirs wait for the server: they mean
 * the cells the user saw, and what comes out is what a server that answers at
 * once would have given. A property test compares the two; the rest are the
 * cases it was written for, and those where nothing is done instead.
 */
import fc from 'fast-check';
import { afterEach, describe, expect, it, vi } from 'vitest';
import type { Workbook } from '../../engine/workbook.js';
import type { Command } from '../../objects/command.js';
import { createTable, renameColumns, setTotal, setTotalsRow } from '../../tables/commands.js';
import type { Y11nSpreadsheet } from '../../y11n-spreadsheet.js';
import { type World, converged, shared, world } from './harness.js';

declare const process: { env: Record<string, string | undefined> };

vi.setConfig({ testTimeout: 600_000 });

const HEADERS = ['Id', 'Age', 'Phone', 'City'];
/** Where the block of Ana's records is: below what Bo works in */
const TOP = 6;

const INITIAL: Workbook = {
  format: 'y11n-workbook',
  version: 1,
  sheets: [
    {
      id: 'm',
      name: 'Main',
      rows: 24,
      cols: 9,
      cells: Object.fromEntries([
        ...[0, 1, 2].map((r) => [`${r + 1}:0`, { rawValue: `b${r}` }]),
        ...Array.from({ length: 9 }, (_, r) =>
          HEADERS.map((header, c) => [`${TOP + r}:${c}`, { rawValue: r === 0 ? header : c === 0 ? `r${r}` : c === 1 ? String((r * 5) % 11) : `${header}${r}` }])
        ).flat(),
      ]),
    },
    { id: 'o', name: 'Other', rows: 8, cols: 4, cells: { '0:0': { rawValue: '=Main!B9+1' }, '1:0': { rawValue: 'x' } } },
    { id: 'z', name: 'Third', rows: 8, cols: 4, cells: {} },
  ],
};

type Cell = { row: number; col: number };
type Internals = {
  _selection: { moveTo(row: number, col: number, extend?: boolean): void; range: { start: Cell; end: Cell } };
  _sheets: Array<{ id: number; uid: string; name: string }>;
  _modeAnnouncement: string;
  _runCommand(run: { command: Command; source: 'user' }): boolean;
  _names: { save(detail: { name: string; refersTo: string; sheet: string; previous?: string }): void; _handleRemove(e: CustomEvent<{ name: string }>): void };
  _handleSheetAdd(): void;
  _handleSheetRename(e: CustomEvent<{ id: number; name: string }>): void;
  _handleSheetRemove(e: CustomEvent<{ id: number }>): void;
  _handleSheetMove(e: CustomEvent<{ id: number; index: number }>): void;
};
const inner = (g: Y11nSpreadsheet) => g as unknown as Internals;
const said = (g: Y11nSpreadsheet) => inner(g)._modeAnnouncement;

async function select(g: Y11nSpreadsheet, row: number, col: number, toRow = row, toCol = col): Promise<void> {
  const { _selection: selection } = inner(g);
  selection.moveTo(row, col);
  if (toRow !== row || toCol !== col) selection.moveTo(toRow, toCol, true);
  g.requestUpdate();
  await g.updateComplete;
}

const main = (g: Y11nSpreadsheet) => inner(g)._sheets.find((s) => s.uid === 'm')!.name;

/** The cell of the first sheet that says `text`. */
function find(g: Y11nSpreadsheet, text: string): Cell | null {
  for (const [key, cell] of g.getSheetData(main(g))) {
    if (cell.rawValue !== text) continue;
    const [row, col] = key.split(':').map(Number);
    return { row, col };
  }
  return null;
}
async function selectText(g: Y11nSpreadsheet, from: string, to = from): Promise<void> {
  // An added sheet is shown
  if (g.activeSheet !== main(g)) g.activateSheet(main(g));
  const [a, b] = [find(g, from)!, find(g, to)!];
  await select(g, a.row, a.col, b.row, b.col);
}

/** What is stored, with the ids that were made up on the way told apart only by their order. */
function stored(g: Y11nSpreadsheet): Workbook {
  const book = shared(g.getWorkbook());
  let made = 0;
  for (const sheet of book.sheets) {
    sheet.cells = Object.fromEntries(Object.entries(sheet.cells).sort());
    // An added sheet has the size of the one that was shown when it was asked for
    if (!['m', 'o', 'z'].includes(sheet.id)) Object.assign(sheet, { id: `new ${++made}`, rows: 0, cols: 0 });
  }
  return book;
}
const ids = (g: Y11nSpreadsheet, col = 0) => {
  const data = g.getSheetData(main(g));
  return Array.from({ length: g.rows }, (_, row) => data.get(`${row}:${col}`)?.rawValue ?? '').join(' ').trim();
};

async function all(w: World, step: 'undo' | 'redo'): Promise<void> {
  const g = w.clients[0].grid;
  for (let i = 0; step === 'undo' ? g.canUndo : g.canRedo; i++) {
    expect(i).toBeLessThan(80);
    g[step]();
    await w.settle();
    await g.updateComplete;
  }
}

afterEach(() => {
  document.body.innerHTML = '';
});

const start = async (names = ['Ana']) => {
  const w = await world(INITIAL, names);
  return { w, g: w.clients[0].grid };
};

type Act = (g: Y11nSpreadsheet) => unknown;
const on = (text: string, act: Act, to?: string): Act => async (g) => {
  await selectText(g, text, to);
  return act(g);
};
const above: Act = (g) => g.insertRowsAtSelection('above');
const below: Act = (g) => g.insertRowsAtSelection('below');
const left: Act = (g) => g.insertColumnsAtSelection('left');
const right: Act = (g) => g.insertColumnsAtSelection('right');
const deleteRows: Act = (g) => g.deleteSelectedRows();
const deleteCols: Act = (g) => g.deleteSelectedColumns();
const ascending: Act = (g) => g.sortSelection('ascending');
const descending: Act = (g) => g.sortSelection('descending');
const undo: Act = (g) => g.undo();
const redo: Act = (g) => g.redo();
const write = (text: string, value: string): Act => (g) => g.fromCSV(value, { start: find(g, text)! });
const command = (make: () => Command): Act => (g) => inner(g)._runCommand({ command: make(), source: 'user' });
const sheetId = (g: Y11nSpreadsheet, uid: string) => inner(g)._sheets.find((s) => s.uid === uid)!.id;
const renameTo = (uid: string, name: string): Act => (g) => inner(g)._handleSheetRename(new CustomEvent('x', { detail: { id: sheetId(g, uid), name } }));
const moveBy = (uid: string, by: number): Act => (g) =>
  inner(g)._handleSheetMove(new CustomEvent('x', { detail: { id: sheetId(g, uid), index: inner(g)._sheets.findIndex((s) => s.uid === uid) + by } }));
const removeSheet = (uid: string): Act => (g) => inner(g)._handleSheetRemove(new CustomEvent('x', { detail: { id: sheetId(g, uid) } }));
const addSheet: Act = (g) => inner(g)._handleSheetAdd();
/** All records selected, with an id active: the last or, when `last` is set, the first */
const block = (act: Act, last = false): Act => async (g) => {
  const cells = [...g.getSheetData(main(g))].filter(([, c]) => /^r\d$/.test(c.rawValue)).map(([key]) => Number(key.split(':')[0]));
  const cols = HEADERS.flatMap((h) => find(g, h)?.col ?? []);
  const rows = [Math.min(...cells), Math.max(...cells)];
  const [from, to] = last ? rows.reverse() : rows;
  await select(g, from, Math.max(...cols), to, Math.min(...cols));
  return act(g);
};
/** A name for the cell that says `text` */
const nameCell = (name: string, text: string): Act => (g) => {
  const { row, col } = find(g, text)!;
  return inner(g)._names.save({ name, refersTo: `=${main(g)}!$${'ABCDEFGHI'[col]}$${row + 1}`, sheet: main(g) });
};
const renameName = (previous: string, name: string): Act => (g) => {
  const refersTo = g.getNames().find((n) => n.name === previous)!.refersTo;
  return inner(g)._names.save({ name, refersTo, sheet: main(g), previous });
};
const table: Act = (g) => {
  const at = find(g, 'Id')!;
  const range = { start: at, end: { row: at.row + 8, col: at.col + 3 } };
  return inner(g)._runCommand({ command: createTable('m', { id: 't', name: 'People', range, totalsRow: false, style: { name: 'blue', bandedRows: true, bandedColumns: false, firstColumn: false, lastColumn: false } }), source: 'user' });
};

/** The actions one after another, with a server that answers at once and with one that answers at the end. */
async function compared(acts: Act[]): Promise<{ slow: World; g: Y11nSpreadsheet }> {
  const instant = await start();
  for (const act of acts) {
    await act(instant.g);
    await instant.w.settle();
    await instant.g.updateComplete;
  }
  const { w, g } = await start();
  const before = stored(g);
  for (const act of acts) await act(g);
  await w.settle();
  await g.updateComplete;
  expect(stored(g)).toEqual(stored(instant.g));
  converged(w, INITIAL);
  const end = stored(g);
  if (!g.canRedo) {
    const names = !!end.names || JSON.stringify(end.sheets.map((s) => [s.id, s.name])) !== JSON.stringify(before.sheets.map((s) => [s.id, s.name]));
    await all(w, 'undo');
    // Names and sheets are not undoable
    if (!names) expect(stored(g)).toEqual(before);
    await all(w, 'redo');
    if (!names) expect(stored(g)).toEqual(end);
  }
  return { slow: w, g };
}

describe('two actions in a row on a slow server do what they do on one that answers at once', () => {
  const cases: Record<string, Act[]> = {
    'a row inserted, another deleted': [on('r2', above), on('r6', deleteRows)],
    'a row deleted, another deleted': [on('r2', deleteRows), on('r6', deleteRows)],
    'a row inserted below, one above the same': [on('r2', below), on('r2', above)],
    'a row deleted, the next inserted above': [on('r2', deleteRows), on('r3', above)],
    'a column inserted, then a sort': [on('Age', left), block(ascending)],
    'a column deleted, then a sort': [on('City', deleteCols), on('5', ascending)],
    'a row inserted, then a sort': [on('r8', above), block(ascending)],
    'a sort, a row deleted': [on('5', ascending), on('r5', deleteRows)],
    'a sort, a row inserted': [on('5', descending), on('r5', above)],
    'two sorts': [on('5', ascending), on('City2', descending)],
    'delete pressed twice': [on('r3', deleteRows), deleteRows],
    'delete pressed three times on two rows': [on('r3', deleteRows, 'r4'), deleteRows, deleteRows],
    'insert pressed three times': [on('r3', above), above, above],
    'insert below pressed three times': [on('r3', below), below, below],
    'columns inserted right three times': [on('Age', right), right, right],
    'columns deleted twice': [on('Age', deleteCols), deleteCols],
    'the last row of the block, twice': [on('r8', deleteRows), deleteRows],
    'three rows, picked each time': [on('r2', deleteRows), on('r5', deleteRows), on('r7', deleteRows)],
    'rows and columns': [on('r2', above), on('Phone', left), on('r5', deleteRows), on('Id', left)],
    'typed text before a sort takes its turn': [on('r2', above), block(ascending), write('Phone4', 'typed')],
    'undone and done again': [on('r2', deleteRows), undo, on('r6', deleteRows)],
    'all records, after a sort that took the header along': [on('Age', deleteCols), on('r1', descending), on('r1', above), block(descending, true)],
    'undone, then done again to the same row': [on('r2', deleteRows), undo, on('r2', deleteRows)],
    'two rows after an undone deletion of one': [on('r2', deleteRows), undo, on('r2', deleteRows, 'r3')],
    'rows a sort took apart, after that is undone': [on('5', ascending), undo, on('r1', deleteRows, 'r2')],
    'columns after an undone deletion': [on('Age', deleteCols), undo, on('Age', left)],
    'undone, redone, another': [on('r2', deleteRows), undo, redo, on('r6', deleteRows)],
    'undone, then the same key': [on('r2', deleteRows), undo, deleteRows],
    'a name for a cell below an inserted row': [on('r2', above), nameCell('Six', 'r6')],
    'a name for a cell that a sort moves': [on('5', ascending), nameCell('Six', 'r6')],
    'a sheet renamed and named for': [renameTo('m', 'People'), on('r3', deleteRows)],
    'sheets renamed in a row': [renameTo('o', 'Notes'), renameTo('z', 'More'), renameTo('o', 'Again')],
    'a sheet renamed, then names': [renameTo('m', 'People'), nameCell('Six', 'r6'), renameTo('m', 'Persons')],
    'a sheet moved twice': [moveBy('z', -1), moveBy('z', -1)],
    'a sheet moved, another deleted': [moveBy('z', -1), removeSheet('o')],
    'two sheets added': [addSheet, addSheet],
    'a sheet added, one deleted, one moved': [addSheet, removeSheet('o'), moveBy('z', -1)],
    'a table below a deleted row': [on('b1', deleteRows), table],
    'a table, then a sort of it': [table, on('5', ascending)],
    'a table, then its columns': [table, on('Phone', left), on('r4', deleteRows)],
  };
  for (const [name, acts] of Object.entries(cases)) it(name, async () => void (await compared(acts)));

  it.each([
    ['column', on('Age', left)],
    ['row', on('r3', above)],
  ])('a sort keeps the records and the header the user saw together over an inserted %s', async (_what, insert) => {
    const { w, g } = await start();
    const records = () => {
      const data = g.getSheetData('Main');
      return Array.from({ length: g.rows }, (_, row) => Array.from({ length: g.cols }, (_, col) => data.get(`${row}:${col}`)?.rawValue ?? '').join(' ').replace(/ +/g, ' ').trim()).filter((r) => /^(Id|r)/.test(r));
    };
    const were = records();
    await insert(g);
    await on('5', ascending)(g);
    await write('Phone4', 'typed')(g);
    await w.settle();
    const now = records().map((r) => r.replace('typed', 'Phone4'));
    expect([...now].sort()).toEqual([...were].sort());
    expect(now[0]).toBe(were[0]);
    expect(now.slice(1).map((r) => Number(r.split(' ')[1]))).toEqual([2, 3, 4, 5, 7, 8, 9, 10]);
    converged(w, INITIAL);
  });

  it('text typed in a column that was empty goes with its row in a sort that waits', async () => {
    const { w, g } = await start();
    await on('r2', above)(g);
    await block(ascending)(g);
    g.fromCSV('note', { start: { row: find(g, 'r1')!.row, col: 4 } });
    await w.settle();
    expect(find(g, 'note')).toEqual({ row: find(g, 'r1')!.row, col: 4 });
    converged(w, INITIAL);
  });

  it('a name renamed twice, by who saw the first one', async () => {
    const { w, g } = await start();
    nameCell('One', 'r1')(g);
    await w.settle();
    renameName('One', 'Two')(g);
    renameName('One', 'Three')(g);
    await w.settle();
    expect(g.getNames().map((n) => n.name)).toEqual(['Three']);
    converged(w, INITIAL);
  });

  it('a column renamed twice, and its total', async () => {
    const { w, g } = await start();
    table(g);
    await w.settle();
    command(() => setTotalsRow('m', 't', true, 'Total'))(g);
    await w.settle();
    command(() => renameColumns('m', 't', [{ from: 'Age', to: 'Years' }]))(g);
    command(() => setTotal('m', 't', 'Age', 'sum'))(g);
    command(() => renameColumns('m', 't', [{ from: 'Age', to: 'Y' }]))(g);
    await w.settle();
    const at = find(g, 'Y')!;
    expect(at).toEqual({ row: TOP, col: 1 });
    expect(g.getSheetData('Main').get(`${TOP + 9}:1`)?.rawValue).toContain('Y');
    converged(w, INITIAL);
  });
});

describe('an action on cells that are gone by its turn', () => {
  it('is not made when an earlier one deleted them, and that is said', async () => {
    const { w, g } = await start();
    await on('r4', deleteRows)(g);
    await on('r4', deleteRows)(g);
    await w.settle();
    expect(ids(g)).toBe('b0 b1 b2   Id r1 r2 r3 r5 r6 r7 r8');
    expect(said(g)).toMatch(/not done, its cells are not there any more/);
    converged(w, INITIAL);
  });

  it('is not made when it sorts by a column an earlier one deleted', async () => {
    const { w, g } = await start();
    await on('Phone', deleteCols)(g);
    await on('r1', descending, 'Phone8')(g);
    await w.settle();
    expect(ids(g)).toBe('b0 b1 b2   Id r1 r2 r3 r4 r5 r6 r7 r8');
    expect(said(g)).toMatch(/^Sorting: not done, its cells/);
    converged(w, INITIAL);
  });

  it('is not made when a sort takes several rows apart', async () => {
    const { w, g } = await start();
    await on('5', ascending)(g);
    await on('r1', deleteRows, 'r2')(g);
    await w.settle();
    expect(ids(g).split(' ').filter((t) => /^r/.test(t))).toHaveLength(8);
    expect(said(g)).toBe('Inserting or deleting rows or columns: not done, its cells are not there any more: the rows were sorted');
    converged(w, INITIAL);
  });

  it.each([
    ['before both', 0],
    ['before the second', 1],
  ])('is not made when a co-editor inserted rows among those to delete, %s', async (_when, first) => {
    const { w, g } = await start(['Ana', 'Bo']);
    const [ana, bo] = w.clients;
    if (first === 0) await on('r5', above)(bo.grid);
    await on('b0', deleteRows)(g);
    await on('r4', deleteRows, 'r5')(g);
    if (first === 1) {
      w.sequencer.process();
      bo.connection.deliver();
      await bo.grid.updateComplete;
      await on('r5', above)(bo.grid);
      w.sequencer.process();
      ana.connection.deliver();
    }
    await w.settle();
    expect(ids(g)).toContain('r4  r5');
    expect(said(g)).toMatch(/not done/);
    converged(w, INITIAL);
  });

  it('is not made after the one it follows was refused, but another one is', async () => {
    const { w, g } = await start();
    w.sequencer.rejectNext('DENIED');
    await on('r2', deleteRows)(g);
    await deleteRows(g);
    await on('r6', deleteRows)(g);
    await w.settle();
    expect(ids(g)).toBe('b0 b1 b2   Id r1 r2 r3 r4 r5 r7 r8');
    converged(w, INITIAL);
  });

  it('says what else is not made', async () => {
    const { w, g } = await start();
    w.sequencer.rejectNext('DENIED');
    await on('r2', deleteRows)(g);
    await deleteRows(g);
    await w.settle();
    expect(said(g)).toBe('Inserting or deleting rows or columns: not done, the server refused it. What was asked for after it was not done either');
    expect(ids(g)).toBe('b0 b1 b2   Id r1 r2 r3 r4 r5 r6 r7 r8');
  });
});

it('a sheet is not given the name that another still has where the user looks', async () => {
  const { w, g } = await start();
  renameTo('o', 'Notes')(g);
  renameTo('z', 'Other')(g);
  expect(said(g)).toMatch(/Other/);
  await w.settle();
  expect(g.sheets).toEqual(['Main', 'Notes', 'Third']);
});

describe('with a co-editor', () => {
  it('actions follow the cells over what both do', async () => {
    const { w, g } = await start(['Ana', 'Bo']);
    const bo = w.clients[1].grid;
    await on('r2', above)(g);
    await on('b1', above)(bo);
    await on('r6', deleteRows)(g);
    await on('b0', deleteRows)(bo);
    await deleteRows(g);
    await w.settle();
    expect(ids(g)).toBe('b1 b2   Id r1  r2 r3 r4 r5 r8');
    converged(w, INITIAL);
  });
});

describe('rows for a table', () => {
  const withTable = async (names: string[], row: number) => {
    const { w, g } = await start(names);
    table(g);
    g.fromCSV('under', { start: { row, col: 0 } });
    await w.settle();
    await selectText(g, 'r1');
    return { w, g };
  };
  const under = (g: Y11nSpreadsheet) => find(g, 'under')!.row - g.getTables()[0].range.end.row;

  it('go below it, whatever a co-editor sorts and wherever the cursor is', async () => {
    const { w, g } = await withTable(['Ana', 'Bo'], TOP + 9);
    await on('b1', descending)(w.clients[1].grid);
    g.addTableRow();
    await w.settle();
    expect(ids(g)).toBe('b2 b1 b0   Id r1 r2 r3 r4 r5 r6 r7 r8  under');
    expect(under(g)).toBe(1);
    converged(w, INITIAL);
  });

  it('are the same when another action of the user waits', async () => {
    const { w, g } = await withTable(['Ana'], TOP + 9);
    await on('b1', descending)(g);
    await selectText(g, 'r1');
    g.addTableRow();
    await w.settle();
    expect(ids(g)).toBe('b2 b1 b0   Id r1 r2 r3 r4 r5 r6 r7 r8  under');
    expect(under(g)).toBe(1);
  });

  it('never take in a row with something in it', async () => {
    const { w, g } = await withTable(['Ana'], TOP + 10);
    g.addTableRow();
    g.addTableRow();
    await w.settle();
    expect(under(g)).toBe(1);
    expect(said(g)).toContain('not done');
  });
});

it('who went to another sheet while a row waited stays there, and the next key is for its cell', async () => {
  const { w, g } = await start();
  await on('r2', above)(g);
  g.activateSheet('Other');
  await select(g, 3, 1);
  await w.settle();
  expect(g.activeSheet).toBe('Other');
  expect(inner(g)._selection.range.start).toEqual({ row: 3, col: 1 });
  expect(find(g, 'r2')!.row).toBe(TOP + 3);
  // Undo shows what it undoes
  g.undo();
  await w.settle();
  expect(g.activeSheet).toBe('Main');
  expect(ids(g)).toBe('b0 b1 b2   Id r1 r2 r3 r4 r5 r6 r7 r8');
});

it('what waits in a grid that is made read-only is not made, and that is said', async () => {
  const { w, g } = await start();
  await on('r2', above)(g);
  await on('r5', deleteRows)(g);
  g.readOnly = true;
  await w.settle();
  expect(ids(g)).toBe('b0 b1 b2   Id r1  r2 r3 r4 r5 r6 r7 r8');
  expect(said(g)).toMatch(/read-only/i);
});

it('a deletion of every row that is refused leaves the focus and the view alone', async () => {
  const { g } = await start();
  await select(g, 0, 0, g.rows - 1, g.cols - 1);
  const focused = vi.spyOn(g as unknown as { _focusActiveCell(): void }, '_focusActiveCell');
  const cell = g.shadowRoot!.querySelector('[role="gridcell"]')!;
  cell.dispatchEvent(new KeyboardEvent('keydown', { key: '-', code: 'Minus', ctrlKey: true, bubbles: true, composed: true }));
  await g.updateComplete;
  expect(said(g)).toContain('every row');
  expect(focused).not.toHaveBeenCalled();
});

/** Whether no line in or around the records is blank */
function isWhole(g: Y11nSpreadsheet): boolean {
  const at = find(g, 'Id');
  if (!at) return false;
  const { row, col } = at;
  const rows = [...g.getSheetData(main(g)).values()].filter((c) => /^r\d$/.test(c.rawValue)).length;
  const cols = HEADERS.filter((h) => find(g, h)).length;
  for (let i = 0; i <= rows; i++) for (let j = 0; j < cols; j++) if (!g.getSheetData(main(g)).get(`${row + i}:${col + j}`)?.rawValue) return false;
  return true;
}

/** What Ana does, on the record `r` and a column, or without selecting anything (`same`) */
const ANA: Record<string, (r: string, header: string, n: number, id: string) => { cell: string; act: Act }> = {
  above: (r) => ({ cell: r, act: above }),
  below: (r) => ({ cell: r, act: below }),
  deleteRow: (r) => ({ cell: r, act: deleteRows }),
  left: (_r, header) => ({ cell: header, act: left }),
  right: (_r, header) => ({ cell: header, act: right }),
  deleteCol: (_r, header) => ({ cell: header === 'Id' ? 'City' : header, act: deleteCols }),
  sort: (r, _h, n) => ({ cell: r, act: n % 2 ? ascending : descending }),
  sortAll: (r, _h, n) => ({ cell: r, act: block(n % 2 ? ascending : descending, n > 1) }),
};
const ANYWHERE: Record<string, (n: number, id: string) => Act> = {
  undo: () => undo,
  redo: () => redo,
  addSheet: () => addSheet,
  moveSheet: (n) => moveBy('z', n % 2 ? 1 : -1),
  renameSheet: (n, id) => renameTo(n % 2 ? 'o' : 'm2', `S${id}`),
  name: (n, id) => nameCell(`N${id}_`, `r${n + 1}`),
};
/** What Bo does, in the rows above Ana's and by their contents too, so that it comes to the same before or after hers */
const BO: Record<string, (n: number, id: string) => Act> = {
  above: (n) => on(`b${n % 3}`, above),
  write: (n, id) => (g) => {
    const at = find(g, `b${n % 3}`)!;
    g.setRangeFormat({ start: at, end: at }, { fontSize: 10 + Number(id) });
  },
};
const step = fc.record({
  who: fc.constantFrom('ana', 'ana', 'ana', 'same', 'same', 'any', 'bo', 'server', 'server'),
  t: fc.constantFrom(...Object.keys(ANA)),
  any: fc.constantFrom(...Object.keys(ANYWHERE)),
  r: fc.integer({ min: 1, max: 8 }),
  c: fc.nat(3),
  n: fc.nat(3),
});

it('the same key pressed again is for what the one before leaves, also after a sheet was shown meanwhile', async () => {
  const { slow } = await compared([addSheet, on('r1', above), on('r1', above), deleteRows]);
  expect(ids(slow.clients[0].grid)).toBe('b0 b1 b2   Id  r1 r2 r3 r4 r5 r6 r7 r8');
  // The sheet is added and shown before the rest is asked for again
  const { w, g } = await start();
  await addSheet(g);
  await on('r1', above)(g);
  await on('r1', above)(g);
  w.sequencer.process(1);
  w.clients[0].connection.deliver(1);
  await g.updateComplete;
  deleteRows(g);
  await w.settle();
  expect(ids(g)).toBe('b0 b1 b2   Id  r1 r2 r3 r4 r5 r6 r7 r8');
});

it('a second table with the name of one that waits is not made, and said so', async () => {
  const { w, g } = await start();
  table(g);
  const other = { start: { row: 1, col: 5 }, end: { row: 3, col: 6 } };
  command(() => createTable('m', { id: 'u', name: 'People', range: other, totalsRow: false, style: { name: 'blue', bandedRows: true, bandedColumns: false, firstColumn: false, lastColumn: false } }))(g);
  await w.settle();
  expect(g.getTables().map((t) => t.id)).toEqual(['t']);
  expect(said(g)).toContain('not done');
  converged(w, INITIAL);
});

it('a selection whose last column or row is deleted does not take in the next one', async () => {
  const { w, g } = await start();
  await on('City', deleteCols)(g);
  await block(() => undefined)(g);
  await w.settle();
  expect(inner(g)._selection.range).toEqual({ start: { row: 7, col: 0 }, end: { row: 14, col: 2 } });
  await on('r8', deleteRows)(g);
  await block(() => undefined, true)(g);
  await w.settle();
  expect(inner(g)._selection.range).toEqual({ start: { row: 7, col: 0 }, end: { row: 13, col: 2 } });
  // All of it: what took its place
  await on('r7', deleteRows)(g);
  await selectText(g, 'r7');
  await w.settle();
  expect(inner(g)._selection.range).toEqual({ start: { row: 13, col: 0 }, end: { row: 13, col: 0 } });
});

type Step = { who: string; t: string; any: string; r: number; c: number; n: number };

/** The same steps with a server that answers when it is told to and with one that does at once: they come to the same, and all of it can be undone. */
async function compare(steps: Step[], together: boolean, log?: (w: 'instant' | 'slow', step: string, grid: Y11nSpreadsheet) => void): Promise<void> {
  document.body.innerHTML = '';
  const people = together ? ['Ana', 'Bo'] : ['Ana'];
  const [slow, instant] = [await world(INITIAL, people, { maxRetries: 50 }), await world(INITIAL, people)];
  const worlds = [instant, slow];
  const start = stored(slow.clients[0].grid);
  const both = async (act: Act, i = 0) => {
    for (const w of worlds) {
      await act(w.clients[i].grid);
      if (w === instant) await w.settle();
      await w.clients[i].grid.updateComplete;
    }
  };
  // Nothing was selected yet: what `same` would be for
  let last = false;
  let sorts = false;
  let sorted = false;
  let undoable = true;
  for (const [i, { who, t, any, r, c, n }] of steps.entries()) {
    if (i > 0) for (const w of worlds) log?.(w === slow ? 'slow' : 'instant', steps[i - 1].who === 'any' ? steps[i - 1].any : steps[i - 1].t, w.clients[0].grid);
    const id = String(i);
    if (who === 'server') {
      const { connection } = slow.clients[r % people.length];
      if (c === 0) slow.sequencer.rejectNext('STALE_BASE', connection.connectionId);
      else if (n === 3) await slow.settle();
      else if (n % 2) slow.sequencer.process(1);
      else connection.deliver(1);
      for (const { grid } of slow.clients) await grid.updateComplete;
    } else if (who === 'bo') {
      if (together) await both(BO[n % 2 ? 'write' : 'above'](r, id), 1);
    } else if (who === 'any') {
      // Which of them are left to undo depends on when a co-editor's rows arrive
      if (together && (any === 'undo' || any === 'redo')) continue;
      if (any === 'renameSheet' && n % 2 === 0) continue;
      if (any === 'redo' && !slow.clients[0].grid.canRedo) {
        // A sort that waits can turn out to change nothing, and then leaves what can be redone
        expect(sorted || !instant.clients[0].grid.canRedo, 'can redo').toBe(true);
        continue;
      }
      // There is no such button for the last one, where it still is the last
      if (any === 'moveSheet' && n % 2 && worlds.some((w) => inner(w.clients[0].grid)._sheets.slice(-1)[0].uid === 'z')) continue;
      if (any === 'name' && worlds.some((w) => !find(w.clients[0].grid, `r${n + 1}`))) continue;
      if (!['undo', 'redo'].includes(any)) undoable = false;
      await both(ANYWHERE[any](n, id));
      // It is the added sheet's selection now, where the server answered
      if (any === 'addSheet') last = false;
    } else {
      const { cell, act } = ANA[t](`r${r}`, HEADERS[c], n, id);
      if (who === 'same') {
        // Bo's cells are in that column too
        if (t === 'deleteCol' && worlds.some((w) => inner(w.clients[0].grid)._selection.range.start.col === find(w.clients[0].grid, 'Id')?.col)) continue;
        if (last && t !== 'sortAll' && (t !== 'sort' || (sorts && worlds.every((w) => isWhole(w.clients[0].grid))))) await both(act);
        continue;
      }
      // Someone who sees what the other server answered can't choose what is gone
      if (worlds.some((w) => !find(w.clients[0].grid, cell) || (t === 'sortAll' && !find(w.clients[0].grid, 'Id')))) continue;
      // The first or last record is gone in one of them, and a blank row beside it is not: other rows are selected
      if (t === 'sortAll' && worlds.some((w) => !isWhole(w.clients[0].grid)) && new Set(worlds.map((w) => ids(w.clients[0].grid).split(/ +/).sort().join())).size > 1) continue;
      // Around a blank line one of them sorts all that was seen, the other what is there (the cases above)
      if (t === 'sort' && worlds.some((w) => !isWhole(w.clients[0].grid))) continue;
      // A blank row that still waits goes among what is selected here, and out of it by the sort there
      last = t !== 'sortAll' || (slow.clients[0].grid.pendingProposal === null && worlds.every((w) => isWhole(w.clients[0].grid)));
      sorts = t.startsWith('sort');
      sorted ||= sorts;
      await both(on(cell, act));
    }
  }
  await slow.settle();
  await instant.settle();
  for (const w of worlds) log?.(w === slow ? 'slow' : 'instant', 'in the end', w.clients[0].grid);
  converged(slow, INITIAL);
  const { grid } = slow.clients[0];
  expect(stored(grid), 'as with an instant server').toEqual(stored(instant.clients[0].grid));
  if (together || !undoable) return;
  const [end, redoable] = [stored(grid), grid.canRedo];
  await all(slow, 'undo');
  expect(stored(grid), 'all undone').toEqual(start);
  if (redoable) return;
  await all(slow, 'redo');
  expect(stored(grid), 'all redone').toEqual(end);
}

/** FC_REPLAY='[{"who":"ana",…}]' runs one again, and says what is where after each step */
const { FC_REPLAY: replay } = process.env;

describe('whatever is asked for while something waits', () => {
  it.each([
    ['alone', false],
    ['with a co-editor', true],
  ])('comes out as with a server that answers at once (%s)', async (_name, together) => {
    if (replay) {
      return compare(JSON.parse(replay) as Step[], together, (w, what, g) => console.log(`${w.padEnd(8)} ${what.padEnd(10)} ${ids(g)} | ${inner(g)._sheets.map((s) => s.uid.slice(0, 2)).join()} | ${JSON.stringify(inner(g)._selection.range)} | ${said(g)}`));
    }
    await fc.assert(
      fc.asyncProperty(fc.array(step, { minLength: 2, maxLength: 12 }), (steps) => compare(steps, together)),
      { numRuns: Number(process.env.FC_RUNS ?? 40), seed: Number(process.env.FC_SEED ?? 20261224) }
    );
  });
});
