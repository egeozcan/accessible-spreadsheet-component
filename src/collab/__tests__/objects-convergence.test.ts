// @vitest-environment node
/**
 * Co-editing of borders, row heights, hidden lines, merges, validation,
 * comments and slicers without a grid (`JsonGrid`): random interleavings,
 * and the cases that are easy to get wrong. The same for the component is
 * `convergence.test.ts`.
 *
 * `FC_SEED` / `FC_RUNS` reproduce or widen a run.
 */
import { describe, expect, it } from 'vitest';
import fc from 'fast-check';
import { type SelectionRange, refToCoord } from '../../types.js';
import { type Workbook, type WorkbookSheet, parseWorkbook } from '../../engine/workbook.js';
import { addComment, removeComment, replyToComment, resolveThread } from '../../comments/commands.js';
import { mergeCells, unmergeCells } from '../../merges/commands.js';
import { effectiveMerges } from '../../merges/merge.js';
import { workbookView } from '../../objects/__tests__/view.js';
import { addSlicer, changeSlicer, removeSlicer } from '../../slicers/commands.js';
import { convertToRange, createTable } from '../../tables/commands.js';
import { addLines, removeLines } from '../../utils/line-ranges.js';
import { removeValidation, setValidation } from '../../validation/commands.js';
import { applyOperations } from '../apply.js';
import type { Operation, SortOperation } from '../operations.js';
import { type JsonWorld, jsonWorld } from './json-grid.js';

declare const process: { env: Record<string, string | undefined> };

const at = (ref: string): SelectionRange => {
  const [a, b = a] = ref.split(':');
  return { start: refToCoord(a), end: refToCoord(b) };
};
const thin = { bottom: { style: 'thin' as const } };
const note = (id: string) => ({ id, author: { name: 'x' }, text: id, at: '2026-01-05T10:00:00Z' });

const INITIAL: Workbook = {
  format: 'y11n-workbook',
  version: 3,
  sheets: [
    {
      id: 'm',
      name: 'Main',
      rows: 12,
      cols: 6,
      cells: {
        '0:0': { rawValue: 'Item' },
        '1:0': { rawValue: 'c', format: { borders: { top: { style: 'thick' } } } },
        '2:0': { rawValue: 'a' },
        '3:0': { rawValue: 'b' },
        '4:1': { rawValue: '=SUM(A1:B3)' },
        '6:3': { rawValue: 'City' },
        '6:4': { rawValue: 'Sold' },
        '7:3': { rawValue: 'Bursa' },
      },
      tables: [
        { id: 't', name: 'Towns', range: at('D7:E8'), totalsRow: false, style: { name: 'blue', bandedRows: true, bandedColumns: false, firstColumn: false, lastColumn: false } },
      ],
      merges: [{ id: 'm0', range: at('B10:C11') }],
      validations: [{ id: 'v0', ranges: [at('B1:B12')], type: 'custom', formula1: '=B1>0' }],
      comments: [{ ...note('c0'), cell: { row: 2, col: 0 } }],
      slicers: [{ id: 's0', source: { table: 't' }, field: '=Towns[City]', anchor: { row: 0, col: 3, dx: 0, dy: 0, width: 200, height: 200 }, columns: 1, sort: 'ascending' }],
    },
  ],
};

const sheetOf = (wb: Workbook): WorkbookSheet => wb.sheets[0];

/** Sort A2:C5 by its first column, as the grid proposes it: with the merges in the way it does nothing. */
function sort(descending = false): (wb: Workbook) => Operation[] | null {
  return (wb) => {
    const sheet = sheetOf(wb);
    if (sheet.rows < 5 || sheet.cols < 3) return null;
    const targets = [1, 2, 3, 4];
    const value = (row: number) => sheet.cells[`${row}:0`]?.rawValue ?? '';
    const order = [...targets].sort((a, b) => (value(a) < value(b) ? -1 : value(a) > value(b) ? 1 : a - b));
    if (descending) order.reverse();
    if (order.every((row, i) => row === targets[i])) return null;
    const op: SortOperation = {
      type: 'sort',
      sheet: 'm',
      range: at('A2:C5'),
      keys: [{ col: 0, direction: descending ? 'descending' : 'ascending' }],
      hasHeader: false,
      targets,
      order,
    };
    return [op];
  };
}

const structure = (axis: 'row' | 'col', kind: 'insert' | 'delete', index: number) => (wb: Workbook): Operation[] | null => {
  const { rows, cols } = sheetOf(wb);
  const size = axis === 'row' ? rows : cols;
  return index >= size || (kind === 'delete' && size < 4) ? null : [{ type: 'structure', sheet: 'm', axis, kind, index, count: 1 }];
};

const planned = (command: (wb: Workbook) => { plan(view: ReturnType<typeof workbookView>): Operation[] | null } | null) => (wb: Workbook) =>
  command(wb)?.plan(workbookView(wb)) ?? null;

type Action =
  | { t: 'edit' | 'bold' | 'border' | 'comment' | 'height'; c: number; row: number; col: number }
  | { t: 'hide' | 'show'; c: number; axis: 'row' | 'col'; line: number }
  | { t: 'merge' | 'across' | 'unmerge' | 'validate' | 'clear'; c: number; range: SelectionRange }
  | { t: 'rows' | 'cols'; c: number; kind: 'insert' | 'delete'; line: number }
  | { t: 'reply' | 'resolve' | 'uncomment' | 'slicer' | 'columns' | 'unslice' | 'sort' | 'size' | 'table' | 'undo' | 'redo' | 'deny' | 'stale' | 'resync' | 'deliver' | 'process'; c: number; n: number };

const c = fc.nat(2);
const range = fc
  .tuple(fc.nat(9), fc.nat(4), fc.nat(2), fc.nat(1))
  .map(([row, col, h, w]): SelectionRange => ({ start: { row, col }, end: { row: row + h, col: col + w } }));
const pick = <T extends string>(...t: T[]) => fc.constantFrom(...t);
const action: fc.Arbitrary<Action> = fc.oneof(
  { weight: 6, arbitrary: fc.record({ t: pick('edit', 'bold', 'border', 'comment', 'height'), c, row: fc.nat(9), col: fc.nat(4) }) },
  { weight: 3, arbitrary: fc.record({ t: pick('hide', 'show'), c, axis: pick('row', 'col'), line: fc.nat(4) }) },
  { weight: 5, arbitrary: fc.record({ t: pick('merge', 'across', 'unmerge', 'validate', 'clear'), c, range }) },
  { weight: 2, arbitrary: fc.record({ t: pick('rows', 'cols'), c, kind: pick('insert', 'delete'), line: fc.nat(8) }) },
  { weight: 5, arbitrary: fc.record({ t: pick('reply', 'resolve', 'uncomment', 'slicer', 'columns', 'unslice', 'size', 'table'), c, n: fc.nat(5) }) },
  { weight: 2, arbitrary: fc.record({ t: pick('sort'), c, n: fc.nat(1) }) },
  { weight: 4, arbitrary: fc.record({ t: pick('undo', 'redo'), c, n: fc.nat(1) }) },
  { weight: 8, arbitrary: fc.record({ t: pick('deliver', 'process'), c, n: fc.integer({ min: 1, max: 3 }) }) },
  { weight: 1, arbitrary: fc.record({ t: pick('deny', 'stale', 'resync'), c, n: fc.nat(1) }) }
);

function act(w: JsonWorld, a: Action, newId: () => string): void {
  const { grid, connection } = w.clients[a.c];
  const wb = grid.workbook;
  const sheet = sheetOf(wb);
  const inside = (row: number, col: number) => row < sheet.rows && col < sheet.cols;
  const some = <T>(list: readonly T[] | undefined, n: number): T | undefined => list?.[n % (list.length || 1)];
  switch (a.t) {
    case 'edit':
    case 'bold':
    case 'border': {
      if (!inside(a.row, a.col)) return;
      const key = `${a.row}:${a.col}`;
      const cell = a.t === 'edit' ? { key, value: newId() } : a.t === 'bold' ? { key, format: { bold: true } } : { key, borders: thin };
      return void grid.change([{ type: 'setCells', sheet: 'm', cells: [cell] }]);
    }
    case 'height':
      return void (inside(a.row, 0) && grid.change([{ type: 'setRowHeights', sheet: 'm', rows: [{ row: a.row, height: 20 + a.col }] }]));
    case 'comment':
      return void grid.command(addComment('m', { row: a.row, col: a.col }, note(newId())));
    case 'hide':
    case 'show': {
      const was = (a.axis === 'row' ? sheet.hiddenRows : sheet.hiddenCols) ?? [];
      const line = [[a.line, a.line]] as [number, number][];
      const ranges = a.t === 'hide' ? addLines(was, line) : removeLines(was, line);
      // The last line of an axis can't be hidden
      const count = a.axis === 'row' ? sheet.rows : sheet.cols;
      if (a.line >= count || ranges.reduce((n, [from, to]) => n + to - from + 1, 0) >= count) return;
      return void grid.change([{ type: 'setHidden', sheet: 'm', axis: a.axis, ranges: [...ranges] }]);
    }
    case 'merge':
    case 'across':
      return void grid.command(mergeCells('m', a.range, { across: a.t === 'across', center: true }, newId));
    case 'unmerge':
      return void grid.command(unmergeCells('m', a.range));
    case 'validate':
      return void grid.command(setValidation(workbookView(wb), 'm', { id: newId(), ranges: [a.range], type: 'custom', formula1: '=A1>1' }));
    case 'clear':
      return void grid.command(removeValidation('m', a.range));
    case 'rows':
    case 'cols':
      return grid.propose(structure(a.t === 'rows' ? 'row' : 'col', a.kind, a.line));
    case 'reply':
    case 'resolve':
    case 'uncomment': {
      const comment = some(sheet.comments, a.n);
      if (!comment) return;
      const command =
        a.t === 'reply' ? replyToComment('m', comment.id, note(newId())) : a.t === 'uncomment' ? removeComment('m', comment.id) : resolveThread('m', comment.parent ?? comment.id, !comment.resolved);
      return void grid.command(command);
    }
    case 'slicer':
      return void grid.command(addSlicer(workbookView(wb), 'm', { ...sheetOf(INITIAL).slicers![0], id: newId() }));
    case 'columns':
    case 'unslice': {
      const slicer = some(sheet.slicers, a.n);
      if (!slicer) return;
      return void grid.command(a.t === 'unslice' ? removeSlicer('m', slicer.id) : changeSlicer('m', slicer.id, (s) => ({ ...s, columns: a.n + 1 })));
    }
    case 'size':
      return void grid.change([{ type: 'setDefaultSizes', sheet: 'm', ...(a.n % 2 ? { rowHeight: 20 + a.n } : { colWidth: 80 + a.n }) }]);
    case 'table': {
      const table = sheet.tables?.[0];
      if (table) return grid.propose(planned(() => convertToRange('m', table.id)));
      const { tables } = sheetOf(INITIAL);
      return grid.propose(planned(() => createTable('m', tables![0])));
    }
    case 'sort':
      return grid.propose(sort(a.n === 1));
    case 'undo':
      return grid.undo();
    case 'redo':
      return grid.redo();
    case 'deny':
    case 'stale':
      return w.sequencer.rejectNext(a.t === 'deny' ? 'DENIED' : 'STALE_BASE', connection.connectionId);
    case 'resync':
      return w.sequencer.requestResync(connection.connectionId);
    case 'deliver':
      return void connection.deliver(a.n);
    case 'process':
      return void w.sequencer.process(a.n);
  }
}

function check(w: JsonWorld): Workbook {
  w.settle();
  const log = w.sequencer.log.map((t) => ({ id: `seq:${t.seq}`, ops: t.ops, sequenced: t.sequenced, source: 'remote' as const, applied: true }));
  const expected = applyOperations(INITIAL, log);
  for (const client of w.clients) expect(client.grid.workbook, client.name).toEqual(expected);
  // What they agree on can be stored and read again
  expect(parseWorkbook(JSON.parse(JSON.stringify(expected)))).toEqual(expected);
  return expected;
}

describe('co-editing what is on a sheet', () => {
  it('ends with the same workbook everywhere, the log replayed', () => {
    fc.assert(
      fc.property(fc.array(action, { minLength: 5, maxLength: 50 }), (actions) => {
        const w = jsonWorld(INITIAL, ['Ana', 'Bo', 'Cy']);
        let n = 0;
        for (const a of actions) act(w, a, () => `x${++n}`);
        check(w);
      }),
      { seed: Number(process.env.FC_SEED ?? 20261130), numRuns: Number(process.env.FC_RUNS ?? 1000) }
    );
  }, 600_000);

  const two = () => {
    const w = jsonWorld(INITIAL, ['Ana', 'Bo']);
    return { w, ana: w.clients[0].grid, bo: w.clients[1].grid };
  };
  let ids = 0;
  const id = () => `k${++ids}`;

  it('two merges over each other: the earlier id is in effect, and the other when it goes', () => {
    const { w, ana, bo } = two();
    ana.command(mergeCells('m', at('E1:F2'), {}, () => 'x1'));
    bo.command(mergeCells('m', at('F2:F3'), {}, () => 'x2'));
    const ids = (wb: Workbook) => effectiveMerges(sheetOf(wb).merges ?? []).map((m) => m.id);
    const both = check(w);
    expect(sheetOf(both).merges).toHaveLength(3);
    expect(ids(both)).toEqual(['m0', 'x1']);
    ana.undo();
    expect(ids(check(w))).toEqual(['m0', 'x2']);
  });

  it('a table removed and brought back under its slicer', () => {
    const { w, ana, bo } = two();
    ana.propose(planned(() => convertToRange('m', 't')));
    bo.command(changeSlicer('m', 's0', (s) => ({ ...s, columns: 3 })));
    const without = sheetOf(check(w));
    expect(without.tables).toBeUndefined();
    expect(without.slicers![0]).toMatchObject({ source: { table: 't' }, field: '=Towns[City]', columns: 3 });
    ana.propose(planned(() => createTable('m', sheetOf(INITIAL).tables![0])));
    expect(sheetOf(check(w)).slicers).toEqual(without.slicers);
  });

  it('two replies at once are both in the thread', () => {
    const { w, ana, bo } = two();
    ana.command(replyToComment('m', 'c0', note('r1')));
    bo.command(replyToComment('m', 'c0', note('r2')));
    expect(sheetOf(check(w)).comments!.map((x) => [x.id, x.parent])).toEqual([['c0', undefined], ['r1', 'c0'], ['r2', 'c0']]);
  });

  it('a reply to a thread deleted meanwhile is still there', () => {
    const { w, ana, bo } = two();
    ana.command(removeComment('m', 'c0'));
    bo.command(replyToComment('m', 'c0', note('r1')));
    expect(sheetOf(check(w)).comments!.map((x) => x.id)).toEqual(['r1']);
  });

  it('a rule carved while its range moves', () => {
    const { w, ana, bo } = two();
    ana.propose(structure('row', 'insert', 0));
    bo.command(setValidation(workbookView(bo.workbook), 'm', { id: 'v1', ranges: [at('B4:B6')], type: 'whole', formula1: '=1', formula2: '=9' }));
    expect(sheetOf(check(w)).validations!.map((v) => v.ranges)).toEqual([[at('B2:B4'), at('B8:B13')], [at('B5:B7')]]);
  });

  it('a border stays in its place and a comment follows its row when a co-editor sorts', () => {
    const { w, ana, bo } = two();
    ana.propose(sort());
    bo.change([{ type: 'setCells', sheet: 'm', cells: [{ key: '1:0', borders: thin, format: { bold: true } }] }]);
    bo.command(addComment('m', { row: 1, col: 0 }, note(id())));
    const { cells, comments } = sheetOf(check(w));
    // a, b, c with c from row 2 to row 4 (the blank row 5 stays last)
    const row = Object.keys(cells).find((key) => cells[key].rawValue === 'c')!;
    expect(row).not.toBe('1:0');
    expect(cells[row].format).toEqual({ bold: true });
    expect(cells['1:0'].format).toEqual({ borders: thin });
    expect(comments!.map((x) => `${x.cell.row}:${x.cell.col}`)).toContain(row);
  });

  it('a change refused after a reload puts back what the snapshot had, not what was there before', () => {
    const { w, ana, bo } = two();
    ana.command(removeComment('m', 'c0'));
    bo.change([{ type: 'setHidden', sheet: 'm', axis: 'row', ranges: [[0, 0]] }]);
    bo.command(resolveThread('m', 'c0', true));
    w.sequencer.process();
    w.clients[1].session.receive({ type: 'resync' });
    w.clients[1].session.resync(w.sequencer.snapshot());
    w.sequencer.process();
    w.sequencer.rejectNext('DENIED', w.clients[1].connection.connectionId);
    expect(sheetOf(check(w)).comments).toBeUndefined();
  });

  it('a second change to a cell refused after a reload puts back what a co-editor wrote after the first', () => {
    const { w, ana, bo } = two();
    const write = (value: string) => [{ type: 'setCells' as const, sheet: 'm', cells: [{ key: '1:0', value }] }];
    bo.change(write('first'));
    w.sequencer.requestResync(w.clients[1].connection.connectionId);
    w.sequencer.process();
    bo.change(write('second'));
    w.sequencer.rejectNext('DENIED', w.clients[1].connection.connectionId);
    ana.change(write('hers'));
    expect(sheetOf(check(w)).cells['1:0'].rawValue).toBe('hers');
  });

  it('rows hidden by someone else stay hidden when one undoes hiding', () => {
    const { w, ana, bo } = two();
    ana.change([{ type: 'setHidden', sheet: 'm', axis: 'row', ranges: [[2, 3]] }]);
    check(w);
    bo.change([{ type: 'setHidden', sheet: 'm', axis: 'row', ranges: [[2, 3], [7, 7]] }]);
    check(w);
    ana.undo();
    expect(sheetOf(check(w)).hiddenRows).toEqual([[7, 7]]);
    ana.redo();
    expect(sheetOf(check(w)).hiddenRows).toEqual([[2, 3], [7, 7]]);
  });
});
