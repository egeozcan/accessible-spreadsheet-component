// @vitest-environment node
import { describe, expect, it } from 'vitest';
import type { LwwOperation } from '../../collab/operation-types.js';
import { oneSheet, run, workbookView } from '../../objects/__tests__/view.js';
import type { WorkbookSheet } from '../../engine/workbook.js';
import { changeHidden, lineSize, setDefaultSizes, setEverySize, setRowHeights } from '../../lines/commands.js';
import { type LineOperation, type SheetLines, fittedLines, lineChanges, movedLines, restoreLines, storedLines, writtenLines } from '../sheet-lines.js';
import type { StructureBatch } from '../state-types.js';

const SIZE = { rows: 20, cols: 10 };
const STORED = { rowHeights: { '2': 40, '6': 50 }, hiddenRows: [[3, 4], [8, 9]], hiddenCols: [[1, 1]], defaultRowHeight: 30 } satisfies Partial<WorkbookSheet>;
const LINES = storedLines(oneSheet(STORED).sheets[0]);
const heights = (lines: Partial<SheetLines>) => lines.rowHeights && Object.fromEntries(lines.rowHeights);

/** What an operation changes, and why it was skipped. */
function written(op: LineOperation, lines = LINES): { next: Partial<SheetLines>; skipped: string[] } {
  const skipped: string[] = [];
  return { next: writtenLines(lines, op, SIZE, (_op, why) => skipped.push(why)), skipped };
}

describe('what an operation writes', () => {
  it('is only what differs', () => {
    const { next, skipped } = written({ type: 'setRowHeights', sheet: 's', rows: [{ row: 2, height: null }, { row: 6, height: 50 }, { row: 7, height: 60 }, { row: 20, height: 5 }] });
    expect(heights(next)).toEqual({ 6: 50, 7: 60 });
    expect(skipped).toEqual(['row 20 is outside the sheet']);
    expect(heights(LINES)).toEqual({ 2: 40, 6: 50 });
    expect(written({ type: 'setRowHeights', sheet: 's', rows: [{ row: 2, height: 40 }] }).next).toEqual({});
    expect(written({ type: 'setHidden', sheet: 's', axis: 'row', ranges: [[3, 4], [8, 9]] }).next).toEqual({});
    expect(written({ type: 'setHidden', sheet: 's', axis: 'col', ranges: [[8, 30]] }).next).toEqual({ hiddenCols: [[8, 9]] });
    expect(written({ type: 'setDefaultSizes', sheet: 's', rowHeight: 30, colWidth: 80 }).next).toEqual({ defaultColWidth: 80 });
  });
});

describe('a sheet that gets smaller', () => {
  it('loses what is past its end', () => {
    const next = fittedLines(LINES, { rows: 5, cols: 1 });
    expect(heights(next)).toEqual({ 2: 40 });
    expect(next).toMatchObject({ hiddenRows: [[3, 4]], hiddenCols: [] });
    expect(fittedLines(LINES, SIZE)).toEqual({});
  });
});

describe('deleted rows that come back', () => {
  const change = { axis: 'row', kind: 'delete', index: 2, count: 3 } as const;
  const back = { ...change, kind: 'insert' } as const;
  const recorded = { change, ...movedLines(LINES, change, SIZE.rows) } as unknown as StructureBatch;

  /** The lines after the deletion, changed by someone else and undone. */
  const undone = (between: (lines: SheetLines) => Partial<SheetLines>): { lines: Partial<SheetLines>; ops: LwwOperation[] } => {
    const deleted: SheetLines = { ...LINES, rowHeights: recorded.rowHeights!.after, hiddenRows: recorded.hidden!.after };
    const now = { ...deleted, ...between(deleted) };
    const fresh = { change: back, ...movedLines(now, back, SIZE.rows) } as unknown as StructureBatch;
    const ops = restoreLines(now, fresh, recorded, 's');
    return { lines: { rowHeights: fresh.rowHeights?.after ?? now.rowHeights, hiddenRows: fresh.hidden?.after ?? now.hiddenRows }, ops };
  };

  it('are as high and as hidden as they were', () => {
    const { lines, ops } = undone(() => ({}));
    expect(heights(lines)).toEqual({ 2: 40, 6: 50 });
    expect(lines.hiddenRows).toEqual(LINES.hiddenRows);
    expect(ops).toEqual([
      { type: 'setRowHeights', sheet: 's', rows: [{ row: 2, height: 40 }] },
      { type: 'setHidden', sheet: 's', axis: 'row', ranges: [[3, 4], [8, 9]] },
    ]);
  });

  it('leave the others as someone made them since', () => {
    const { lines } = undone(() => ({ rowHeights: new Map([[3, 70]]), hiddenRows: [[0, 0]] }));
    expect(heights(lines)).toEqual({ 2: 40, 6: 70 });
    expect(lines.hiddenRows).toEqual([[0, 0], [3, 4]]);
  });

  it('need nothing when none of them was special', () => {
    const plain = { ...recorded, rowHeights: undefined, hidden: undefined } as StructureBatch;
    expect(restoreLines(storedLines(oneSheet().sheets[0]), { change: back } as unknown as StructureBatch, plain, 's')).toEqual([]);
  });
});

describe('what events say', () => {
  it('names each row that changed, and the default sizes', () => {
    const after: SheetLines = { ...LINES, rowHeights: new Map([[6, 55], [1, 20]]), defaultRowHeight: null, defaultColWidth: 80, hiddenCols: [] };
    expect(lineChanges(LINES, after, { width: 100, height: 28 }, 'remote')).toEqual({
      rows: { rows: [{ row: 1, height: 20 }, { row: 2, height: null }, { row: 6, height: 55 }], defaultHeight: 28, source: 'remote' },
      columns: { columns: [], defaultWidth: 80, source: 'remote' },
      visibility: [{ axis: 'col', hidden: [], source: 'remote' }],
    });
    expect(lineChanges(LINES, LINES, { width: 100, height: 28 }, 'user')).toEqual({ visibility: [] });
  });
});

describe('commands', () => {
  const book = oneSheet({ ...STORED, colWidths: { '1': 80 } });
  const sheet = (command: Parameters<typeof run>[1]) => run(book, command).sheets[0];

  it('keep sizes within what a line can have', () => {
    expect([lineSize('row', 3), lineSize('row', 33.4), lineSize('row', 9000), lineSize('col', 3), lineSize('col', 5000)]).toEqual([12, 33, 2000, 20, 2000]);
  });

  it('write what differs, and nothing when nothing does', () => {
    expect(sheet(setRowHeights('s', [{ row: 2, height: null }, { row: 6, height: 50 }])).rowHeights).toEqual({ '6': 50 });
    expect(sheet(changeHidden('s', 'row', 'hide', [[5, 7]])).hiddenRows).toEqual([[3, 9]]);
    expect(sheet(changeHidden('s', 'row', 'unhide', [[4, 8]])).hiddenRows).toEqual([[3, 3], [9, 9]]);
    expect(sheet(setDefaultSizes('s', { rowHeight: null, colWidth: 70 }))).toMatchObject({ defaultColWidth: 70 });
    const nothing = [setRowHeights('s', [{ row: 6, height: 50 }]), changeHidden('s', 'col', 'hide', [[1, 1]]), setDefaultSizes('s', { rowHeight: 30 }), setRowHeights('gone', [{ row: 1, height: 9 }])];
    for (const command of nothing) expect(command.plan(workbookView(book))).toBeNull();
  });

  it('give every line one size: the default, with none of its own left', () => {
    const rows = sheet(setEverySize('s', 'row', 44));
    expect([rows.defaultRowHeight, rows.rowHeights]).toEqual([44, undefined]);
    const cols = sheet(setEverySize('s', 'col', 44));
    expect([cols.defaultColWidth, cols.colWidths, cols.rowHeights]).toEqual([44, undefined, STORED.rowHeights]);
  });
});
