/** Merging and unmerging cells, as commands. */
import type { SelectionRange, SheetMerge } from '../types.js';
import type { CellWrite, Operation } from '../collab/operation-types.js';
import { moveRange, rangesOverlap } from '../objects/collection.js';
import type { Command, SheetView, WorkbookView } from '../objects/command.js';
import { formatWithoutBorders } from '../utils/cells.js';
import { MERGES, MergeIndex, isSingleCell } from './merge.js';

export interface MergeOptions {
  /** Center the text of the merged cells */
  center?: boolean;
  /** Merge the cells of each row, instead of all of them into one */
  across?: boolean;
}

/** Why cells can't be merged. */
export type MergeProblem = 'outside' | 'single' | 'table' | 'tooMany';

/** The ranges that become one cell each: the range, or its rows, with the merges they would cut. */
function mergedRanges(sheet: SheetView, range: SelectionRange, across = false): SelectionRange[] {
  const grown = new MergeIndex(sheet.objects().merges, sheet).growRange(range);
  if (!across) return [grown];
  const { start, end } = grown;
  return Array.from({ length: end.row - start.row + 1 }, (_, i) => ({
    start: { row: start.row + i, col: start.col },
    end: { row: start.row + i, col: end.col },
  }));
}

/** The merges of a sheet that have cells of a range, those not in effect too: none may come back when others go. */
function mergesIn(sheet: SheetView, range: SelectionRange): SheetMerge[] {
  return sheet.objects().merges.filter((m) => rangesOverlap(m.range, range));
}

function bounds(ranges: readonly SelectionRange[]): SelectionRange {
  return { start: ranges[0].start, end: ranges[ranges.length - 1].end };
}

/** What stands in the way of merging the cells of a range, or null. */
export function mergeProblem(view: WorkbookView, sheetId: string, range: SelectionRange, { across }: MergeOptions = {}): MergeProblem | null {
  const sheet = view.sheet(sheetId);
  if (!sheet || range.end.row >= sheet.rows || range.end.col >= sheet.cols) return 'outside';
  if (across && range.end.row - range.start.row >= MERGES.limit) return 'tooMany';
  const ranges = mergedRanges(sheet, range, across);
  if (isSingleCell(ranges[0])) return 'single';
  const all = bounds(ranges);
  if (sheet.objects().tables.some((t) => rangesOverlap(t.range, all))) return 'table';
  if (sheet.objects().merges.length - mergesIn(sheet, all).length + ranges.length > MERGES.limit) return 'tooMany';
  return null;
}

/** The cells of a range that have a value, row by row. */
function filled(sheet: SheetView, range: SelectionRange) {
  return sheet.cellsIn(range).filter(({ cell }) => cell.rawValue !== '');
}

/** How many values merging clears: all but the first of each merge. */
export function valuesLost(view: WorkbookView, sheetId: string, range: SelectionRange, { across }: MergeOptions = {}): number {
  const sheet = view.sheet(sheetId);
  if (!sheet || mergeProblem(view, sheetId, range, { across })) return 0;
  return mergedRanges(sheet, range, across).reduce((lost, r) => lost + Math.max(0, filled(sheet, r).length - 1), 0);
}

/**
 * Merge the cells of a range, in place of the merges it has or cuts. The
 * first value (row by row) is kept: when it isn't in the top left cell it
 * moves there, as in Excel, and the others are cleared.
 */
export function mergeCells(sheetId: string, range: SelectionRange, options: MergeOptions, newId: () => string): Command {
  return {
    sheet: sheetId,
    plan(view) {
      const sheet = view.sheet(sheetId);
      if (!sheet || mergeProblem(view, sheetId, range, options)) return null;
      const ranges = mergedRanges(sheet, range, options.across);
      const ops: Operation[] = mergesIn(sheet, bounds(ranges)).map(({ id }) => ({ type: 'removeObject', sheet: sheetId, list: 'merges', id }));
      const cells: CellWrite[] = [];
      for (const r of ranges) {
        ops.push({ type: 'setObject', sheet: sheetId, list: 'merges', object: { id: newId(), range: r } });
        cells.push(...mergeWrites(sheet, r, options.center));
      }
      return cells.length > 0 ? [...ops, { type: 'setCells', sheet: sheetId, cells }] : ops;
    },
    follow(sheet, change) {
      if (sheet !== sheetId) return this;
      const moved = moveRange(range, change);
      return moved && mergeCells(sheetId, moved, options, newId);
    },
  };
}

function mergeWrites(sheet: SheetView, range: SelectionRange, center = false): CellWrite[] {
  const anchor = `${range.start.row}:${range.start.col}`;
  const [first, ...rest] = filled(sheet, range);
  const cells: CellWrite[] = [];
  const write: CellWrite = { key: anchor };
  let format = formatWithoutBorders(sheet.cell(anchor)?.format);
  if (first && first.key !== anchor) {
    write.value = first.cell.rawValue;
    const own = formatWithoutBorders(first.cell.format);
    if (own) write.format = format = { ...own };
    rest.push(first);
  }
  if (center && format?.textAlign !== 'center') write.format = { ...format, textAlign: 'center' };
  if (write.value !== undefined || write.format) cells.push(write);
  for (const { key } of rest) cells.push({ key, value: '' });
  return cells;
}

/** Take the merges out of a range: those with cells in it become plain cells. */
export function unmergeCells(sheetId: string, range: SelectionRange): Command {
  return {
    sheet: sheetId,
    plan(view) {
      const sheet = view.sheet(sheetId);
      const merges = sheet ? mergesIn(sheet, range) : [];
      return merges.length > 0 ? merges.map(({ id }) => ({ type: 'removeObject', sheet: sheetId, list: 'merges', id })) : null;
    },
    follow(sheet, change) {
      if (sheet !== sheetId) return this;
      const moved = moveRange(range, change);
      return moved && unmergeCells(sheetId, moved);
    },
  };
}
