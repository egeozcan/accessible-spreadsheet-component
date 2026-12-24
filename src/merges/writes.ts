/** What a paste or fill does to merged cells, and which of them a copy has. */
import type { CellCoord, SelectionRange, SheetMerge } from '../types.js';
import type { Operation } from '../collab/operation-types.js';
import { rangesOverlap, sameRange } from '../objects/collection.js';
import type { Command } from '../objects/command.js';
import { RangeIndex } from '../objects/range-index.js';
import { cellKey, parseKey } from '../types.js';
import { MERGES, type MergeIndex } from './merge.js';

export interface CellValue {
  id: string;
  value: string;
}

/** The merges that have some cells in a range and others outside of it: it can't be written over as a whole. */
export function cutMerge(merges: MergeIndex, range: SelectionRange): SheetMerge | null {
  return merges.intersecting(range).find((m) => !sameRange(intersection(m.range, range), m.range)) ?? null;
}

function intersection(a: SelectionRange, b: SelectionRange): SelectionRange {
  return {
    start: { row: Math.max(a.start.row, b.start.row), col: Math.max(a.start.col, b.start.col) },
    end: { row: Math.min(a.end.row, b.end.row), col: Math.min(a.end.col, b.end.col) },
  };
}

/**
 * Values for cells of a sheet whose merges stay: what is for the cell a
 * merge is shown as goes into its anchor, blanks for the cells it covers are
 * left out. A value that would end up under a merge blocks them all.
 */
export function ontoMerges<T extends CellValue>(merges: MergeIndex, updates: readonly T[]): { updates: T[] } | { blocked: SheetMerge } {
  if (merges.size === 0) return { updates: [...updates] };
  const ids = new Set(updates.map((u) => u.id));
  const out: T[] = [];
  for (const update of updates) {
    const cell = parseKey(update.id);
    const merge = merges.mergeAt(cell);
    const anchor = merge && cellKey(merge.anchor.row, merge.anchor.col);
    if (!merge || anchor === update.id) out.push(update);
    else if (!ids.has(anchor!) && !merges.isCovered(cell)) out.push({ ...update, id: anchor! });
    else if (update.value !== '') return { blocked: { id: merge.id, range: merge.range } };
  }
  return { updates: out };
}

/** The smallest range with some cells. */
export function boundsOf(cells: readonly CellValue[]): SelectionRange | null {
  if (cells.length === 0) return null;
  const start = { ...parseKey(cells[0].id) };
  const end = { ...start };
  for (const { id } of cells) {
    const { row, col } = parseKey(id);
    start.row = Math.min(start.row, row);
    start.col = Math.min(start.col, col);
    end.row = Math.max(end.row, row);
    end.col = Math.max(end.col, col);
  }
  return { start, end };
}

/** Values without those for cells that merged ranges are about to cover. */
export function withoutCovered<T extends CellValue>(updates: readonly T[], ranges: readonly SelectionRange[]): T[] {
  if (ranges.length === 0) return [...updates];
  const index = new RangeIndex([...ranges]);
  return updates.map((u) => {
    if (u.value === '') return u;
    const { row, col } = parseKey(u.id);
    const found = index.at(row, col);
    return found < 0 || (ranges[found].start.row === row && ranges[found].start.col === col) ? u : { ...u, value: '' };
  });
}

/** Merges that were cut with their cells: they leave the sheet they were on, when they are still as they were. */
export interface CutMerges {
  sheet: string;
  merges: readonly SheetMerge[];
}

/**
 * Give an area of a sheet the merges of what is pasted or filled into it, in
 * place of its own. Those over a table are left out, as a table can't have them.
 */
export function placeMerges(
  sheetId: string,
  area: SelectionRange,
  ranges: readonly SelectionRange[],
  newId: () => string,
  cut: CutMerges | null = null
): Command {
  return {
    sheet: sheetId,
    plan(view) {
      const sheet = view.sheet(sheetId);
      if (!sheet) return null;
      const ops: Operation[] = [];
      const gone = new Set<string>();
      const { merges, tables } = sheet.objects();
      const wanted = ranges.filter((r) => !tables.some((t) => rangesOverlap(t.range, r)));
      const kept = new Set<SelectionRange>();
      const remove = (from: string, { id }: SheetMerge) => {
        if (from === sheetId) gone.add(id);
        ops.push({ type: 'removeObject', sheet: from, list: 'merges', id });
      };
      for (const merge of merges) {
        if (!rangesOverlap(merge.range, area)) continue;
        const same = wanted.find((r) => !kept.has(r) && sameRange(r, merge.range));
        if (same) kept.add(same);
        else remove(sheetId, merge);
      }
      for (const merge of cut?.merges ?? []) {
        const now = view.sheet(cut!.sheet)?.objects().merges.find(({ id }) => id === merge.id);
        if (!now || !sameRange(now.range, merge.range)) continue;
        if (cut!.sheet === sheetId && (gone.has(merge.id) || rangesOverlap(merge.range, area))) continue;
        remove(cut!.sheet, merge);
      }
      const added = wanted.filter((r) => !kept.has(r));
      if (merges.length - gone.size + added.length <= MERGES.limit) {
        for (const range of added) ops.push({ type: 'setObject', sheet: sheetId, list: 'merges', object: { id: newId(), range } });
      }
      return ops.length > 0 ? ops : null;
    },
  };
}

/** What a merge is among the cells that are copied. */
export interface CopiedMerge {
  /** Its first copied cell, which gets the content */
  at: CellCoord;
  /** How many of the copied rows and columns it has */
  rows: number;
  cols: number;
  merge: SheetMerge;
}

/** The merges a copy of some rows of a range has: those that are in the range as a whole. */
export function copiedMerges(merges: MergeIndex, range: SelectionRange, rows: readonly number[]): CopiedMerge[] {
  return merges.intersecting(range).flatMap((merge) => {
    const { start, end } = merge.range;
    if (!sameRange(intersection(merge.range, range), merge.range)) return [];
    const inside = rows.filter((row) => row >= start.row && row <= end.row);
    return inside.length > 0 ? [{ at: { row: inside[0], col: start.col }, rows: inside.length, cols: end.col - start.col + 1, merge }] : [];
  });
}

/**
 * The merges of the lines a fill copies from, again on every line it copies
 * them to. `from` and `to` are lines along the fill, `from` being in `to` or
 * (a single line copied onto others) before it.
 */
export function repeatedMerges(
  merges: readonly SelectionRange[],
  from: readonly number[],
  to: readonly number[],
  axis: 'row' | 'col'
): SelectionRange[] {
  const out: SelectionRange[] = [];
  const first = to.indexOf(from[0]);
  for (const { start, end } of merges) {
    const inside = from.flatMap((line, i) => (line >= start[axis] && line <= end[axis] ? [i] : []));
    if (inside.length === 0) continue;
    for (let period = -Math.ceil(first / from.length); first + period * from.length < to.length; period++) {
      if (period === 0) continue;
      const base = first + period * from.length;
      const [a, b] = [to[base + inside[0]], to[base + inside[inside.length - 1]]];
      // Without room for all of it at the end of the fill, it isn't merged there
      if (a === undefined || b === undefined || (a === b && (axis === 'row' ? start.col === end.col : start.row === end.row))) continue;
      out.push({ start: { ...start, [axis]: a }, end: { ...end, [axis]: b } });
    }
  }
  return out;
}
