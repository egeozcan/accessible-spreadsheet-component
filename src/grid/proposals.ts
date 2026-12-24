/**
 * The user's sequenced actions in collaborative mode while they wait for the
 * server: what each means to do, and how it follows what co-editors do first.
 */
import type { AddSheetOperation, MoveSheetOperation, Operation, RemoveSheetOperation, RenameSheetOperation, SortOperation } from '../collab/operation-types.js';
import type { CollabStrings } from '../i18n/strings.js';
import type { SortDetail } from '../types.js';
import { type StructureChange, shiftIndex } from '../utils/references.js';
import { type CommandRun, followRun } from './commands.js';
import type { CommandBatch, SheetState } from './state-types.js';

/**
 * A sequenced user action in collaborative mode: what it means to do, so it
 * can be proposed again on the workbook as it is when the server refused it.
 * `stale` marks one that can no longer be made; `at` is what was selected.
 */
export type Intent = { stale?: boolean; at?: string } & (
  | { kind: 'structure'; sheet: number; change: StructureChange; done?: () => void }
  | { kind: 'sort'; sheet: number; spec: Omit<SortDetail, 'source'>; targets: number[]; order: number[]; recompute?: boolean }
  /** `since`: what the newest batch recorded before it is numbered */
  | { kind: 'history'; step: 'undo' | 'redo'; batch: CommandBatch; since: number }
  | { kind: 'sheet'; op: AddSheetOperation | RemoveSheetOperation | RenameSheetOperation | MoveSheetOperation; done?(): void }
  | { kind: 'names'; ops: Operation[] }
  | { kind: 'command'; run: CommandRun }
);

/** What an intent is called in announcements about it. */
export function intentAction(intent: Intent): keyof CollabStrings {
  switch (intent.kind) {
    case 'structure':
      return 'actionStructure';
    case 'sort':
      return 'actionSort';
    case 'history':
      return intent.step === 'undo' ? 'actionUndo' : 'actionRedo';
    case 'sheet':
      return 'actionSheet';
    case 'names':
      return 'actionNames';
    case 'command':
      return intent.run.source === 'undo' ? 'actionUndo' : intent.run.source === 'redo' ? 'actionRedo' : 'actionObject';
  }
}

/**
 * A row/column change the user asked for, moved over one a co-editor made
 * first, as the user meant it: an insertion stays above the same content, a
 * deletion deletes the rows that are left of those it named. Null when it no
 * longer can be made (the rows are gone, or rows were inserted among them).
 */
export function transformStructureChange(mine: StructureChange, over: StructureChange): StructureChange | null {
  if (mine.axis !== over.axis) return { ...mine };
  const overEnd = over.index + over.count;
  if (mine.kind === 'insert') {
    if (over.kind === 'insert') return over.index <= mine.index ? { ...mine, index: mine.index + over.count } : { ...mine };
    if (mine.index >= overEnd) return { ...mine, index: mine.index - over.count };
    if (mine.index > over.index) return { ...mine, index: over.index };
    return { ...mine };
  }
  const end = mine.index + mine.count;
  if (over.kind === 'insert') {
    if (over.index <= mine.index) return { ...mine, index: mine.index + over.count };
    if (over.index >= end) return { ...mine };
    return null;
  }
  const overlap = Math.max(0, Math.min(end, overEnd) - Math.max(mine.index, over.index));
  const count = mine.count - overlap;
  if (count <= 0) return null;
  const index = mine.index < over.index ? mine.index : mine.index >= overEnd ? mine.index - over.count : over.index;
  return { ...mine, index, count };
}

/**
 * An action after a co-editor's row/column change or sort on a sheet: a row
 * change moves with its rows, a sort is computed again, or it can no longer
 * be made (`stale`).
 */
export function moveIntent(intent: Intent, state: Pick<SheetState, 'id' | 'uid'>, over: { change: StructureChange } | { sort: SortOperation }, names: Parameters<typeof followRun>[2]): void {
  if (intent.kind === 'history') {
    if (intent.batch.sheetId === state.id) intent.stale = true;
    return;
  }
  if (intent.kind === 'command') {
    if (!followRun(intent.run, 'change' in over ? { sheet: state.uid, change: over.change } : over.sort, names)) intent.stale = true;
    return;
  }
  if ((intent.kind !== 'structure' && intent.kind !== 'sort') || intent.sheet !== state.id) return;
  if (!('change' in over)) {
    if (intent.kind === 'sort') intent.recompute = true;
    return;
  }
  if (intent.kind === 'structure') {
    const moved = transformStructureChange(intent.change, over.change);
    if (moved) intent.change = moved;
    else intent.stale = true;
    return;
  }
  // A sort: its range follows its rows or columns, and it is computed again
  const { range } = intent.spec;
  const isRow = over.change.axis === 'row';
  const lo = isRow ? range.start.row : range.start.col;
  const hi = isRow ? range.end.row : range.end.col;
  // Ends that were deleted: what is left of the range in between
  let start = shiftIndex(lo, over.change);
  let end = shiftIndex(hi, over.change);
  if (start === null) start = over.change.index;
  if (end === null) end = over.change.index - 1;
  if (end < start) {
    intent.stale = true;
    return;
  }
  intent.spec.range = isRow
    ? { start: { row: start, col: range.start.col }, end: { row: end, col: range.end.col } }
    : { start: { row: range.start.row, col: start }, end: { row: range.end.row, col: end } };
  intent.spec.keys = isRow
    ? intent.spec.keys
    : intent.spec.keys.flatMap((k) => {
        const col = shiftIndex(k.col, over.change);
        return col === null ? [] : [{ ...k, col }];
      });
  if (intent.spec.keys.length === 0) intent.stale = true;
  intent.recompute = true;
}
