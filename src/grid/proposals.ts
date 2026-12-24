/**
 * The user's sequenced actions in collaborative mode while they wait for the
 * server: what each means to do, and how it follows what co-editors do first.
 */
import type { AddSheetOperation, MoveSheetOperation, Operation, RemoveSheetOperation, RenameSheetOperation, SortOperation } from '../collab/operation-types.js';
import type { CollabStrings } from '../i18n/strings.js';
import type { SortDetail } from '../types.js';
import { type StructureChange, shiftIndex } from '../utils/references.js';
import { validateSheetName } from '../utils/sheet-names.js';
import { type CommandRun, followRun } from './commands.js';
import type { CellDelta, CommandBatch, SheetState } from './state-types.js';

/**
 * A sequenced user action in collaborative mode: what it means to do, so it
 * can be proposed again on the workbook as it is when the server refused it.
 * `stale` marks one that can no longer be made; `at` is what was selected;
 * `n` its number among the recorded batches (`CommandBatch.n`).
 */
export type Intent = { stale?: boolean; at?: string; n?: number } & (
  | { kind: 'structure'; sheet: number; change: StructureChange; done?: () => void }
  | { kind: 'sort'; sheet: number; spec: Omit<SortDetail, 'source'>; targets: number[]; order: number[]; recompute?: boolean }
  /** Undo or redo of a row or column change or a sort, which stays recorded until it is confirmed */
  | { kind: 'history'; step: 'undo' | 'redo'; batch: CommandBatch }
  /** An undo or redo asked for while something waited: what it is for is known when its turn comes */
  | { kind: 'step'; step: 'undo' | 'redo' }
  | { kind: 'sheet'; op: AddSheetOperation | RemoveSheetOperation | RenameSheetOperation | MoveSheetOperation; done?(): void }
  | { kind: 'names'; ops: Operation[] }
  | { kind: 'command'; run: CommandRun }
);

/** An intent sent to the server: the operations sent, and what was written here since. */
export interface Proposal {
  id: string;
  intent: Intent;
  ops: Operation[];
  newer: Operation[];
}

/** Everything that waits, in the order it is made. */
export function waitingIntents(proposal: Proposal | null, queue: readonly Intent[]): Intent[] {
  return proposal ? [proposal.intent, ...queue] : [...queue];
}

/** How many changes there are to undo and redo after what waits is made. */
export function stepsAfter(undone: readonly CommandBatch[], toRedo: readonly CommandBatch[], waiting: readonly Intent[]): { undo: number; redo: number } {
  let undo = undone.length;
  // Their numbers: a change can't be redone once another was asked for after it
  let redo = toRedo.map((b) => b.n!);
  for (const intent of waiting) {
    const step = 'step' in intent ? intent.step : intent.kind === 'command' && intent.run.batch ? intent.run.source : null;
    if (step === 'undo') {
      undo--;
      redo.push(0);
    } else if (step === 'redo') {
      undo++;
      // Not one that was undone since; its own is gone when something was written since
      const own = redo.map((n) => n <= intent.n!).lastIndexOf(true);
      if (own >= 0) redo.splice(own, 1);
    } else if (intent.kind !== 'sheet' && intent.kind !== 'names') {
      undo++;
      redo = intent.kind === 'command' ? [] : redo.filter((n) => n > intent.n!);
    }
  }
  return { undo, redo: redo.length };
}

/** Undo and redo, the next step of each last. */
export interface History {
  undo: CommandBatch[];
  redo: CommandBatch[];
}

/** Moves a batch over a change of rows, columns or order; null when nothing is left of it. */
type Move = (batch: CommandBatch) => CommandBatch | null;

/**
 * The history with a row or column change or a sort that waited for the
 * server, now made. What the user wrote in cells meanwhile comes after it, as
 * it was asked for: it is undone first, and has moved with its cells
 * (`move`). That holds only when all of it can be moved without a loss.
 * Where the change deleted a cell or a reference that was written meanwhile,
 * and for anything but cells, whose undo depends on more than what it holds,
 * the history is in the order things were made here, so that the change is
 * undone first and brings back what the others were made on.
 *
 * @param made - The change, the last one recorded in `undo`
 * @param back - Moves a batch over the opposite of the change
 */
export function inTurn({ undo, redo }: History, made: CommandBatch, move: Move, back: Move): History {
  if (undo[undo.length - 1] !== made) return { undo, redo };
  const later = (b: CommandBatch) => b.n! > made.n!;
  const earlier = undo.slice(0, -1);
  // Only those right before it: one further down was made on other rows, with a change on top that brings them back
  let first = earlier.length;
  while (first > 0 && later(earlier[first - 1])) first--;
  const moveAll = (batches: CommandBatch[]) => {
    const moved = batches.map((b) => {
      const to = isCells(b) ? move(b) : null;
      return to && isSame(b, back(to)) ? to : null;
    });
    return moved.includes(null) ? null : (moved as CommandBatch[]);
  };
  const undoNow = moveAll(earlier.slice(first));
  const redoNow = moveAll(redo.filter(later));
  const redoBefore = redo.filter((b) => !later(b));
  if (!undoNow || !redoNow) return { undo, redo: redoBefore };
  return { undo: [...earlier.slice(0, first), made, ...undoNow], redo: [...redoBefore, ...redoNow] };
}

/** Whether a batch has nothing but values and formats of cells. */
function isCells({ structure, sort, widths, conditional, filter, commands }: CommandBatch): boolean {
  return !(structure || sort || widths || conditional || filter || commands);
}

/** Whether a batch that was moved there and back writes what it did before. */
function isSame({ deltas }: CommandBatch, returned: CommandBatch | null): boolean {
  const now = new Map<string, CellDelta>();
  // The first one of a cell has its value: a sort leaves its borders to another
  for (const d of returned?.deltas ?? []) if (!now.has(d.id)) now.set(d.id, d);
  return deltas.every((d) => {
    const there = now.get(d.id);
    return there && (d.before === d.after || (there.before === d.before && there.after === d.after));
  });
}

/** What a proposal's operations are made of. */
export interface ProposalHost {
  readonly sheets: readonly SheetState[];
  size(state: SheetState): { rows: number; cols: number };
  /** The rows of a sort and their order as the cells are now; null when that can't be told */
  order(state: SheetState, spec: Omit<SortDetail, 'source'>): { targets: number[]; order: number[] } | null;
  /** What undoing or redoing a row or column change or a sort sends */
  step(batch: CommandBatch, step: 'undo' | 'redo'): Operation[];
  plan(run: CommandRun): Operation[] | null;
}

/** The operations an intent sends on the workbook as it is now, or null when it no longer fits. */
export function intentOperations(intent: Intent, host: ProposalHost): Operation[] | null {
  if (intent.stale) return null;
  const { sheets } = host;
  switch (intent.kind) {
    case 'structure': {
      const state = sheets.find((s) => s.id === intent.sheet);
      if (!state) return null;
      const { axis, kind, index, count } = intent.change;
      const size = host.size(state)[axis === 'row' ? 'rows' : 'cols'];
      if (kind === 'insert' ? index > size : index + count > size) return null;
      if (kind === 'delete' && count >= size) return null;
      return [{ type: 'structure', sheet: state.uid, axis, kind, index, count }];
    }
    case 'sort': {
      const state = sheets.find((s) => s.id === intent.sheet);
      if (!state) return null;
      const { range, keys, hasHeader } = intent.spec;
      const { rows, cols } = host.size(state);
      if (range.end.row >= rows || range.end.col >= cols) return null;
      if (intent.recompute) {
        // The rows moved: sort again what is there now
        const now = host.order(state, intent.spec);
        if (!now) return null;
        Object.assign(intent, now, { recompute: false });
        if (now.order.every((src, i) => src === now.targets[i])) return null;
      }
      return [
        {
          type: 'sort',
          sheet: state.uid,
          range: { start: { ...range.start }, end: { ...range.end } },
          keys: keys.map((k) => ({ ...k })),
          hasHeader,
          targets: [...intent.targets],
          order: [...intent.order],
        },
      ];
    }
    case 'history':
      return sheets.some((s) => s.id === intent.batch.sheetId) ? host.step(intent.batch, intent.step) : null;
    case 'sheet': {
      const { op } = intent;
      const state = sheets.find((s) => s.uid === op.sheet);
      const wrongName = (name: string) => validateSheetName(name, sheets.filter((s) => s !== state).map((s) => s.name));
      if (op.type === 'addSheet') return state || wrongName(op.name) ? null : [{ ...op }];
      if (!state) return null;
      if (op.type === 'removeSheet') return sheets.length > 1 ? [{ ...op }] : null;
      return op.type === 'renameSheet' && (state.name === op.name || wrongName(op.name)) ? null : [{ ...op }];
    }
    case 'names':
      return intent.ops.map((op) => ({ ...op }));
    case 'command':
      return host.plan(intent.run);
    case 'step':
      return null;
  }
}

/** What an intent is called in announcements about it. */
export function intentAction(intent: Intent): keyof CollabStrings {
  switch (intent.kind) {
    case 'structure':
      return 'actionStructure';
    case 'sort':
      return 'actionSort';
    case 'history':
    case 'step':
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
