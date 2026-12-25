/**
 * Carrying out commands (`objects/command.ts`) for the grid: which cells
 * they write, what a user's checks leave of them, and what of a proposal is
 * still to be written when it is confirmed.
 */
import { type FollowContext, compactOperations, followBatch, freshOperations, writtenFields } from '../collab/batch.js';
import { type LwwOperation, type Operation, isSequenced, operationFields } from '../collab/operation-types.js';
import { transformOperation } from '../collab/operations.js';
import { OBJECT_KEYS, type SheetObject, type SheetObjects, withList } from '../sheet-objects.js';
import { findObject, withObject } from '../objects/collection.js';
import type { Command, SheetView, WorkbookView } from '../objects/command.js';
import { headerText, headerValue } from '../tables/columns.js';
import { writtenFormat } from '../utils/cells.js';
import { jsonEqual } from '../utils/json.js';
import type { CellDelta, CommandBatch } from './state-types.js';
import type { DataChangeOperation } from '../types.js';

export type CommandSource = 'user' | 'programmatic' | 'undo' | 'redo';

/** One carrying out of a command, kept while it waits for the server. */
export interface CommandRun {
  command: Command;
  source: CommandSource;
  /** What to say when it is done */
  announce?: string | (() => string);
  /** Undo and redo: the recorded batch the command was made of */
  batch?: CommandBatch;
  /** Undo shows the sheet it was made on, though it changes another */
  stays?: boolean;
  /** Its cells were checked with the user's own batch */
  vetted?: boolean;
  /** What the user did, when it is more than the command: undo names that */
  operation?: DataChangeOperation;
  /** Called once it has been made (at once, or when the server confirms it) */
  done?: () => void;
}

/** The command that undoes or redoes a recorded one, as far as others haven't changed what it left. */
export function historyCommand(batch: CommandBatch, sheet: string, onStale: (count: number) => void): Command {
  return {
    sheet,
    plan(view) {
      const { ops, stale } = freshOperations(batch.commands!, view);
      onStale(stale.length);
      return ops.length > 0 ? ops : null;
    },
  };
}

/** The cells of a sheet the operations write, as deltas to check (`_vetUserBatch()`). */
export function writtenCells(ops: readonly Operation[], sheet: SheetView): CellDelta[] {
  const deltas: CellDelta[] = [];
  for (const op of ops) {
    if (!('sheet' in op) || op.sheet !== sheet.id) continue;
    if (op.type === 'renameTableColumn') {
      const { start } = op.range;
      const id = `${start.row}:${start.col + op.column}`;
      deltas.push({ id, before: sheet.cell(id)?.rawValue ?? '', after: headerValue(op.to) });
    }
    if (op.type !== 'setCells') continue;
    for (const write of op.cells) {
      const cell = sheet.cell(write.key);
      const before = cell?.rawValue ?? '';
      const delta: CellDelta = { id: write.key, before, after: write.value ?? before };
      if (write.format !== undefined || write.borders !== undefined) {
        delta.formatBefore = cell?.format;
        delta.formatAfter = writtenFormat(cell?.format, write);
      }
      deltas.push(delta);
    }
  }
  return deltas;
}

/** The operations with only the cell writes that passed the checks, as the host may have changed them. */
export function withVettedCells(ops: readonly Operation[], sheet: SheetView, vetted: readonly CellDelta[]): Operation[] {
  const byId = new Map(vetted.map((d) => [d.id, d]));
  return ops.flatMap((op): Operation[] => {
    if (!('sheet' in op) || op.sheet !== sheet.id) return [op];
    if (op.type === 'renameTableColumn') {
      const { start } = op.range;
      const delta = byId.get(`${start.row}:${start.col + op.column}`);
      if (!delta) return [];
      const to = delta.after === headerValue(op.to) ? op.to : headerText({ rawValue: delta.after });
      return to === '' ? [] : [{ ...op, to }];
    }
    if (op.type !== 'setCells') return [op];
    const cells = op.cells.flatMap((write) => {
      const delta = byId.get(write.key);
      if (!delta) return [];
      return [write.value === undefined ? write : { ...write, value: delta.after }];
    });
    return cells.length > 0 ? [{ ...op, cells }] : [];
  });
}

/**
 * What of a confirmed proposal to apply here: a field written here since it
 * was sent (`newer`, as the operations it was written with) is left out, as
 * that write reaches the server after it.
 */
export function withoutNewer(ops: readonly Operation[], newer: readonly Operation[], view: WorkbookView, context: FollowContext): Operation[] {
  if (newer.length === 0) return [...ops];
  const out: Operation[] = [];
  const fields: LwwOperation[] = [];
  let since = newer;
  let written = writtenFields(since);
  for (const op of ops) {
    if (!isSequenced(op)) {
      for (const [field, single] of operationFields(op)) if (!written.has(field)) fields.push(single);
      continue;
    }
    out.push(op);
    if (op.type === 'structure' || op.type === 'sort') {
      // They were written to the cells as they were before it
      since = since.flatMap((own) => (isSequenced(own) ? [] : (transformOperation(own, op, context) ?? [])));
      written = writtenFields(since);
    }
    if (op.type !== 'renameTableColumn') continue;
    const { start } = op.range;
    const key = `${start.row}:${start.col + op.column}`;
    const write: LwwOperation = { type: 'setCells', sheet: op.sheet, cells: [{ key, value: view.sheet(op.sheet)?.cell(key)?.rawValue ?? '' }] };
    if (written.has(operationFields(write)[0][0])) fields.push(write);
  }
  return [...out, ...compactOperations(fields)];
}

/**
 * A waiting command after a co-editor's structure change or sort on a sheet.
 * False when it can no longer be made.
 */
export function followRun(
  run: CommandRun,
  over: Parameters<typeof followBatch>[1],
  context: Parameters<typeof followBatch>[2]
): boolean {
  if (run.batch?.commands) {
    const moved = followBatch(run.batch.commands, over, context);
    if (!moved) return false;
    run.batch = { ...run.batch, commands: moved };
    return true;
  }
  if (!('change' in over) || !run.command.follow) return true;
  const next = run.command.follow(over.sheet, over.change);
  if (next) run.command = next;
  return next !== null;
}

/** Whether operations have to go through the server in turn (`collaborative`). */
export function needsServer(ops: readonly Operation[], isLocal: (sheet: string) => boolean): boolean {
  return ops.some((op) => isSequenced(op) && !('sheet' in op && op.sheet !== null && isLocal(op.sheet)));
}

/**
 * The objects of a sheet when a row or column change is undone: `replayed`
 * (what the opposite change makes of them now), with each object the change
 * altered or dropped back as it was, where it still is as the change left it.
 */
export function restoreObjects(
  current: SheetObjects,
  replayed: SheetObjects,
  recorded: { before: SheetObjects; after: SheetObjects }
): SheetObjects {
  let out = replayed;
  for (const key of OBJECT_KEYS) {
    let list: readonly SheetObject[] = out[key];
    for (const before of recorded.before[key] as readonly SheetObject[]) {
      const left = findObject<SheetObject>(recorded.after[key], before.id);
      const now = findObject<SheetObject>(current[key], before.id);
      if (left ? now && jsonEqual(now, left) : !now) list = withObject(list, before);
    }
    out = withList(out, key, list);
  }
  return out;
}
