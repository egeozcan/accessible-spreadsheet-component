/** The operations that changes of cells and names go out as. */
import { applyOperations } from '../collab/apply.js';
import { diffNames } from '../collab/diff.js';
import type { CellWrite, Operation } from '../collab/operation-types.js';
import { formatWrite } from './collab-history.js';
import type { Workbook, WorkbookName } from '../engine/workbook.js';
import type { CommandBatch, SheetState } from './state-types.js';

/** The `setCells` operation that writes one side of a batch's cell deltas (none when nothing is written). */
export function cellOps(batch: CommandBatch, side: 'before' | 'after', sheet: string): Operation[] {
  const formatKey = side === 'after' ? 'formatAfter' : 'formatBefore';
  const otherKey = side === 'after' ? 'formatBefore' : 'formatAfter';
  const writes = new Map<string, CellWrite>();
  for (const delta of batch.deltas) {
    const write: CellWrite = { key: delta.id, ...(formatKey in delta ? formatWrite(delta[otherKey], delta[formatKey]) : null) };
    if (delta.before !== delta.after) write.value = delta[side];
    if (Object.keys(write).length === 1) continue;
    // A key written twice: as the grid applies them, in order
    writes.set(delta.id, { ...writes.get(delta.id), ...write });
  }
  return writes.size > 0 ? [{ type: 'setCells', sheet, cells: [...writes.values()] }] : [];
}

/** The operations that turn the names `before` into `after`: the rename first, if there is one. */
export function nameOps(sheets: readonly SheetState[], before: WorkbookName[], after: WorkbookName[], functions: readonly string[], rename?: { from: string; to: string }): Operation[] {
  if (!rename) return diffNames(before, after);
  const op: Operation = { type: 'renameName', name: rename.from, newName: rename.to };
  const workbook: Workbook = {
    format: 'y11n-workbook',
    version: 1,
    sheets: sheets.map((s) => ({ id: s.uid, name: s.name, rows: 1, cols: 1, cells: {} })),
    names: before,
  };
  const renamed = applyOperations(workbook, { id: 'local:0', ops: [op], sequenced: true, source: 'user', applied: true }, { functions });
  return [op, ...diffNames(renamed.names ?? [], after)];
}
