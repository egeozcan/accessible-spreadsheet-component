/** The operation a batch of cell changes goes out as. */
import type { CellWrite, Operation } from '../collab/operation-types.js';
import { formatWrite } from './collab-history.js';
import type { CommandBatch } from './state-types.js';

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
