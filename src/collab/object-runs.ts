/**
 * Writes to the objects of a sheet that follow each other, applied at once:
 * thousands of merges are one action. For `applyOperations()` and the grid.
 */
import { type SheetObject, type SheetObjects, objectKind, withList } from '../sheet-objects.js';
import { withObjects } from '../objects/collection.js';
import { jsonClone } from '../utils/json.js';
import type { Operation, RemoveObjectOperation, SetObjectOperation } from './operation-types.js';

export type ObjectOperation = SetObjectOperation | RemoveObjectOperation;

const isObjectOperation = (op: Operation): op is ObjectOperation => op.type === 'setObject' || op.type === 'removeObject';

/** Carry out operations in order, with those next to each other on one list of a sheet's objects as one run. */
export function eachRun(
  ops: readonly Operation[],
  apply: (op: Exclude<Operation, ObjectOperation>) => void,
  applyRun: (run: readonly ObjectOperation[]) => void
): void {
  for (let i = 0; i < ops.length; ) {
    const op = ops[i];
    if (!isObjectOperation(op)) {
      apply(op);
      i++;
      continue;
    }
    const run: ObjectOperation[] = [];
    for (; i < ops.length; i++) {
      const next = ops[i];
      if (!isObjectOperation(next) || next.sheet !== op.sheet || next.list !== op.list) break;
      run.push(next);
    }
    applyRun(run);
  }
}

/** The objects of a sheet after a run; the same when nothing changes. */
export function objectsAfterRun(
  objects: SheetObjects,
  run: readonly ObjectOperation[],
  size: { rows: number; cols: number },
  skip: (op: ObjectOperation, reason: string) => void
): SheetObjects {
  const key = run[0].list;
  const list: readonly SheetObject[] = objects[key];
  const kind = objectKind(key);
  const had = new Set(list.map((o) => o.id));
  const after = new Map<string, SheetObject | null>();
  for (const op of run) {
    if (op.type === 'setObject') {
      if (kind.fit(op.object, size.rows, size.cols) === op.object) after.set(op.object.id, jsonClone(op.object));
      else skip(op, `object "${op.object.id}" is outside the sheet`);
      continue;
    }
    const last = after.get(op.id);
    if (last === null || (last === undefined && !had.has(op.id))) skip(op, `there is no object "${op.id}"`);
    else after.set(op.id, null);
  }
  const next = withObjects(
    list,
    [...after.values()].filter((o) => o !== null),
    [...after].flatMap(([id, o]) => (o === null ? [id] : []))
  );
  return withList(objects, key, next);
}
