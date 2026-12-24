/** What the protection of a sheet keeps from being undone or redone. */
import { type CellCoord, type SelectionRange, type SheetValidation, cellKey } from '../types.js';
import type { Operation } from '../collab/operation-types.js';
import { rangeWithout } from '../objects/collection.js';
import { jsonEqual } from '../utils/json.js';
import { onRanges } from '../validation/rule.js';
import type { CommandBatch, SheetState } from './state-types.js';

export interface ProtectedCells {
  /** Whether the user can't change a cell of a sheet, stored or not */
  isLocked(sheet: SheetState, key: string): boolean;
  /** How many cells a sheet has stored: only those can be unlocked */
  stored(sheet: SheetState): number;
}

type Rules = Map<string, SheetValidation | null>;

/** The rules of a sheet that operations set, by id; null for those they remove. */
function rulesIn(ops: readonly Operation[], sheet: string): Rules {
  const rules: Rules = new Map();
  for (const op of ops) {
    if (!('list' in op) || op.list !== 'validations' || op.sheet !== sheet) continue;
    if (op.type === 'setObject') rules.set(op.object.id, op.object as SheetValidation);
    else rules.set(op.id, null);
  }
  return rules;
}

const without = (ranges: readonly SelectionRange[], cuts: readonly SelectionRange[]): SelectionRange[] =>
  cuts.reduce<SelectionRange[]>((left, cut) => left.flatMap((range) => rangeWithout(range, cut)), [...ranges]);

/** The cells whose rule is another one after a step from `left` to `next`. */
function ruledAnew(next: Rules, left: Rules): SelectionRange[] {
  return [...next].flatMap(([id, after]) => {
    const before = left.get(id) ?? null;
    if (!after || !before) return [...((after ?? before)?.ranges ?? [])];
    // The same rule on more or fewer cells: the others keep it
    if (jsonEqual(onRanges(before, after.ranges), after)) return [...without(after.ranges, before.ranges), ...without(before.ranges, after.ranges)];
    return [...after.ranges, ...without(before.ranges, after.ranges)];
  });
}

/** Whether a range has a cell the user can't change. */
function hasLocked({ start, end }: SelectionRange, isLocked: (cell: CellCoord) => boolean, stored: number): boolean {
  if ((end.row - start.row + 1) * (end.col - start.col + 1) > stored) return true;
  for (let row = start.row; row <= end.row; row++) {
    for (let col = start.col; col <= end.col; col++) if (isLocked({ row, col })) return true;
  }
  return false;
}

/**
 * The sheet whose protection keeps a batch from being undone or redone, or
 * null when nothing does. `sheet` is the one the batch was made on. What the
 * user could do there can be undone there: values, rules and, where it is
 * allowed, comments of unlocked cells, and the name of a table's column by
 * its header, with the formulas anywhere that follow it. An object of another sheet (one that
 * was cut there) is judged by that sheet.
 */
export function protectedSheetOf(batch: CommandBatch, sheet: SheetState, sheets: readonly SheetState[], cells: ProtectedCells): SheetState | null {
  const { protection } = sheet;
  const locked = (key: string) => cells.isLocked(sheet, key);
  if (
    protection &&
    (batch.structure ||
      batch.conditional ||
      (batch.filter && protection.allowFilter === false) ||
      batch.sort?.cells.some((c) => locked(c.id)) ||
      batch.deltas.some((d) => locked(d.id)))
  ) {
    return sheet;
  }
  const { next, left } = batch.commands ?? { next: [], left: [] };
  const renames = next.some((op) => op.type === 'renameTableColumn');
  for (const op of next) {
    const on = 'sheet' in op ? sheets.find((s) => s.uid === op.sheet) : undefined;
    if (on && on !== sheet && !('list' in op)) continue;
    const refusing = on ?? sheet;
    if (!refusing.protection) continue;
    if (op.type === 'setCells') {
      if (op.cells.some((c) => locked(c.key) && !(renames && c.value?.startsWith('=')))) return refusing;
    } else if (op.type === 'renameTableColumn') {
      const { row, col } = op.range.start;
      if (cells.isLocked(refusing, cellKey(row, col + op.column))) return refusing;
    } else if (!renames && (!('list' in op) || op.list !== 'validations')) {
      if (!('list' in op && op.list === 'comments' && refusing.protection.allowComments)) return refusing;
    }
  }
  for (const on of sheets) {
    if (!on.protection) continue;
    const ranges = ruledAnew(rulesIn(next, on.uid), rulesIn(left, on.uid));
    if (ranges.some((range) => hasLocked(range, ({ row, col }) => cells.isLocked(on, cellKey(row, col)), cells.stored(on)))) return on;
  }
  return null;
}
