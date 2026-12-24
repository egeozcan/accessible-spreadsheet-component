/**
 * Undo and redo of commands: a recorded batch holds operations, and this
 * module works out their inverse, which part of them still applies when
 * others have edited since, and how they follow a co-editor's changes.
 */
import { headerText, headerValue } from '../tables/columns.js';
import {
  type FormulaRewrite,
  invertTableOperation,
  moveTableOperation,
  removedTable,
  renameInTableOperation,
  tableColumns,
  tableSheet,
} from '../tables/operations.js';
import type { FormulaCell } from '../tables/rewrite.js';
import { findObject } from '../objects/collection.js';
import type { SheetView, WorkbookView } from '../objects/command.js';
import { foldCase } from '../engine/values.js';
import { jsonEqual } from '../utils/json.js';
import { withoutLineChange } from '../utils/line-ranges.js';
import { type StructureChange, adjustFormulaForStructureChange } from '../utils/references.js';
import {
  type CellWrite,
  type LwwOperation,
  type Operation,
  type SetDefaultSizesOperation,
  type SetHiddenOperation,
  type SetNameOperation,
  type SortOperation,
  type TableOperation,
  isSequenced,
  operationFields,
} from './operation-types.js';
import { readBack, rewriteOperation, transformOperation } from './operations.js';

/** A recorded command. After it is undone or redone, the batch for the opposite step takes its place. */
export interface OperationsBatch {
  /** What the next step (undo or redo) does */
  next: Operation[];
  /** What the last step left: a part of `next` applies only where that is still there */
  left: Operation[];
}

/** Single-field operations as few operations: one `setCells`, `setColumnWidths`, `setRowHeights` and `setDefaultSizes` per sheet. */
export function compactOperations(ops: Iterable<LwwOperation>): LwwOperation[] {
  const cells = new Map<string, Map<string, CellWrite>>();
  const widths = new Map<string, Map<number, number | null>>();
  const heights = new Map<string, Map<number, number | null>>();
  const sizes = new Map<string, SetDefaultSizesOperation>();
  const rest: LwwOperation[] = [];
  for (const op of ops) {
    if (op.type === 'setCells') {
      const sheet = cells.get(op.sheet) ?? new Map<string, CellWrite>();
      cells.set(op.sheet, sheet);
      for (const w of op.cells) sheet.set(w.key, { ...sheet.get(w.key), ...w });
    } else if (op.type === 'setColumnWidths') {
      const sheet = widths.get(op.sheet) ?? new Map<number, number | null>();
      widths.set(op.sheet, sheet);
      for (const c of op.columns) sheet.set(c.col, c.width);
    } else if (op.type === 'setRowHeights') {
      const sheet = heights.get(op.sheet) ?? new Map<number, number | null>();
      heights.set(op.sheet, sheet);
      for (const r of op.rows) sheet.set(r.row, r.height);
    } else if (op.type === 'setDefaultSizes') {
      sizes.set(op.sheet, { ...sizes.get(op.sheet), ...op });
    } else {
      rest.push(op);
    }
  }
  const out: LwwOperation[] = [];
  for (const [sheet, writes] of cells) out.push({ type: 'setCells', sheet, cells: [...writes.values()] });
  for (const [sheet, cols] of widths) out.push({ type: 'setColumnWidths', sheet, columns: [...cols].map(([col, width]) => ({ col, width })) });
  for (const [sheet, rows] of heights) out.push({ type: 'setRowHeights', sheet, rows: [...rows].map(([row, height]) => ({ row, height })) });
  return [...out, ...sizes.values(), ...rest];
}

export function isTableOperation(op: Operation): op is TableOperation {
  return op.type === 'setTable' || op.type === 'removeTable' || op.type === 'renameTable' || op.type === 'renameTableColumn';
}

/**
 * What undoes `ops`, worked out before they are applied. Not for
 * `removeTable`, which also rewrites formulas: its inverse is the difference
 * between the workbooks (`diffWorkbooks()`).
 */
export function invertOperations(ops: readonly Operation[], view: WorkbookView): Operation[] {
  const tables: Operation[] = [];
  const fields: LwwOperation[] = [];
  const seen = new Set<string>();
  for (const op of ops) {
    if (op.type === 'setName' || op.type === 'removeName') {
      const was = view.definedName(op.name);
      tables.push(was ? { type: 'setName', ...was } : { type: 'removeName', name: op.name });
      continue;
    }
    if (op.type === 'structure' || op.type === 'sort' || op.type === 'renameName' || !('sheet' in op)) continue;
    const sheet = view.sheet(op.sheet);
    if (!sheet) continue;
    if (isTableOperation(op)) {
      const inverse = invertTableOperation(op, tableSheet(sheet));
      if (inverse) tables.unshift(inverse);
      if (op.type === 'renameTableColumn') {
        // The header cell as it was: its text may not be the name (a number, a formatted date)
        const { start } = op.range;
        const key = `${start.row}:${start.col + op.column}`;
        const raw = sheet.cell(key)?.rawValue ?? '';
        if (headerText({ rawValue: raw }) !== op.from) fields.push({ type: 'setCells', sheet: op.sheet, cells: [{ key, value: raw }] });
      }
      continue;
    }
    if (isSequenced(op)) continue;
    // A field written twice goes back to what it was before the first write
    for (const [field, single] of operationFields(op)) {
      if (seen.has(field)) continue;
      seen.add(field);
      fields.push(readBack(single, sheet));
    }
  }
  return [...tables, ...compactOperations(fields)];
}

/**
 * The part of a recorded step that still applies: a field, table or object
 * only where it is as the last step left it, so a change someone made since
 * is never overwritten.
 */
export function freshOperations(batch: OperationsBatch, view: WorkbookView): { ops: Operation[]; stale: string[] } {
  const leftFields = new Map<string, LwwOperation>();
  const leftTables = new Map<string, unknown>();
  const leftNames = new Map<string, SetNameOperation | null>();
  for (const op of batch.left) {
    if (op.type === 'setTable') leftTables.set(op.table.id, op.table);
    else if (op.type === 'removeTable') leftTables.set(op.table, null);
    else if (op.type === 'setName') leftNames.set(foldCase(op.name), op);
    else if (op.type === 'removeName') leftNames.set(foldCase(op.name), null);
    else if (!isSequenced(op)) for (const [f, single] of operationFields(op)) leftFields.set(f, single);
  }
  const first: Operation[] = [];
  const fields: LwwOperation[] = [];
  const stale: string[] = [];
  // Rewrites formulas, so that one which reads as it should now may not afterwards
  let rewrites = false;
  for (const op of batch.next) {
    if (op.type === 'setName' || op.type === 'removeName') {
      const now = view.definedName(op.name);
      const left = leftNames.get(foldCase(op.name));
      if (left === undefined || (left === null ? !now : now && now.refersTo === left.refersTo)) first.push(op);
      else stale.push(`n:${op.name}`);
      continue;
    }
    if (op.type === 'structure' || op.type === 'sort' || op.type === 'renameName' || !('sheet' in op)) continue;
    const sheet = view.sheet(op.sheet);
    if (!sheet) continue;
    if (isTableOperation(op)) {
      const fresh = freshTableOperation(op, sheet, leftTables);
      if (fresh) {
        first.push(fresh);
        if (fresh.type !== 'setTable') rewrites = true;
      } else stale.push(`t:${op.type === 'setTable' ? op.table.id : op.table}`);
      continue;
    }
    if (isSequenced(op)) continue;
    for (const [f, single] of operationFields(op)) {
      const now = readBack(single, sheet);
      const left = leftFields.get(f);
      if (single.type === 'setHidden') {
        const back = hiddenStep(single, left as SetHiddenOperation | undefined, now as SetHiddenOperation);
        if (rewrites || !jsonEqual(now, back)) fields.push(back);
        continue;
      }
      if (left && !jsonEqual(now, left)) {
        // A field the step only keeps as it is loses nothing
        if (!jsonEqual(left, single)) stale.push(f);
      } else if (rewrites || !jsonEqual(now, single)) fields.push(single);
    }
  }
  return { ops: [...first, ...compactOperations(fields)], stale };
}

/**
 * A recorded step on the rows or columns that are hidden: it hides or shows
 * those the last step changed and leaves the others as they are now, so
 * what someone else hid since is no reason not to undo.
 */
function hiddenStep(next: SetHiddenOperation, left: SetHiddenOperation | undefined, now: SetHiddenOperation): SetHiddenOperation {
  return left ? { ...next, ranges: withoutLineChange(now.ranges, { before: next.ranges, after: left.ranges }) } : next;
}

/** A table operation of a recorded step on the table as it is now, or null when someone changed the table since. */
function freshTableOperation(op: TableOperation, sheet: SheetView, left: Map<string, unknown>): TableOperation | null {
  const id = op.type === 'setTable' ? op.table.id : op.table;
  const now = findObject(sheet.objects().tables, id);
  switch (op.type) {
    case 'setTable':
    case 'removeTable': {
      const was = left.get(id);
      if (was !== undefined && !(was === null ? !now : now && jsonEqual(now, was))) return null;
      if (op.type === 'setTable') return op;
      return now ? { ...op, was: removedTable(now, tableSheet(sheet)) } : null;
    }
    case 'renameTable':
      return now && now.name === op.from ? op : null;
    case 'renameTableColumn': {
      if (!now) return null;
      const columns = tableColumns(now, tableSheet(sheet).cell);
      if (columns[op.column] !== op.from) return null;
      return { ...op, tableName: now.name, range: now.range };
    }
  }
}

/** What a recorded batch has to know to follow a co-editor's change. */
export interface FollowContext {
  /** A sheet's name by id */
  sheetName(id: string): string | undefined;
}

/**
 * A recorded batch after a co-editor's row/column change or sort, moved with
 * its cells and tables; null when nothing of it is left to do.
 */
export function followBatch(
  batch: OperationsBatch,
  over: { sheet: string; change: StructureChange } | SortOperation,
  context: FollowContext
): OperationsBatch | null {
  const move = (ops: Operation[]): Operation[] =>
    ops.flatMap((op): Operation[] => {
      if (!isSequenced(op)) {
        const structure: Operation = 'change' in over ? { type: 'structure', sheet: over.sheet, ...over.change } : over;
        const moved = transformOperation(op, structure, context);
        return moved ? [moved] : [];
      }
      if (!('change' in over)) return [op];
      if (op.type === 'setName') {
        const refersTo = adjustFormulaForStructureChange(op.refersTo, over.change, {
          formulaSheet: (op.sheet !== null && context.sheetName(op.sheet)) || '',
          changedSheet: context.sheetName(over.sheet),
        });
        return [refersTo === op.refersTo ? op : { ...op, refersTo }];
      }
      if (!isTableOperation(op) || op.sheet !== over.sheet) return [op];
      const moved = moveTableOperation(op, over.change, context.sheetName(over.sheet) ?? '');
      return moved ? [moved] : [];
    });
  const next = move(batch.next);
  return next.length > 0 ? { next, left: move(batch.left) } : null;
}

/** A recorded batch with its formulas rewritten, after a sheet, name, table or column was renamed. */
export function rewriteBatch(
  batch: OperationsBatch,
  rewrite: (formula: string, at: FormulaCell | null) => string,
  context: FollowContext,
  by?: TableOperation
): OperationsBatch {
  const all: FormulaRewrite = { mentions: () => true, rewrite };
  const map = (ops: Operation[]): Operation[] =>
    ops.map((op): Operation => {
      if (op.type === 'setName') return { ...op, refersTo: rewrite(op.refersTo, null) };
      if (isTableOperation(op)) return by ? renameInTableOperation(op, by) : op;
      if (isSequenced(op)) return op;
      return rewriteOperation(op, all, context.sheetName(op.sheet) ?? '');
    });
  return { next: map(batch.next), left: map(batch.left) };
}

/** The fields a list of operations writes, the header cell of a column rename included. */
export function writtenFields(ops: readonly Operation[]): Map<string, LwwOperation> {
  const out = new Map<string, LwwOperation>();
  for (const op of ops) {
    const header = headerWrite(op);
    if (header) for (const [f, single] of operationFields(header)) out.set(f, single);
    else if (!isSequenced(op)) for (const [f, single] of operationFields(op)) out.set(f, single);
  }
  return out;
}

/** The header cell a column rename writes, as an operation of its own. */
export function headerWrite(op: Operation): LwwOperation | null {
  if (op.type !== 'renameTableColumn') return null;
  const { row, col } = op.range.start;
  return { type: 'setCells', sheet: op.sheet, cells: [{ key: `${row}:${col + op.column}`, value: headerValue(op.to) }] };
}


