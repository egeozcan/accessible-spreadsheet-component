/**
 * The operations that turn one workbook into another, as far as operations
 * can say it: cell values, formats and borders, sizes, hidden lines, frozen
 * panes, conditional formats, tables, objects and meta of the sheets both
 * have, and the defined names. The grid uses it to make what it emits for a structure change or a
 * sort exact: it adds whatever `applyOperations()` would not get the same way
 * (an undone deletion brings back cells a replayed insertion cannot).
 *
 * Not part of a workbook operations can change: sheets only one of them has,
 * their numbers of rows and columns, read-only and unlocked flags, filters, a local sheet's content.
 */
import { type CellFormat, type ConditionalFormatRule, type SheetTable, parseKey } from '../types.js';
import type { Workbook, WorkbookName } from '../engine/workbook.js';
import { foldCase } from '../engine/values.js';
import { hasOwn, jsonClone, jsonEqual as same } from '../utils/json.js';
import { OBJECT_KEYS, type SheetObject, type SheetObjects, isSharedKind, objectsOf } from '../sheet-objects.js';
import { removedTable } from '../tables/operations.js';
import { formatWithoutBorders } from '../utils/cells.js';
import { sameLines } from '../utils/line-ranges.js';
import type { CellWrite, Operation, SetDefaultSizesOperation, SetObjectOperation } from './operation-types.js';

/** Operations that make `from` like `to` (see the module comment); empty when nothing differs. */
export function diffWorkbooks(from: Workbook, to: Workbook): Operation[] {
  const ops: Operation[] = [];
  const before = new Map(from.sheets.map((s) => [s.id, s]));
  for (const sheet of to.sheets) {
    const was = before.get(sheet.id);
    if (!was) continue;
    if (!sheet.local && !was.local) {
      const writes: CellWrite[] = [];
      const keys = new Set([...Object.keys(was.cells), ...Object.keys(sheet.cells)]);
      for (const key of keys) {
        const a = hasOwn(was.cells, key) ? was.cells[key] : undefined;
        const b = hasOwn(sheet.cells, key) ? sheet.cells[key] : undefined;
        const write: CellWrite = { key };
        if ((a?.rawValue ?? '') !== (b?.rawValue ?? '')) write.value = b?.rawValue ?? '';
        if (!same(a?.format, b?.format)) {
          const format = formatWithoutBorders(b?.format);
          const borders = b?.format?.borders;
          if (!same(formatWithoutBorders(a?.format), format)) write.format = format ? jsonClone(format) : null;
          if (!same(a?.format?.borders, borders)) write.borders = borders ? jsonClone(borders) : null;
        }
        if (write.value !== undefined || write.format !== undefined || write.borders !== undefined) writes.push(write);
      }
      if (writes.length > 0) {
        writes.sort((x, y) => compareKeys(x.key, y.key));
        ops.push({ type: 'setCells', sheet: sheet.id, cells: writes });
      }

      const columns = diffSizes(was.colWidths, sheet.colWidths).map(([col, width]) => ({ col, width }));
      if (columns.length > 0) ops.push({ type: 'setColumnWidths', sheet: sheet.id, columns });
      const rows = diffSizes(was.rowHeights, sheet.rowHeights).map(([row, height]) => ({ row, height }));
      if (rows.length > 0) ops.push({ type: 'setRowHeights', sheet: sheet.id, rows });
      for (const [axis, key] of [['row', 'hiddenRows'], ['col', 'hiddenCols']] as const) {
        const ranges = sheet[key] ?? [];
        if (!sameLines(was[key] ?? [], ranges)) ops.push({ type: 'setHidden', sheet: sheet.id, axis, ranges: [...ranges] });
      }
      const sizes: SetDefaultSizesOperation = { type: 'setDefaultSizes', sheet: sheet.id };
      if (was.defaultRowHeight !== sheet.defaultRowHeight) sizes.rowHeight = sheet.defaultRowHeight ?? null;
      if (was.defaultColWidth !== sheet.defaultColWidth) sizes.colWidth = sheet.defaultColWidth ?? null;
      if (sizes.rowHeight !== undefined || sizes.colWidth !== undefined) ops.push(sizes);

      if ((was.frozenRows ?? 0) !== (sheet.frozenRows ?? 0) || (was.frozenCols ?? 0) !== (sheet.frozenCols ?? 0)) {
        ops.push({ type: 'setFrozen', sheet: sheet.id, rows: sheet.frozenRows ?? 0, cols: sheet.frozenCols ?? 0 });
      }
      if (!same(was.conditionalFormats ?? [], sheet.conditionalFormats ?? [])) {
        ops.push({ type: 'setConditionalFormats', sheet: sheet.id, rules: jsonClone(sheet.conditionalFormats ?? []) as ConditionalFormatRule[] });
      }
      ops.push(...diffObjects(sheet.id, was.name, (key) => (hasOwn(was.cells, key) ? was.cells[key] : undefined), objectsOf(was), objectsOf(sheet)));
    }
    if (!same(was.meta, sheet.meta)) {
      ops.push({ type: 'setSheetMeta', sheet: sheet.id, meta: sheet.meta ? jsonClone(sheet.meta) : null });
    }
  }
  ops.push(...diffNames(from.names ?? [], to.names ?? []));
  return ops;
}

/** The rows or columns whose size differs, in order, with their new one (null: none of their own). */
function diffSizes(from: Record<string, number> = {}, to: Record<string, number> = {}): Array<[number, number | null]> {
  return [...new Set([...Object.keys(from), ...Object.keys(to)])]
    .filter((line) => from[line] !== to[line])
    .map((line): [number, number | null] => [Number(line), to[line] ?? null])
    .sort((a, b) => a[0] - b[0]);
}

/**
 * The operations that make one sheet's tables and objects like others.
 * Removals first: they free names and cells. `cell` reads the sheet as it is with `from`.
 */
export function diffObjects(
  sheet: string,
  sheetName: string,
  cell: (key: string) => { rawValue: string; format?: CellFormat } | undefined,
  from: SheetObjects,
  to: SheetObjects
): Operation[] {
  const removals: Operation[] = [];
  const sets: Operation[] = [];
  for (const key of OBJECT_KEYS) {
    const before: readonly SheetObject[] = from[key];
    const after: readonly SheetObject[] = to[key];
    if (before === after) continue;
    const kept = new Set(after.map((o) => o.id));
    const known = new Map(before.map((o) => [o.id, o]));
    for (const old of before) {
      if (kept.has(old.id)) continue;
      if (isSharedKind(key)) removals.push({ type: 'removeObject', sheet, list: key, id: old.id });
      else {
        const was = removedTable(old as SheetTable, { name: sheetName, cell: (row, col) => cell(`${row}:${col}`) });
        removals.push({ type: 'removeTable', sheet, table: old.id, was });
      }
    }
    for (const object of after) {
      if (same(known.get(object.id), object)) continue;
      const copy = jsonClone(object);
      if (isSharedKind(key)) sets.push({ type: 'setObject', sheet, list: key, object: copy as SetObjectOperation['object'] });
      else sets.push({ type: 'setTable', sheet, table: copy as SheetTable });
    }
  }
  return [...removals, ...sets];
}

/**
 * `removeName` / `setName` operations that make the names `from` like `to`,
 * in `to`'s order: a redefined name keeps its place, so one that moved is
 * removed and defined again (at the end), as the grid does when the name
 * manager saves it.
 */
export function diffNames(from: readonly WorkbookName[], to: readonly WorkbookName[]): Operation[] {
  const ops: Operation[] = [];
  const position = new Map(from.map((n, i) => [foldCase(n.name), i]));
  const kept = new Set(to.map((n) => foldCase(n.name)));
  for (const n of from) if (!kept.has(foldCase(n.name))) ops.push({ type: 'removeName', name: n.name });
  // The longest start of `to` that is names `from` has, in its order: those stay where they are
  let stay = 0;
  for (let last = -1; stay < to.length; stay++) {
    const i = position.get(foldCase(to[stay].name));
    if (i === undefined || i < last) break;
    last = i;
  }
  to.forEach((n, i) => {
    const key = foldCase(n.name);
    const was = position.get(key) === undefined ? undefined : from[position.get(key)!];
    if (i >= stay && was) ops.push({ type: 'removeName', name: was.name });
    else if (was && was.name === n.name && was.refersTo === n.refersTo && was.sheet === n.sheet) return;
    ops.push({ type: 'setName', name: n.name, refersTo: n.refersTo, sheet: n.sheet });
  });
  return ops;
}

function compareKeys(a: string, b: string): number {
  const pa = parseKey(a);
  const pb = parseKey(b);
  return pa.row - pb.row || pa.col - pb.col;
}
