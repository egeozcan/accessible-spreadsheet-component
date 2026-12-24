/**
 * `applyOperations()`: replay transactions on a workbook's JSON, without the
 * grid or the engine, exactly as the grid applies the same changes. For a
 * server that compacts its log into a snapshot, and as the oracle the grid's
 * replay is tested against.
 *
 * Copy on write: the input is never changed, untouched sheets (and their
 * cells) are shared with the result, and a touched sheet's cells are copied
 * once per call however many operations touch it.
 */
import { type ConditionalFormatRule, keepsEmptyCell } from '../types.js';
import { jsonClone } from '../utils/json.js';
import { type Workbook, type WorkbookCell, type WorkbookName, type WorkbookSheet, requiredVersion } from '../engine/workbook.js';
import { foldCase } from '../engine/values.js';
import { validateSheetName } from '../utils/sheet-names.js';
import {
  type StructureChange,
  adjustFormulaForStructureChange,
  renameNameInFormula,
  renameSheetInFormula,
  shiftFormulaReferences,
  shiftIndex,
} from '../utils/references.js';
import { adjustRulesForStructureChange, mapRuleFormulas } from '../utils/conditional-format.js';
import { sortedCell, writtenFormat } from '../utils/cells.js';
import { type LineRange, fitLines } from '../utils/line-ranges.js';
import { frozenAfterStructureChange, hiddenAfterStructureChange, sizesAfterStructureChange } from '../utils/structure.js';
import { filtersAfterStructureChange, filtersAfterTableChange, sheetFilters, storeSheetFilters } from '../engine/sheet-filters.js';
import { functionTest, type Operation, type SortOperation, type StructureOperation, type Transaction } from './operations.js';
import { CellGrid, splitKey } from './cell-grid.js';
import type { RemoveObjectOperation, SetObjectOperation, TableOperation } from './operation-types.js';
import { findObject, withObjects } from '../objects/collection.js';
import {
  type SheetObject,
  type SheetObjects,
  adjustSheetObjects,
  mapSheetObjectFormulas,
  objectKind,
  objectsOf,
  permuteSheetObjects,
  storeList,
  storeObjects,
  withList,
} from '../sheet-objects.js';
import { type FormulaRewrite, applyTableOperation, insertedHeaders } from '../tables/operations.js';
import { sameTableName } from '../tables/table.js';

export interface ApplyOptions {
  /** Custom function names the clients register: a renamed name is not rewritten where it is called as one of these */
  functions?: Iterable<string>;
  /**
   * Called for each operation that does not fit the workbook as it is when
   * its turn comes (a sheet that is not there, cells outside the sheet, a
   * name that is taken, ...). Such an operation is skipped, as the grid
   * skips it.
   */
  onSkip?: (op: Operation, reason: string) => void;
}

/** A sheet being changed: its own copy, with its cells as a grid once they are touched. */
interface Draft {
  sheet: WorkbookSheet;
  cells: CellGrid | null;
}

/**
 * The workbook after the transactions, in order. Each operation that does
 * not fit is skipped (see `ApplyOptions.onSkip`). Operations on a local
 * sheet's content (cells, structure, sort, sizes, hidden lines, frozen panes,
 * conditional formats, objects) are ignored, as they are never replicated; its meta, name,
 * position and removal apply.
 *
 * Structural operations rewrite formulas on every sheet, the defined names
 * and conditional formats exactly as the grid does, and move frozen panes,
 * sizes, hidden lines and filters with the content.
 *
 * @param workbook - A valid workbook (`parseWorkbook()`); it is not changed
 * @param transactions - Accepted transactions (`parseOperations()`), oldest first
 */
export function applyOperations(
  workbook: Workbook,
  transactions: Transaction | readonly Transaction[],
  options: ApplyOptions = {}
): Workbook {
  const list = Array.isArray(transactions) ? (transactions as readonly Transaction[]) : [transactions as Transaction];
  const skip = (op: Operation, reason: string): void => options.onSkip?.(op, reason);
  let isFunction: ((key: string) => boolean) | undefined;

  const drafts = new Map<string, Draft>();
  let sheets: WorkbookSheet[] = workbook.sheets;
  let sheetsOwned = false;
  let names: WorkbookName[] = workbook.names ?? [];
  let namesOwned = false;

  const ownSheets = (): WorkbookSheet[] => {
    if (!sheetsOwned) {
      sheets = [...sheets];
      sheetsOwned = true;
    }
    return sheets;
  };
  const ownNames = (): WorkbookName[] => {
    if (!namesOwned) {
      names = names.map((n) => ({ ...n }));
      namesOwned = true;
    }
    return names;
  };
  const indexOf = (id: string): number => sheets.findIndex((s) => s.id === id);
  /** The sheet's own copy, to change anything but its cells. */
  const draft = (id: string): Draft => {
    let d = drafts.get(id);
    if (!d) {
      const i = indexOf(id);
      d = { sheet: { ...sheets[i] }, cells: null };
      drafts.set(id, d);
      ownSheets()[i] = d.sheet;
    }
    return d;
  };
  /** The sheet's cells, to change. */
  const cellsOf = (id: string): CellGrid => {
    const d = draft(id);
    if (!d.cells) d.cells = new CellGrid(d.sheet.cells);
    return d.cells;
  };
  /**
   * Rewrite the formulas of a sheet that `mentions` picks (a cheap test of
   * the text first), copying its cells only if one changes.
   */
  const rewriteFormulas = (
    sheet: WorkbookSheet,
    mentions: (formula: string) => boolean,
    rewrite: (formula: string, row: number, col: number) => string
  ): void => {
    const grid = drafts.get(sheet.id)?.cells;
    if (grid) {
      grid.forEach((row, col, cell) => {
        if (!cell.rawValue.startsWith('=') || !mentions(cell.rawValue)) return;
        const next = rewrite(cell.rawValue, row, col);
        if (next !== cell.rawValue) grid.set(row, col, { ...cell, rawValue: next });
      });
      return;
    }
    const cells = sheet.cells;
    let changed: Array<[string, WorkbookCell]> | null = null;
    for (const key in cells) {
      const cell = cells[key];
      if (!cell.rawValue.startsWith('=') || !mentions(cell.rawValue) || !Object.prototype.hasOwnProperty.call(cells, key)) continue;
      const next = rewrite(cell.rawValue, ...splitKey(key));
      if (next !== cell.rawValue) (changed ??= []).push([key, { ...cell, rawValue: next }]);
    }
    if (!changed) return;
    const target = cellsOf(sheet.id);
    for (const [key, cell] of changed) target.set(...splitKey(key), cell);
  };
  const setRules = (id: string, rules: readonly ConditionalFormatRule[]): void => {
    const d = draft(id).sheet;
    if (rules.length > 0) d.conditionalFormats = [...rules];
    else delete d.conditionalFormats;
  };

  const setObjects = (id: string, objects: SheetObjects): void => storeObjects(draft(id).sheet, objects);

  /** Rewrite the formulas the objects of a sheet hold. */
  const rewriteObjects = (sheet: WorkbookSheet, rewrite: (formula: string, at?: { row: number; col: number }) => string): void => {
    const objects = objectsOf(sheet);
    const after = mapSheetObjectFormulas(objects, rewrite);
    if (after !== objects) setObjects(sheet.id, after);
  };

  /** Rewrite every formula of the workbook: cells of every sheet, names, conditional formats, objects. */
  const rewriteEverywhere = (rewrite: (formula: string) => string, mentions: (formula: string) => boolean): void => {
    for (const sheet of [...sheets]) {
      rewriteFormulas(sheet, mentions, rewrite);
      const rules = sheet.conditionalFormats ?? [];
      const after = mapRuleFormulas(rules, rewrite);
      if (after !== rules) setRules(sheet.id, after);
      rewriteObjects(sheet, rewrite);
    }
    if (names.some((n) => n.refersTo !== rewrite(n.refersTo))) {
      for (const n of ownNames()) n.refersTo = rewrite(n.refersTo);
    }
  };

  /** Whether a name is a table's, anywhere in the workbook. */
  const isTable = (name: string): boolean => sheets.some((s) => s.tables?.some((t) => sameTableName(t.name, name)));

  /** `rewriteEverywhere()` for a rewrite that depends on where the formula is. */
  const rewriteTableUses = (by: FormulaRewrite): void => {
    for (const sheet of [...sheets]) {
      const { name } = sheet;
      const at = (formula: string, cell?: { row: number; col: number }): string =>
        by.mentions(formula) ? by.rewrite(formula, { sheet: name, ...cell }) : formula;
      rewriteFormulas(sheet, by.mentions, (f, row, col) => by.rewrite(f, { sheet: name, row, col }));
      const rules = sheet.conditionalFormats ?? [];
      const after = rules.map((rule) => mapRuleFormulas([rule], (f) => at(f, rule.range.start))[0]);
      if (after.some((rule, i) => rule !== rules[i])) setRules(sheet.id, after);
      rewriteObjects(sheet, at);
    }
    if (names.some((n) => by.rewrite(n.refersTo, null) !== n.refersTo)) {
      for (const n of ownNames()) n.refersTo = by.rewrite(n.refersTo, null);
    }
  };

  const applyTable = (op: TableOperation): void => {
    const sheet = sheetOf(op, true);
    if (!sheet) return;
    if (op.type === 'setTable' && sheets.some((s) => s.id !== sheet.id && findObject(s.tables ?? [], op.table.id))) {
      return skip(op, `"${op.table.id}" is the id of a table on another sheet`);
    }
    const cells = drafts.get(sheet.id)?.cells;
    const change = applyTableOperation(
      op,
      {
        name: sheet.name,
        rows: sheet.rows,
        cols: sheet.cols,
        tables: sheet.tables ?? [],
        filter: sheet.filter?.range ?? null,
        cell: (row, col) => (cells ? cells.get(row, col) : sheet.cells[`${row}:${col}`]),
      },
      (name) => isTable(name) || names.some((n) => sameTableName(n.name, name))
    );
    if (typeof change === 'string') return skip(op, change);
    const filters = sheetFilters(sheet);
    // Formulas first: where they are in the table is where it was
    if (change.formulas) rewriteTableUses(change.formulas);
    const d = draft(sheet.id).sheet;
    setObjects(sheet.id, withList(objectsOf(d), 'tables', change.tables));
    if (change.header) {
      const { row, col, rawValue } = change.header;
      const grid = cellsOf(sheet.id);
      grid.set(row, col, { ...grid.get(row, col), rawValue });
    }
    // Filters of the sheet as it was, on its tables as they are now
    if (filters.length > 0) storeSheetFilters(d, filtersAfterTableChange(filters, change.tables));
  };

  /** Consecutive operations on the objects of one list, applied at once: thousands of merges are one action. */
  const applyObjects = (ops: readonly (SetObjectOperation | RemoveObjectOperation)[]): void => {
    const [first] = ops;
    const known = indexOf(first.sheet) >= 0 && !sheets[indexOf(first.sheet)].local;
    const sheet = known ? sheets[indexOf(first.sheet)] : undefined;
    if (!sheet) return ops.forEach((op) => void sheetOf(op, true));
    const list: readonly SheetObject[] = objectsOf(sheet)[first.list];
    const kind = objectKind(first.list);
    const had = new Set(list.map((o) => o.id));
    const after = new Map<string, SheetObject | null>();
    for (const op of ops) {
      if (op.type === 'setObject') {
        if (kind.fit(op.object, sheet.rows, sheet.cols) === op.object) after.set(op.object.id, jsonClone(op.object));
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
    if (next !== list) storeList(draft(sheet.id).sheet, first.list, next);
  };

  const sheetOf = (op: Operation & { sheet: string }, content: boolean): WorkbookSheet | undefined => {
    const i = indexOf(op.sheet);
    if (i < 0) return skip(op, `there is no sheet "${op.sheet}"`), undefined;
    const sheet = sheets[i];
    if (content && sheet.local) return skip(op, 'the sheet is local: its content is not shared'), undefined;
    return sheet;
  };

  const apply = (op: Exclude<Operation, SetObjectOperation | RemoveObjectOperation>): void => {
    switch (op.type) {
      case 'setCells': {
        const sheet = sheetOf(op, true);
        if (!sheet) return;
        const cells = cellsOf(sheet.id);
        for (const write of op.cells) {
          const [row, col] = splitKey(write.key);
          if (row >= sheet.rows || col >= sheet.cols) {
            skip(op, `${write.key} is outside the sheet`);
            continue;
          }
          const cell: WorkbookCell = { ...(cells.get(row, col) ?? { rawValue: '' }) };
          if (write.value !== undefined) cell.rawValue = write.value;
          if (write.format !== undefined || write.borders !== undefined) {
            const format = writtenFormat(cell.format, write);
            if (format) cell.format = format;
            else delete cell.format;
          }
          if (cell.rawValue === '' && !keepsEmptyCell(cell)) cells.delete(row, col);
          else cells.set(row, col, cell);
        }
        return;
      }
      case 'setColumnWidths': {
        const sheet = sheetOf(op, true);
        if (!sheet) return;
        const widths = new Map(sizesOf(sheet.colWidths));
        for (const { col, width } of op.columns) {
          if (col >= sheet.cols) skip(op, `column ${col} is outside the sheet`);
          else if (width === null) widths.delete(col);
          else widths.set(col, width);
        }
        setSizes(draft(sheet.id).sheet, 'colWidths', widths);
        return;
      }
      case 'setRowHeights': {
        const sheet = sheetOf(op, true);
        if (!sheet) return;
        const heights = new Map(sizesOf(sheet.rowHeights));
        for (const { row, height } of op.rows) {
          if (row >= sheet.rows) skip(op, `row ${row} is outside the sheet`);
          else if (height === null) heights.delete(row);
          else heights.set(row, height);
        }
        setSizes(draft(sheet.id).sheet, 'rowHeights', heights);
        return;
      }
      case 'setHidden': {
        const sheet = sheetOf(op, true);
        if (!sheet) return;
        setHidden(draft(sheet.id).sheet, op.axis, fitLines(op.ranges, op.axis === 'row' ? sheet.rows : sheet.cols));
        return;
      }
      case 'setDefaultSizes': {
        const sheet = sheetOf(op, true);
        if (!sheet) return;
        const d = draft(sheet.id).sheet;
        for (const [key, size] of [['defaultRowHeight', op.rowHeight], ['defaultColWidth', op.colWidth]] as const) {
          if (size === null) delete d[key];
          else if (size !== undefined) d[key] = size;
        }
        return;
      }
      case 'setFrozen': {
        const sheet = sheetOf(op, true);
        if (!sheet) return;
        const d = draft(sheet.id).sheet;
        setFrozen(d, Math.min(op.rows, sheet.rows - 1), Math.min(op.cols, sheet.cols - 1));
        return;
      }
      case 'setConditionalFormats': {
        const sheet = sheetOf(op, true);
        if (!sheet) return;
        const outside = op.rules.find((r) => r.range.end.row >= sheet.rows || r.range.end.col >= sheet.cols);
        if (outside) return skip(op, `the range of rule "${outside.id}" is outside the sheet`);
        setRules(sheet.id, jsonClone(op.rules));
        return;
      }
      case 'setSheetMeta': {
        const sheet = sheetOf(op, false);
        if (!sheet) return;
        const d = draft(sheet.id).sheet;
        if (op.meta) d.meta = jsonClone(op.meta);
        else delete d.meta;
        return;
      }
      case 'setTable':
      case 'removeTable':
      case 'renameTable':
      case 'renameTableColumn':
        return applyTable(op);
      case 'structure':
        return applyStructure(op);
      case 'sort':
        return applySort(op);
      case 'addSheet': {
        if (indexOf(op.sheet) >= 0) return skip(op, `there is already a sheet "${op.sheet}"`);
        const wrong = validateSheetName(op.name, sheets.map((s) => s.name));
        if (wrong) return skip(op, wrong);
        const sheet: WorkbookSheet = { id: op.sheet, name: op.name, rows: op.rows, cols: op.cols, cells: {} };
        if (op.local) sheet.local = true;
        else if (op.cells) sheet.cells = jsonClone(op.cells);
        if (op.meta) sheet.meta = jsonClone(op.meta);
        const index = Math.max(0, Math.min(Math.trunc(op.index), sheets.length));
        ownSheets().splice(index, 0, sheet);
        drafts.set(sheet.id, { sheet, cells: null });
        return;
      }
      case 'removeSheet': {
        const i = indexOf(op.sheet);
        if (i < 0) return skip(op, `there is no sheet "${op.sheet}"`);
        if (sheets.length === 1) return skip(op, 'a workbook needs at least one sheet');
        ownSheets().splice(i, 1);
        drafts.delete(op.sheet);
        // Names based on the sheet no longer have one
        if (names.some((n) => n.sheet === op.sheet)) {
          for (const n of ownNames()) if (n.sheet === op.sheet) n.sheet = null;
        }
        return;
      }
      case 'renameSheet': {
        const sheet = sheetOf(op, false);
        if (!sheet) return;
        const oldName = sheet.name;
        if (oldName === op.name) return;
        const wrong = validateSheetName(op.name, sheets.filter((s) => s !== sheet).map((s) => s.name));
        if (wrong) return skip(op, wrong);
        draft(sheet.id).sheet.name = op.name;
        rewriteEverywhere(
          (f) => renameSheetInFormula(f, oldName, op.name),
          () => true
        );
        return;
      }
      case 'moveSheet': {
        const from = indexOf(op.sheet);
        if (from < 0) return skip(op, `there is no sheet "${op.sheet}"`);
        const to = Math.max(0, Math.min(Math.trunc(op.index) || 0, sheets.length - 1));
        if (from === to) return;
        const list = ownSheets();
        const [sheet] = list.splice(from, 1);
        list.splice(to, 0, sheet);
        return;
      }
      case 'setName': {
        if (isTable(op.name)) return skip(op, `there is a table "${op.name}"`);
        const refersTo = op.refersTo.startsWith('=') ? op.refersTo : '=' + op.refersTo;
        const sheet = op.sheet !== null && indexOf(op.sheet) >= 0 ? op.sheet : null;
        const list = ownNames();
        const existing = list.find((n) => foldCase(n.name) === foldCase(op.name));
        if (existing) Object.assign(existing, { name: op.name, refersTo, sheet });
        else list.push({ name: op.name, refersTo, sheet });
        return;
      }
      case 'removeName': {
        const i = names.findIndex((n) => foldCase(n.name) === foldCase(op.name));
        if (i < 0) return skip(op, `there is no name "${op.name}"`);
        ownNames().splice(i, 1);
        return;
      }
      case 'renameName': {
        const i = names.findIndex((n) => foldCase(n.name) === foldCase(op.name));
        if (i < 0) return skip(op, `there is no name "${op.name}"`);
        const renamed = foldCase(op.name) !== foldCase(op.newName);
        if (renamed && names.some((n) => foldCase(n.name) === foldCase(op.newName))) {
          return skip(op, `there is already a name "${op.newName}"`);
        }
        if (isTable(op.newName)) return skip(op, `there is a table "${op.newName}"`);
        const [old] = ownNames().splice(i, 1);
        if (renamed) {
          isFunction ??= functionTest(options.functions);
          const lower = foldCase(op.name);
          const test = isFunction;
          rewriteEverywhere(
            (f) => renameNameInFormula(f, op.name, op.newName, test),
            (f) => foldCase(f).includes(lower)
          );
        }
        // As the grid does it: the old name goes, the new one is defined (last)
        const def = { ...old, name: op.newName };
        if (renamed) def.refersTo = renameNameInFormula(old.refersTo, op.name, op.newName, isFunction!);
        ownNames().push(def);
        return;
      }
    }
  };

  const applyStructure = (op: StructureOperation): void => {
    const sheet = sheetOf(op, true);
    if (!sheet) return;
    const { axis, kind, index, count } = op;
    const change: StructureChange = { axis, kind, index, count };
    const size = axis === 'row' ? sheet.rows : sheet.cols;
    if (kind === 'insert' ? index > size : index + count > size) return skip(op, `${index}+${count} is outside the sheet`);
    if (kind === 'delete' && count >= size) return skip(op, 'at least one row and column must remain');
    const d = draft(sheet.id);
    const s = d.sheet;
    const name = s.name;

    // The sheet's own cells move, and its formulas follow
    const grid = cellsOf(s.id);
    if (axis === 'row') {
      if (kind === 'insert') grid.insertRows(index, count);
      else grid.deleteRows(index, count);
    } else grid.moveColumns((col) => shiftIndex(col, change));
    grid.forEach((row, col, cell) => {
      if (!cell.rawValue.startsWith('=')) return;
      const rawValue = adjustFormulaForStructureChange(cell.rawValue, change, { formulaSheet: name });
      if (rawValue !== cell.rawValue) grid.set(row, col, { ...cell, rawValue });
    });

    // The freeze line follows the content; both counts end up effective ones
    const frozenRows = Math.min(s.frozenRows ?? 0, s.rows - 1);
    const frozenCols = Math.min(s.frozenCols ?? 0, s.cols - 1);
    const delta = kind === 'insert' ? count : -count;
    if (axis === 'row') s.rows += delta;
    else s.cols += delta;
    setFrozen(
      s,
      axis === 'row' ? Math.min(frozenAfterStructureChange(frozenRows, change), s.rows - 1) : Math.min(frozenRows, s.rows - 1),
      axis === 'col' ? Math.min(frozenAfterStructureChange(frozenCols, change), s.cols - 1) : Math.min(frozenCols, s.cols - 1)
    );
    const sizes = axis === 'row' ? 'rowHeights' : 'colWidths';
    if (s[sizes]) setSizes(s, sizes, sizesAfterStructureChange(new Map(sizesOf(s[sizes])), change));
    const hidden = axis === 'row' ? s.hiddenRows : s.hiddenCols;
    if (hidden) setHidden(s, axis, hiddenAfterStructureChange(hidden, change, size));
    const objects = objectsOf(s);
    const objectsAfter = adjustSheetObjects(objects, change, name);
    const filters = sheetFilters(s);
    if (filters.length > 0) storeSheetFilters(s, filtersAfterStructureChange(filters, change, objects.tables, objectsAfter.tables));
    const rules = s.conditionalFormats ?? [];
    const rulesAfter = adjustRulesForStructureChange(rules, change, name);
    if (rulesAfter !== rules) setRules(s.id, rulesAfter);
    if (objectsAfter !== objects) setObjects(s.id, objectsAfter);
    for (const { row, col, rawValue } of insertedHeaders(objectsAfter.tables, change, (r, c) => grid.get(r, c))) grid.set(row, col, { rawValue });

    // Formulas on other sheets, their rules and the defined names that refer to this sheet
    for (const other of [...sheets]) {
      if (other.id === s.id) continue;
      const rewrite = (f: string) => adjustFormulaForStructureChange(f, change, { formulaSheet: other.name, changedSheet: name });
      // Only a sheet-qualified reference can point here
      rewriteFormulas(other, (f) => f.includes('!'), rewrite);
      const otherRules = other.conditionalFormats ?? [];
      const after = mapRuleFormulas(otherRules, rewrite);
      if (after !== otherRules) setRules(other.id, after);
      rewriteObjects(other, rewrite);
    }
    const nameOf = new Map(sheets.map((x) => [x.id, x.name]));
    const moveName = (n: WorkbookName) =>
      adjustFormulaForStructureChange(n.refersTo, change, { formulaSheet: (n.sheet !== null && nameOf.get(n.sheet)) || '', changedSheet: name });
    if (names.some((n) => moveName(n) !== n.refersTo)) {
      for (const n of ownNames()) n.refersTo = moveName(n);
    }
  };

  const applySort = (op: SortOperation): void => {
    const sheet = sheetOf(op, true);
    if (!sheet) return;
    const { range } = op;
    if (range.end.row >= sheet.rows || range.end.col >= sheet.cols) return skip(op, 'the range is outside the sheet');
    const cells = cellsOf(sheet.id);
    // Every write is worked out from the cells as they were before the sort
    const writes: Array<[number, number, WorkbookCell | undefined]> = [];
    op.order.forEach((src, i) => {
      const target = op.targets[i];
      if (src === target) return;
      for (let c = range.start.col; c <= range.end.col; c++) {
        const source = cells.get(src, c);
        let moved: WorkbookCell | undefined;
        if (source) {
          moved = { ...source };
          if (source.rawValue.startsWith('=')) moved.rawValue = shiftFormulaReferences(source.rawValue, target - src, 0);
        }
        const after = sortedCell<WorkbookCell>(moved, cells.get(target, c), () => ({ rawValue: '' }));
        writes.push([target, c, after && (after.rawValue !== '' || keepsEmptyCell(after)) ? after : undefined]);
      }
    });
    for (const [row, col, cell] of writes) {
      if (cell) cells.set(row, col, cell);
      else cells.delete(row, col);
    }
    const objects = objectsOf(sheet);
    const objectsAfter = permuteSheetObjects(objects, op);
    if (objectsAfter !== objects) setObjects(sheet.id, objectsAfter);
  };

  for (const { ops } of list) {
    for (let i = 0; i < ops.length; ) {
      const op = ops[i];
      if (op.type !== 'setObject' && op.type !== 'removeObject') {
        apply(op);
        i++;
        continue;
      }
      const run: Array<SetObjectOperation | RemoveObjectOperation> = [];
      for (; i < ops.length; i++) {
        const next = ops[i];
        if ((next.type !== 'setObject' && next.type !== 'removeObject') || next.sheet !== op.sheet || next.list !== op.list) break;
        run.push(next);
      }
      applyObjects(run);
    }
  }

  if (!sheetsOwned && !namesOwned) return workbook;
  const out: Workbook = { ...workbook, sheets };
  for (const d of drafts.values()) {
    if (d.cells) d.sheet.cells = d.cells.toRecord();
  }
  out.version = requiredVersion(sheets);
  if (names.length > 0) out.names = names;
  else delete out.names;
  return out;
}

function setFrozen(sheet: WorkbookSheet, rows: number, cols: number): void {
  if (rows > 0) sheet.frozenRows = rows;
  else delete sheet.frozenRows;
  if (cols > 0) sheet.frozenCols = cols;
  else delete sheet.frozenCols;
}

/** Stored sizes of rows or columns by index. */
function sizesOf(sizes: Record<string, number> = {}): Array<[number, number]> {
  return Object.entries(sizes).map(([line, size]) => [Number(line), size]);
}

function setSizes(sheet: WorkbookSheet, key: 'colWidths' | 'rowHeights', sizes: ReadonlyMap<number, number>): void {
  if (sizes.size === 0) delete sheet[key];
  else sheet[key] = Object.fromEntries([...sizes].sort((a, b) => a[0] - b[0]).map(([line, size]) => [String(line), size]));
}

function setHidden(sheet: WorkbookSheet, axis: 'row' | 'col', lines: readonly LineRange[]): void {
  const key = axis === 'row' ? 'hiddenRows' : 'hiddenCols';
  if (lines.length > 0) sheet[key] = [...lines];
  else delete sheet[key];
}
