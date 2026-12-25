/**
 * What replacing, moving and sorting make of the cells of a sheet, as the
 * grid keeps them for undo: whole cells before and after.
 */
import { type CellCoord, type CellData, type GridData, cellKey, formatsEqual, keepsEmptyCell, parseKey } from '../types.js';
import { cloneCell, sortedCell, storedCell } from '../utils/cells.js';
import { type StructureChange, adjustFormulaForStructureChange } from '../utils/references.js';
import { shiftFormula } from './formula-text.js';
import type { SelectionSnapshot, StructureCellDelta } from './state-types.js';

/** Whether two cells have the same of what the user can change. */
const sameCell = (a: CellData, b: CellData): boolean =>
  a.rawValue === b.rawValue && formatsEqual(a.format, b.format) && !!a.readOnly === !!b.readOnly && a.unlocked === b.unlocked;

/**
 * A sheet's cells replaced by a host's: copies of the stored part of each,
 * unchanged ones keeping what was computed for them, and the keys that
 * changed (added, removed, or with another value or format).
 */
export function incomingCells(oldData: GridData, incoming: GridData): { data: GridData; changedKeys: string[] } {
  // Clone each cell so internal mutations (recalc, number formatting) never
  // leak into the caller's objects, and caller mutations never leak in.
  const newData: GridData = new Map();
  for (const [key, cell] of incoming) {
    // Spilled values are recomputed, never imported
    const stored = storedCell(cell);
    if (stored) newData.set(key, cloneCell(stored));
  }

  // Diff old vs new to collect changed keys for future targeted recalc
  const changedKeys: string[] = [];

  // Keys in new data that are different or absent in old data
  for (const [key, cell] of newData) {
    const oldCell = oldData.get(key);
    if (
      !oldCell ||
      oldCell.rawValue !== cell.rawValue ||
      !formatsEqual(oldCell.format, cell.format)
    ) {
      changedKeys.push(key);
      // What the caller's copy says it spills or holds is recomputed
      delete cell.spill;
      delete cell.array;
      delete cell.spilledFrom;
    } else {
      // Unchanged cells keep their computed values; the caller's copy may
      // carry a placeholder displayValue (e.g. '' for formulas).
      cell.displayValue = oldCell.displayValue;
      cell.type = oldCell.type;
      if (oldCell.spill) cell.spill = oldCell.spill;
      else delete cell.spill;
      if (oldCell.array) cell.array = oldCell.array;
      else delete cell.array;
      // A formatted cell that shows a spilled value still does
      if (oldCell.spilledFrom !== undefined && cell.rawValue === '') cell.spilledFrom = oldCell.spilledFrom;
    }
  }

  // Keys in old data that are absent in new data (deleted)
  for (const key of oldData.keys()) {
    if (!newData.has(key)) {
      changedKeys.push(key);
    }
  }
  return { data: newData, changedKeys };
}

/** Before/after state of every cell a row/column insertion or deletion changes. */
export function structureCells(change: StructureChange, data: GridData, sheetName: string): StructureCellDelta[] {
  const { axis, kind, index, count } = change;
  const next: GridData = new Map();
  /** What a deletion takes from the sheet: cells, and formulas that it rewrites */
  const destroyed = new Set<string>();
  for (const [key, shown] of data) {
    // Spilled values don't move: their formula does, and spills again
    const cell = storedCell(shown);
    if (!cell) continue;
    const { row, col } = parseKey(key);
    const p = axis === 'row' ? row : col;
    let moved = p;
    if (kind === 'insert') {
      if (p >= index) moved = p + count;
    } else if (p >= index + count) {
      moved = p - count;
    } else if (p >= index) {
      destroyed.add(key);
      continue;
    }
    const copy = cloneCell(cell);
    copy.rawValue = adjustFormulaForStructureChange(cell.rawValue, change, { formulaSheet: sheetName });
    if (kind === 'delete' && copy.rawValue !== cell.rawValue) destroyed.add(key);
    next.set(axis === 'row' ? cellKey(moved, col) : cellKey(row, moved), copy);
  }

  const cells: StructureCellDelta[] = [];
  for (const id of new Set([...data.keys(), ...next.keys()])) {
    const before = storedCell(data.get(id));
    const after = next.get(id);
    if (!before && !after) continue;
    // Recorded also where what moves there is equal: undo has to put it back
    if (!destroyed.has(id) && before && after && sameCell(before, after)) continue;
    cells.push({ id, before: before && cloneCell(before), after });
  }
  return cells;
}

/**
 * Selection after a structure change: the same cells by position, clamped
 * to the new size. A selection of whole rows (or columns) stays whole.
 */
export function remapSelection(
  snapshot: SelectionSnapshot,
  rowsBefore: number,
  colsBefore: number,
  rowsAfter: number,
  colsAfter: number
): SelectionSnapshot {
  const minCol = Math.min(snapshot.anchor.col, snapshot.head.col);
  const maxCol = Math.max(snapshot.anchor.col, snapshot.head.col);
  const minRow = Math.min(snapshot.anchor.row, snapshot.head.row);
  const maxRow = Math.max(snapshot.anchor.row, snapshot.head.row);
  const fullWidth = minCol === 0 && maxCol === colsBefore - 1;
  const fullHeight = minRow === 0 && maxRow === rowsBefore - 1;
  const remap = (c: CellCoord): CellCoord => ({
    row: fullHeight && c.row === rowsBefore - 1 ? rowsAfter - 1 : Math.min(c.row, rowsAfter - 1),
    col: fullWidth && c.col === colsBefore - 1 ? colsAfter - 1 : Math.min(c.col, colsAfter - 1),
  });
  return {
    anchor: remap(snapshot.anchor),
    head: remap(snapshot.head),
    active: snapshot.active
      ? { row: Math.min(snapshot.active.row, rowsAfter - 1), col: Math.min(snapshot.active.col, colsAfter - 1) }
      : null,
  };
}

/** Before/after state of every cell in columns `c0..c1` that the sort changes. */
export function sortCells(
  order: number[],
  targets: number[],
  c0: number,
  c1: number,
  data: GridData
): StructureCellDelta[] {
  const cells: StructureCellDelta[] = [];
  const to = new Map(order.map((src, i) => [src, targets[i]]));
  order.forEach((src, i) => {
    const target = targets[i];
    if (src === target) return;
    for (let c = c0; c <= c1; c++) {
      const id = cellKey(target, c);
      const before = storedCell(data.get(id));
      const source = storedCell(data.get(cellKey(src, c)));
      let moved: CellData | undefined;
      if (source) {
        moved = cloneCell(source);
        moved.rawValue = shiftFormula(source.rawValue, target - src, 0);
      }
      // Borders belong to the place, not to what is in it
      let after = sortedCell<CellData>(moved, before, () => ({ rawValue: '', displayValue: '', type: 'text' }));
      if (after && after.rawValue === '' && !keepsEmptyCell(after)) after = undefined;
      if (!before && !after) continue;
      // Where an equal cell comes, only a formula whose references leave the sheet: undo has to put it back
      const lost = () => before!.rawValue.startsWith('=') && shiftFormula(before!.rawValue, (to.get(target) ?? target) - target, 0).includes('#REF!');
      if (before && after && sameCell(before, after) && !lost()) continue;
      cells.push({ id, before: before && cloneCell(before), after });
    }
  });
  return cells;
}
