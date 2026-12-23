/** What a user does with pivot tables, as commands. */
import type { SheetPivot } from '../types.js';
import type { CellWrite, Operation } from '../collab/operation-types.js';
import { findObject } from '../objects/collection.js';
import type { Command, WorkbookView } from '../objects/command.js';
import { adjustFormulaForStructureChange } from '../utils/references.js';
import { PIVOTS } from './pivot.js';

/**
 * Write a pivot table's formula into its cell, with what is beside it. The
 * formula follows rows and columns inserted before the command is made:
 * `view` tells the names of the sheets it refers to.
 */
export function putPivot(view: WorkbookView, sheetId: string, pivot: SheetPivot, formula: string): Command {
  return {
    sheet: sheetId,
    plan(current) {
      const sheet = current.sheet(sheetId);
      if (!sheet || !PIVOTS.fit(pivot, sheet.rows, sheet.cols)) return null;
      const { pivots } = sheet.objects();
      // A cell has one pivot table: this one takes the place of another there
      const replaced = pivots.filter((p) => p.id !== pivot.id && p.cell.row === pivot.cell.row && p.cell.col === pivot.cell.col);
      if (!findObject(pivots, pivot.id) && pivots.length - replaced.length >= PIVOTS.limit) return null;
      const key = `${pivot.cell.row}:${pivot.cell.col}`;
      const ops: Operation[] = replaced.map(({ id }) => ({ type: 'removeObject', sheet: sheetId, list: 'pivots', id }));
      ops.push({ type: 'setObject', sheet: sheetId, list: 'pivots', object: pivot });
      if (sheet.cell(key)?.rawValue !== formula) ops.push({ type: 'setCells', sheet: sheetId, cells: [{ key, value: formula }] });
      return ops;
    },
    follow(sheet, change) {
      const moved = sheet === sheetId ? PIVOTS.adjust(pivot, change, '') : pivot;
      const scope = { formulaSheet: view.sheet(sheetId)?.name, changedSheet: view.sheet(sheet)?.name };
      return moved && putPivot(view, sheetId, moved, adjustFormulaForStructureChange(formula, change, scope));
    },
  };
}

/** Remove a pivot table: its formula (unless only what is beside it should go) and its object. */
export function removePivot(sheetId: string, pivotId: string, formula: boolean): Command {
  return {
    sheet: sheetId,
    plan(view) {
      const pivot = findObject(view.sheet(sheetId)?.objects().pivots ?? [], pivotId);
      if (!pivot) return null;
      const cells: CellWrite[] = [{ key: `${pivot.cell.row}:${pivot.cell.col}`, value: '' }];
      const object: Operation = { type: 'removeObject', sheet: sheetId, list: 'pivots', id: pivotId };
      return formula ? [{ type: 'setCells', sheet: sheetId, cells }, object] : [object];
    },
  };
}

/** Write cells of a sheet. */
export function writeCells(sheetId: string, cells: CellWrite[]): Command {
  return { sheet: sheetId, plan: (view) => (view.sheet(sheetId) ? [{ type: 'setCells', sheet: sheetId, cells }] : null) };
}
