/**
 * The `=TABLE(…)` formula for a range the user selected: the values above
 * and to the left with the formulas, as Excel's data table dialog takes it.
 */
import { type CellCoord, type SelectionRange, coordToRef } from '../types.js';
import { inRange } from '../objects/collection.js';
import { parseFormula } from '../engine/parser.js';
import type { SheetView, WorkbookView } from '../objects/command.js';
import { type NoRoom, roomProblem } from '../objects/region.js';

/** A cell the table fills in; `sheet` is the id of its sheet, when it may be another. */
export type DataTableInput = CellCoord & { sheet?: string };

export interface DataTableInputs {
  /** The cell that takes the values above the results */
  row?: DataTableInput | null;
  /** The cell that takes the values to the left of the results */
  col?: DataTableInput | null;
}

export type DataTableProblem =
  /** The selection has no room for results: it needs two rows and two columns */
  | { problem: 'too-small' }
  | { problem: 'no-input' }
  /** An input is on another sheet than the table */
  | { problem: 'input-sheet'; input: 'row' | 'col' }
  /** An input is a cell of the selection itself */
  | { problem: 'input-inside'; input: 'row' | 'col' }
  /** There is no formula where it has to be: in the corner, or in the row or column at `range` */
  | { problem: 'no-formula'; range: SelectionRange }
  /** There are no values for an input at `range` */
  | { problem: 'no-values'; input: 'row' | 'col'; range: SelectionRange }
  /** Something is where the results go */
  | { problem: 'occupied'; room: NoRoom };

export interface DataTable {
  /** The first cell of the results, where the formula goes */
  cell: CellCoord;
  formula: string;
}

function* cellsOf({ start, end }: SelectionRange): Generator<CellCoord> {
  for (let row = start.row; row <= end.row; row++) for (let col = start.col; col <= end.col; col++) yield { row, col };
}

/** Whether a cell holds the formula of a data table. */
export const isDataTable = (rawValue: string): boolean => /^=\s*TABLE\s*\(/i.test(rawValue);

/**
 * The input cells of a data table's formula as references or names, null for
 * one that is left out. Null when it is no data table, or a formula written
 * by hand works its inputs out.
 */
export function readDataTable(formula: string): { row: string | null; col: string | null } | null {
  if (!isDataTable(formula)) return null;
  let node;
  try {
    node = parseFormula(formula.slice(1));
  } catch {
    return null;
  }
  if (node.t !== 'call' || node.name.toUpperCase() !== 'TABLE') return null;
  const inputs = [node.args[0], node.args[1]].map((arg) => {
    if (!arg) return null;
    if (arg.t === 'name') return arg.name;
    return arg.t === 'ref' && arg.ref.kind === 'cell' ? coordToRef(arg.ref.start) : undefined;
  });
  if (inputs.includes(undefined) || inputs.every((input) => input === null)) return null;
  return { row: inputs[0] ?? null, col: inputs[1] ?? null };
}

/**
 * The formula for the results inside `range`, or what is wrong with the
 * selection. `own` tells the cells of the data table that is changed;
 * without it, the results of one that starts at the same cell.
 */
export function dataTable(
  view: WorkbookView,
  sheet: SheetView,
  range: SelectionRange,
  inputs: DataTableInputs,
  own?: (cell: CellCoord) => boolean
): DataTable | DataTableProblem {
  const { start, end } = range;
  const cell = { row: start.row + 1, col: start.col + 1 };
  if (end.row < cell.row || end.col < cell.col) return { problem: 'too-small' };
  if (!inputs.row && !inputs.col) return { problem: 'no-input' };
  for (const input of ['row', 'col'] as const) {
    const given = inputs[input];
    if (!given) continue;
    if (given.sheet !== undefined && given.sheet !== sheet.id) return { problem: 'input-sheet', input };
    if (inRange(range, given.row, given.col)) return { problem: 'input-inside', input };
  }

  const raw = ({ row, col }: CellCoord): string => sheet.cell(`${row}:${col}`)?.rawValue ?? '';
  const filled = (at: CellCoord): boolean => raw(at) !== '' || view.isSpill(sheet.id, at);
  const anyFilled = (area: SelectionRange): boolean => [...cellsOf(area)].some(filled);
  const above: SelectionRange = { start: { row: start.row, col: cell.col }, end: { row: start.row, col: end.col } };
  const left: SelectionRange = { start: { row: cell.row, col: start.col }, end: { row: end.row, col: start.col } };
  const formulas = inputs.row && inputs.col ? { start, end: start } : inputs.row ? left : above;
  if (!anyFilled(formulas)) return { problem: 'no-formula', range: formulas };
  if (inputs.row && !anyFilled(above)) return { problem: 'no-values', input: 'row', range: above };
  if (inputs.col && !anyFilled(left)) return { problem: 'no-values', input: 'col', range: left };

  // Made again over an earlier one, whose results are no values in the way
  const again = isDataTable(raw(cell));
  own ??= (at) => again && ((at.row === cell.row && at.col === cell.col) || raw(at) === '');
  const [rows, cols] = [end.row - start.row, end.col - start.col];
  const room = roomProblem(view, sheet, cell, { rows, cols }, own);
  if (room) return { problem: 'occupied', room };

  // Left out, the size is as far as the cells beside it are filled
  const run = (count: number, more: boolean, at: (i: number) => CellCoord): boolean => {
    for (let i = 0; i < count; i++) if (!filled(at(i))) return false;
    return !more || !filled(at(count));
  };
  const rowsFit = run(rows, end.row + 1 < sheet.rows, (i) => ({ row: cell.row + i, col: start.col }));
  const colsFit = run(cols, end.col + 1 < sheet.cols, (i) => ({ row: start.row, col: cell.col + i }));
  const args = [inputs.row ? coordToRef(inputs.row) : '', inputs.col ? coordToRef(inputs.col) : ''];
  if (!rowsFit || !colsFit) args.push(rowsFit ? '' : String(rows));
  if (!colsFit) args.push(String(cols));
  return { cell, formula: `=TABLE(${args.join(',')})` };
}
