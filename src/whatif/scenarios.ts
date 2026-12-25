/** Scenarios as stored: named input values for a sheet's cells. And their summary, computed through a callback. */
import type { CellCoord, CellValue, ScenarioCell, SelectionRange, SheetScenario } from '../types.js';
import { coordToRef } from '../types.js';
import { field, isRecord } from '../objects/collection.js';
import type { SheetView } from '../objects/command.js';
import { fieldReader } from '../objects/fields.js';
import type { NormalizeContext, ObjectKind } from '../objects/kind.js';
import { type StructureChange, adjustFormulaForStructureChange, shiftIndex } from '../utils/references.js';

export type { ScenarioCell, SheetScenario };

/** How many cells a scenario may fill in, as in Excel. */
export const MAX_SCENARIO_CELLS = 32;
export const MAX_SCENARIO_NAME = 255;
export const MAX_SCENARIO_COMMENT = 2000;

const keyOf = ({ row, col }: CellCoord): string => `${row}:${col}`;
const sameCell = (a: CellCoord, b: CellCoord): boolean => a.row === b.row && a.col === b.col;

function normalizeCells(input: unknown, ctx: NormalizeContext): ScenarioCell[] | null {
  const path = `${ctx.path}.cells`;
  if (!Array.isArray(input) || input.length === 0 || input.length > MAX_SCENARIO_CELLS) {
    return ctx.problem(path, `must be a list of 1 to ${MAX_SCENARIO_CELLS} cells`), null;
  }
  const inside = (v: unknown, size: number): v is number => Number.isInteger(v) && (v as number) >= 0 && (v as number) < size;
  const seen = new Set<string>();
  const cells: ScenarioCell[] = [];
  input.forEach((entry: unknown, i) => {
    const at = `${path}[${i}]`;
    if (!isRecord(entry)) return ctx.problem(at, 'must be an object');
    const cell = field(entry, 'cell');
    const row = isRecord(cell) ? field(cell, 'row') : undefined;
    const col = isRecord(cell) ? field(cell, 'col') : undefined;
    if (!inside(row, ctx.rows) || !inside(col, ctx.cols)) return ctx.problem(`${at}.cell`, 'must be a cell of the sheet');
    if (seen.has(keyOf({ row, col }))) return ctx.problem(`${at}.cell`, 'is in the scenario twice');
    seen.add(keyOf({ row, col }));
    const value = ctx.check.text(field(entry, 'value'), `${at}.value`, ctx.formulaLength);
    if (value !== undefined) cells.push({ cell: { row, col }, value });
  });
  return cells.length === input.length ? cells : null;
}

function normalize(input: unknown, ctx: NormalizeContext): SheetScenario | null {
  if (!isRecord(input)) return ctx.problem(ctx.path, 'must be an object'), null;
  const read = fieldReader(input, ctx);
  const id = read.id();
  const name = ctx.check.text(field(input, 'name'), `${ctx.path}.name`, MAX_SCENARIO_NAME);
  if (name !== undefined && name.trim() === '') return ctx.problem(`${ctx.path}.name`, 'must not be blank'), null;
  const comment = read.text('comment', MAX_SCENARIO_COMMENT);
  const cells = normalizeCells(field(input, 'cells'), ctx);
  if (id === undefined || name === undefined || !cells) return null;
  return { id, name, ...(comment ? { comment } : {}), cells };
}

/** The scenario with its cells mapped, null dropping one; the same when none changes, null when none is left. */
function mapCells(scenario: SheetScenario, map: (cell: ScenarioCell) => ScenarioCell | null): SheetScenario | null {
  let changed = false;
  const cells = scenario.cells.flatMap((cell) => {
    const next = map(cell);
    if (next !== cell) changed = true;
    return next ? [next] : [];
  });
  if (!changed) return scenario;
  return cells.length > 0 ? { ...scenario, cells } : null;
}

function adjust(scenario: SheetScenario, change: StructureChange, sheet: string): SheetScenario | null {
  const axis = change.axis === 'row' ? 'row' : 'col';
  return mapCells(scenario, (entry) => {
    const to = shiftIndex(entry.cell[axis], change);
    if (to === null) return null;
    const value = adjustFormulaForStructureChange(entry.value, change, { formulaSheet: sheet });
    if (to === entry.cell[axis] && value === entry.value) return entry;
    return { cell: { ...entry.cell, [axis]: to }, value };
  });
}

export const SCENARIOS: ObjectKind<SheetScenario> = {
  key: 'scenarios',
  limit: 251,
  lastWriterWins: true,
  normalize,
  adjust,
  fit: (scenario, rows, cols) => mapCells(scenario, (entry) => (entry.cell.row < rows && entry.cell.col < cols ? entry : null)),
  mapFormulas: (scenario, map) =>
    mapCells(scenario, (entry) => {
      const value = entry.value.startsWith('=') ? map(entry.value, entry.cell) : entry.value;
      return value === entry.value ? entry : { ...entry, value };
    })!,
};

export type ScenarioNameProblem = 'empty' | 'too-long' | 'taken';

/**
 * What is wrong with a name for a scenario among a sheet's others. Taken
 * names are the dialog's concern: co-editors may each add a "Best case".
 */
export function scenarioNameProblem(name: string, others: readonly SheetScenario[]): ScenarioNameProblem | null {
  const wanted = name.trim();
  if (wanted === '') return 'empty';
  if (wanted.length > MAX_SCENARIO_NAME) return 'too-long';
  return others.some((o) => o.name.trim().toUpperCase() === wanted.toUpperCase()) ? 'taken' : null;
}

/** The cells of a selection with what they hold now, for a new scenario; null when there are more than one can have. */
export function scenarioCellsIn(sheet: SheetView, ranges: readonly SelectionRange[]): ScenarioCell[] | null {
  const cells = new Map<string, ScenarioCell>();
  for (const { start, end } of ranges) {
    for (let row = start.row; row <= end.row; row++) {
      for (let col = start.col; col <= end.col; col++) {
        const key = `${row}:${col}`;
        cells.set(key, { cell: { row, col }, value: sheet.cell(key)?.rawValue ?? '' });
        if (cells.size > MAX_SCENARIO_CELLS) return null;
      }
    }
  }
  return [...cells.values()];
}

/** Cells as a user writes them: `B2:B4, D1`, blocks as ranges in the order the cells are in. */
export function cellList(cells: readonly CellCoord[]): string {
  const blocks: SelectionRange[] = [];
  /** Whether a block goes on in the next one: side by side, or one below the other */
  const joins = (a: SelectionRange, b: SelectionRange): boolean =>
    (a.start.row === b.start.row && a.end.row === b.end.row && a.end.col + 1 === b.start.col) ||
    (a.start.col === b.start.col && a.end.col === b.end.col && a.end.row + 1 === b.start.row);
  for (const cell of cells) {
    blocks.push({ start: cell, end: cell });
    while (blocks.length > 1 && joins(blocks[blocks.length - 2], blocks[blocks.length - 1])) {
      const { end } = blocks.pop()!;
      blocks[blocks.length - 1] = { start: blocks[blocks.length - 1].start, end };
    }
  }
  return blocks.map(({ start, end }) => (sameCell(start, end) ? coordToRef(start) : `${coordToRef(start)}:${coordToRef(end)}`)).join(', ');
}

export interface ScenarioSummaryLabels {
  title: string;
  currentValues: string;
  comment: string;
  changingCells: string;
  resultCells: string;
}

export interface ScenarioSummaryRow {
  kind: 'title' | 'header' | 'comment' | 'section' | 'input' | 'result';
  /** The label, the value as things are now, and one per scenario; only the label for a title and a section */
  cells: CellValue[];
  /** input, result: the cell whose values these are, for its number format */
  cell?: CellCoord;
}

export interface ScenarioSummaryOptions {
  scenarios: readonly SheetScenario[];
  /** Cells to compare; none for the inputs alone */
  results: readonly CellCoord[];
  labels: ScenarioSummaryLabels;
  /** What cells give with a scenario's values in the sheet (`FormulaEngine.evaluateWith()`), none for things as they are */
  evaluate: (values: readonly ScenarioCell[], cells: readonly CellCoord[]) => CellValue[];
  /** What a cell is called (its defined name); default its reference */
  nameOf?: (cell: CellCoord) => string | undefined;
}

/**
 * The rows of a scenario summary, as Excel's: every cell a scenario fills in,
 * then the results, for the sheet as it is and for each scenario. Values, not
 * formulas: a summary doesn't follow later changes.
 */
export function scenarioSummary({ scenarios, results, labels, evaluate, nameOf }: ScenarioSummaryOptions): ScenarioSummaryRow[] {
  const byKey = new Map(scenarios.flatMap((s) => s.cells.map(({ cell }) => [keyOf(cell), cell] as const)));
  const inputs = [...byKey.values()].sort((a, b) => a.row - b.row || a.col - b.col);
  const cells = [...inputs, ...results];
  const columns = [[], ...scenarios.map((s) => s.cells)].map((values) => evaluate(values, cells));
  const rowOf = (kind: 'input' | 'result', first: number) => (cell: CellCoord, i: number): ScenarioSummaryRow => ({
    kind,
    cells: [nameOf?.(cell) ?? coordToRef(cell), ...columns.map((values) => values[first + i])],
    cell,
  });
  const rows: ScenarioSummaryRow[] = [
    { kind: 'title', cells: [labels.title] },
    { kind: 'header', cells: ['', labels.currentValues, ...scenarios.map((s) => s.name)] },
  ];
  if (scenarios.some((s) => s.comment)) rows.push({ kind: 'comment', cells: [labels.comment, '', ...scenarios.map((s) => s.comment ?? '')] });
  rows.push({ kind: 'section', cells: [labels.changingCells] }, ...inputs.map(rowOf('input', 0)));
  if (results.length > 0) rows.push({ kind: 'section', cells: [labels.resultCells] }, ...results.map(rowOf('result', inputs.length)));
  return rows;
}
