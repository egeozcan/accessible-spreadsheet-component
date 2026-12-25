/** Goal seek on a workbook's cells: the function `goalSeek()` searches, from the engine. */
import type { GoalSeekProblem } from '../whatif/goal-seek.js';
import type { CellData } from '../types.js';
import type { EngineCell, FormulaEngine } from './formula-engine.js';

export interface CellGoal {
  /** The cell with the formula that should have a value */
  cell: EngineCell;
  /** That value */
  goal: number;
  /** The cell to change, which holds a number or nothing */
  changing: EngineCell;
  maxSteps?: number;
  tolerance?: number;
}

export type CellGoalProblem = 'no-formula' | 'changing-formula' | 'changing-text';

/**
 * The search for a cell's goal, starting from the number the changing cell
 * has now (0 when it is blank), or why there can be none. Nothing in the
 * engine changes while it runs; the engine's deadline applies to each step.
 */
export function cellGoal(engine: Pick<FormulaEngine, 'getSheetData' | 'cellValue' | 'evaluateWith'>, { cell, goal, changing, maxSteps, tolerance }: CellGoal): GoalSeekProblem | CellGoalProblem {
  const stored = ({ key, sheet }: EngineCell): CellData | undefined => engine.getSheetData(sheet).get(key);
  if (!stored(cell)?.rawValue.startsWith('=')) return 'no-formula';
  const now = stored(changing);
  if (now?.rawValue.startsWith('=') || now?.spilledFrom !== undefined) return 'changing-formula';
  const start = engine.cellValue(changing.key, changing.sheet) ?? 0;
  if (typeof start !== 'number') return 'changing-text';
  const f = (x: number): number | null => {
    const value = engine.evaluateWith([{ ...changing, value: x }], cell);
    return typeof value === 'number' ? value : null;
  };
  return { f, goal, start, ...(maxSteps !== undefined ? { maxSteps } : {}), ...(tolerance !== undefined ? { tolerance } : {}) };
}
