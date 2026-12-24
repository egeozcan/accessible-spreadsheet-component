/** `ValidationFormulas` over the engine: the same for the grid and for a workbook without one. */
import type { ValidationFormulas } from '../validation/check.js';
import type { FormulaEngine } from './formula-engine.js';

/** The formulas of rules on the sheet named `sheet`, computed on the workbook as it is. */
export function engineValidationFormulas(engine: FormulaEngine, sheet: string): ValidationFormulas {
  return { evaluate: (formula, at) => engine.evaluateArray(formula, sheet, { blanks: true, at }) };
}
