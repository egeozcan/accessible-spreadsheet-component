/** Validation rules over the engine: the same for the grid and for a workbook without one. */
import { type CellValue, type SheetValidation, parseKey } from '../types.js';
import { type ValidationFormulas, isAllowed } from '../validation/check.js';
import { ruleAt } from '../validation/rule.js';
import type { FormulaEngine } from './formula-engine.js';
import { type RangeValue, literalValue } from './values.js';

/**
 * The formulas of rules on the sheet named `sheet`, computed on the workbook
 * as it is. What names the same cells from everywhere (a list's source) is
 * read once, so make new ones when something changed.
 */
export function engineValidationFormulas(engine: Pick<FormulaEngine, 'evaluateArray' | 'referenceOf'>, sheet: string): ValidationFormulas {
  const known = new Map<string, RangeValue | string>();
  return {
    evaluate(formula, at) {
      const found = known.get(formula);
      if (found !== undefined) return found;
      const result = engine.evaluateArray(formula, sheet, { blanks: true, at });
      // `[@Region]` is another cell in every row
      if (!formula.includes('[') && engine.referenceOf(formula, sheet)) known.set(formula, result);
      return result;
    },
  };
}

/** What is to be written into a cell. */
export interface CellInput {
  key: string;
  rawValue: string;
}

/** A literal as `cellValue()` gives it. */
function valueOfLiteral(rawValue: string): CellValue {
  const value = literalValue(rawValue);
  if (value === undefined) return null;
  return value === Infinity || value === -Infinity ? { error: '#NUM!' } : (value as string | number | boolean);
}

const CONSTANT = /^=[+-]?(\d+(?:\.\d*)?|\.\d+)$/;

/** Whether what a rule allows is in the rule itself. */
function isConstant({ type, formula1, formula2 }: SheetValidation): boolean {
  return type !== 'custom' && [formula1, formula2].every((f) => f === undefined || CONSTANT.test(f));
}

/**
 * The rule each of some values would break if they were all entered, by the
 * key of the cell. A formula is judged by its result, and the rules by the
 * workbook with the values in it, so one can be about its own cell
 * (`=COUNTIF(A:A,A1)=1`).
 */
export function brokenRules(
  engine: Pick<FormulaEngine, 'evaluateArray' | 'referenceOf' | 'readWith'>,
  sheet: string,
  rules: readonly SheetValidation[],
  inputs: readonly CellInput[]
): Map<string, SheetValidation> {
  const checks = inputs.flatMap(({ key, rawValue }) => {
    const at = parseKey(key);
    const rule = ruleAt(rules, at);
    return rule ? [{ key, rawValue, at, rule }] : [];
  });
  const judge = (list: typeof checks, valueOf: (check: (typeof checks)[number]) => CellValue): Array<[string, SheetValidation]> => {
    const formulas = engineValidationFormulas(engine, sheet);
    return list.flatMap((check): Array<[string, SheetValidation]> =>
      isAllowed(check.rule, check.at, valueOf(check), formulas) ? [] : [[check.key, check.rule]]
    );
  };
  if (checks.every(({ rule, rawValue }) => isConstant(rule) && !rawValue.startsWith('='))) {
    // Nothing on the sheet has a say: without working out what the values would change
    return new Map(judge(checks, ({ rawValue }) => valueOfLiteral(rawValue)));
  }
  const overrides = inputs.map(({ key, rawValue }) => ({ key, sheet, rawValue }));
  return new Map(engine.readWith(overrides, (valueOf) => judge(checks, ({ key }) => valueOf({ key, sheet }))));
}
