/**
 * Whether a value is one a validation rule allows, without a grid: what
 * typing, pasting and `HeadlessWorkbook.validate()` ask. Formulas of rules
 * are computed by whoever has an engine (`ValidationFormulas`).
 */
import type { CellArray, CellCoord, CellValue, SheetValidation, SheetValidationOperator } from '../types.js';
import { type RangeValue, flattenDeep, foldCase, isErrorCode, literalValue, toBoolean, toText } from '../engine/values.js';
import { parseInput } from '../utils/input-parse.js';
import { formulaAt, takesTwo } from './rule.js';

/** The formulas of rules, computed in the workbook as it would be with the checked value in its cell. */
export interface ValidationFormulas {
  /** What a formula gives in a cell, blank cells as `undefined`; an error as its code */
  evaluate(formula: string, cell: CellCoord): RangeValue | string;
}

type Item = string | number | boolean;

/** A formula of the rule at a cell; null when it is an error. */
function computed(rule: SheetValidation, formula: string | undefined, cell: CellCoord, formulas: ValidationFormulas): unknown[] | null {
  if (formula === undefined) return [undefined];
  const result = formulas.evaluate(formulaAt(rule, formula, cell), cell);
  return typeof result === 'string' ? null : flattenDeep(result);
}

/**
 * The values a list rule offers in a cell, in order: as written in the rule,
 * or those of its source without the blank ones. Null when the source is an error.
 */
export function listItems(rule: SheetValidation, cell: CellCoord, formulas: ValidationFormulas): Item[] | null {
  if (rule.values) return [...rule.values];
  const source = computed(rule, rule.formula1, cell, formulas);
  return source && (source.filter((v) => v !== undefined && v !== '' && !isErrorCode(v)) as Item[]);
}

/** Whether a value is the one a choice written in the rule stands for: `10%` is 0.1, text is compared exactly, as in Excel. */
function isChoice(choice: string, value: Item): boolean {
  if (typeof value === 'string') return value === choice;
  return literalValue(parseInput(choice)?.value ?? choice) === value;
}

const folded = (value: Item): Item => (typeof value === 'string' ? foldCase(value) : value);

/** The values of a list's source, read once for all the cells that share it. */
const SOURCES = new WeakMap<RangeValue, { blank: boolean; items: ReadonlySet<Item> }>();

function sourceItems(source: RangeValue): { blank: boolean; items: ReadonlySet<Item> } {
  let read = SOURCES.get(source);
  if (!read) {
    const items = flattenDeep(source).filter((v) => v !== undefined && v !== '') as Item[];
    read = { blank: items.length === 0, items: new Set(items.filter((v) => !isErrorCode(v)).map(folded)) };
    SOURCES.set(source, read);
  }
  return read;
}

function compare(n: number, operator: SheetValidationOperator = 'between', a: number, b: number): boolean {
  switch (operator) {
    case 'between':
      return n >= a && n <= b;
    case 'notBetween':
      return n < a || n > b;
    case 'equal':
      return n === a;
    case 'notEqual':
      return n !== a;
    case 'greaterThan':
      return n > a;
    case 'lessThan':
      return n < a;
    case 'greaterThanOrEqual':
      return n >= a;
    case 'lessThanOrEqual':
      return n <= a;
  }
}

/** A limit as a number: blank is 0; null when it is text or an error. */
function limit(values: unknown[] | null): number | null {
  const value = values?.[0] ?? 0;
  if (typeof value === 'boolean') return Number(value);
  return values && typeof value === 'number' ? value : null;
}

function isList(value: CellValue): value is CellArray {
  return typeof value === 'object' && value !== null && 'values' in value;
}

/**
 * Whether a rule allows a value in a cell: what the cell would show, so for
 * a typed formula its result. Every value of a cell with several must be
 * allowed. A blank one, and any value while what the rule compares with is
 * blank, is let through unless `ignoreBlank` is off. An error in the rule's
 * formula, as in the value, isn't: there is nothing to say it is right.
 */
export function isAllowed(rule: SheetValidation, cell: CellCoord, value: CellValue, formulas: ValidationFormulas): boolean {
  if (rule.type === 'any') return true;
  if (isList(value) && rule.type !== 'custom') return value.values.every((v) => isAllowed(rule, cell, v, formulas));
  const ignoreBlank = rule.ignoreBlank !== false;
  const blank = value === null || value === '';
  if (blank && ignoreBlank) return true;
  if (typeof value === 'object' && value !== null && 'error' in value) return false;
  const nothing = (values: unknown[] | null) => values !== null && values.every((v) => v === undefined || v === '');

  if (rule.type === 'custom') {
    const result = computed(rule, rule.formula1, cell, formulas);
    if (ignoreBlank && nothing(result)) return true;
    const first = result?.[0];
    // Text is no condition, not even TRUE written as text
    return result !== null && typeof first !== 'string' && toBoolean(first);
  }

  const single = value as Item;
  if (rule.type === 'list') {
    if (blank) return false;
    if (rule.values) return rule.values.some((choice) => isChoice(choice, single));
    const result = rule.formula1 === undefined ? '' : formulas.evaluate(formulaAt(rule, rule.formula1, cell), cell);
    if (typeof result === 'string') return false;
    const source = sourceItems(result);
    return (ignoreBlank && source.blank) || source.items.has(folded(single));
  }

  let n: number;
  if (rule.type === 'textLength') n = toText(value).length;
  else if (typeof value !== 'number') return false;
  else n = value;
  if (rule.type === 'whole' && !Number.isInteger(n)) return false;
  const lower = computed(rule, rule.formula1, cell, formulas);
  const upper = takesTwo(rule.operator) ? computed(rule, rule.formula2, cell, formulas) : [0];
  if (ignoreBlank && (nothing(lower) || nothing(upper))) return true;
  const a = limit(lower);
  const b = limit(upper);
  return a !== null && b !== null && compare(n, rule.operator, a, b);
}
