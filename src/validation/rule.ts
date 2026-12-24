/**
 * Validation rules as stored: checking them, what structure changes and
 * other rules do to their cells, and which one counts at a cell. Checking a
 * value against one is in `check.ts`.
 */
import type { CellCoord, SelectionRange, SheetValidation, SheetValidationOperator, SheetValidationType } from '../types.js';
import { field, fitRange, isRecord, moveRange, rangeWithout, rangesOverlap } from '../objects/collection.js';
import { fieldReader } from '../objects/fields.js';
import type { NormalizeContext, ObjectKind } from '../objects/kind.js';
import { RangeIndex } from '../objects/range-index.js';
import { type StructureChange, adjustFormulaForStructureChange, shiftFormulaReferences } from '../utils/references.js';

export const VALIDATION_TYPES: readonly SheetValidationType[] = ['any', 'list', 'whole', 'decimal', 'date', 'time', 'textLength', 'custom'];
export const VALIDATION_OPERATORS: readonly SheetValidationOperator[] = [
  'between',
  'notBetween',
  'equal',
  'notEqual',
  'greaterThan',
  'lessThan',
  'greaterThanOrEqual',
  'lessThanOrEqual',
];
/** Ranges of one rule: taking others' cells out of it makes more of them */
export const MAX_VALIDATION_RANGES = 8192;
export const MAX_LIST_VALUES = 1000;
export const MAX_LIST_VALUE = 1024;
export const MAX_MESSAGE_TITLE = 255;
export const MAX_MESSAGE = 2000;

/** Whether an operator needs two limits. */
export function takesTwo(operator: SheetValidationOperator = 'between'): boolean {
  return operator === 'between' || operator === 'notBetween';
}

/** Whether a type compares with limits. */
export function hasLimits(type: SheetValidationType): boolean {
  return type !== 'any' && type !== 'list' && type !== 'custom';
}

function message(input: Record<string, unknown>, key: 'prompt' | 'error', ctx: NormalizeContext) {
  const value = field(input, key);
  if (value === undefined) return undefined;
  const path = `${ctx.path}.${key}`;
  if (!isRecord(value)) return ctx.problem(path, 'must be an object'), undefined;
  const read = fieldReader(value, ctx, path);
  const title = read.text('title', MAX_MESSAGE_TITLE);
  const text = read.text('text', MAX_MESSAGE);
  return { read, ...(title ? { title } : {}), ...(text ? { text } : {}) };
}

function listValues(value: unknown, path: string, ctx: NormalizeContext): string[] | undefined {
  if (!Array.isArray(value) || value.length === 0 || value.length > MAX_LIST_VALUES) {
    return ctx.problem(path, `must be a list of 1 to ${MAX_LIST_VALUES} texts`), undefined;
  }
  const out = value.map((v, i) => ctx.check.text(v, `${path}[${i}]`, MAX_LIST_VALUE));
  return out.some((v) => v === undefined) ? undefined : (out as string[]);
}

/** Only what the type uses is kept, and nothing that is the default. */
function normalize(input: unknown, ctx: NormalizeContext): SheetValidation | null {
  if (!isRecord(input)) return ctx.problem(ctx.path, 'must be an object'), null;
  const read = fieldReader(input, ctx);
  const id = read.id();
  const type = read.oneOf('type', VALIDATION_TYPES);
  const given = field(input, 'ranges');
  if (!Array.isArray(given) || given.length === 0 || given.length > MAX_VALIDATION_RANGES) {
    return ctx.problem(`${ctx.path}.ranges`, `must be a list of 1 to ${MAX_VALIDATION_RANGES} ranges`), null;
  }
  const ranges = given.map((r, i) => ctx.check.range(r, `${ctx.path}.ranges[${i}]`, ctx.rows, ctx.cols));
  if (id === undefined || type === undefined || ranges.some((r) => !r)) return null;

  const out: SheetValidation = { id, ranges: ranges as SelectionRange[], type };
  if (hasLimits(type)) {
    const operator = read.oneOf('operator', VALIDATION_OPERATORS, 'between');
    const formula1 = read.formula('formula1');
    if (operator === undefined || formula1 === undefined) return null;
    if (operator !== 'between') out.operator = operator;
    out.formula1 = formula1;
    if (takesTwo(operator)) {
      const formula2 = read.formula('formula2');
      if (formula2 === undefined) return null;
      out.formula2 = formula2;
    }
  } else if (type === 'custom' || (type === 'list' && field(input, 'values') === undefined)) {
    const formula1 = read.formula('formula1');
    if (formula1 === undefined) return null;
    out.formula1 = formula1;
  } else if (type === 'list') {
    const values = listValues(field(input, 'values'), `${ctx.path}.values`, ctx);
    if (!values) return null;
    out.values = values;
  }
  if (read.flag('ignoreBlank') === false) out.ignoreBlank = false;
  if (type === 'list' && read.flag('dropdown') === false) out.dropdown = false;
  const prompt = message(input, 'prompt', ctx);
  if (prompt?.text) out.prompt = { ...(prompt.title ? { title: prompt.title } : {}), text: prompt.text };
  const error = message(input, 'error', ctx);
  const style = error?.read.oneOf('style', ['stop', 'warning', 'information'] as const, 'stop');
  if (error && style && (style !== 'stop' || error.title || error.text)) {
    out.error = { style, ...(error.title ? { title: error.title } : {}), ...(error.text ? { text: error.text } : {}) };
  }
  return out;
}

/** The rule with every formula it has mapped; the same when none changes. */
function withFormulas(rule: SheetValidation, map: (formula: string) => string): SheetValidation {
  const formula1 = rule.formula1 === undefined ? undefined : map(rule.formula1);
  const formula2 = rule.formula2 === undefined ? undefined : map(rule.formula2);
  if (formula1 === rule.formula1 && formula2 === rule.formula2) return rule;
  const out = { ...rule };
  if (formula1 !== undefined) out.formula1 = formula1;
  if (formula2 !== undefined) out.formula2 = formula2;
  return out;
}

/** A formula of the rule as it reads at one of its cells. */
export function formulaAt(rule: SheetValidation, formula: string, cell: CellCoord): string {
  const { start } = rule.ranges[0];
  return shiftFormulaReferences(formula, cell.row - start.row, cell.col - start.col);
}

/**
 * The rule on other cells of its own (`ranges`, at least one): its formulas
 * are written for the first cell, so they are rewritten when that is another
 * one. A range they can be written for (none of their references would leave
 * the sheet) comes first.
 */
export function onRanges(rule: SheetValidation, ranges: readonly SelectionRange[]): SheetValidation {
  for (const first of ranges) {
    const moved = withFormulas(rule, (f) => formulaAt(rule, f, first.start));
    const lost = [moved.formula1, moved.formula2].some((f, i) => f?.includes('#REF!') && ![rule.formula1, rule.formula2][i]!.includes('#REF!'));
    if (!lost) return { ...moved, ranges: [first, ...ranges.filter((r) => r !== first)] };
  }
  return { ...withFormulas(rule, (f) => formulaAt(rule, f, ranges[0].start)), ranges: [...ranges] };
}

/** The rule on the part of its cells that is left, null when none is. */
function onRest(rule: SheetValidation, rest: readonly SelectionRange[]): SheetValidation | null {
  return rest.length > 0 ? onRanges(rule, rest) : null;
}

function adjust(rule: SheetValidation, change: StructureChange, sheet: string): SheetValidation | null {
  const { axis, kind, index, count } = change;
  let left = rule;
  if (kind === 'delete') {
    // What is deleted goes first, so that the formulas are written for a cell that stays
    const all = Number.MAX_SAFE_INTEGER;
    const cut: SelectionRange =
      axis === 'row'
        ? { start: { row: index, col: 0 }, end: { row: index + count - 1, col: all } }
        : { start: { row: 0, col: index }, end: { row: all, col: index + count - 1 } };
    const start = rule.ranges[0].start[axis];
    if (start >= index && start < index + count) {
      const rest = onRest(rule, rule.ranges.flatMap((r) => rangeWithout(r, cut)));
      if (!rest) return null;
      left = rest;
    }
  }
  const ranges = left.ranges.flatMap((r) => moveRange(r, change) ?? []);
  if (ranges.length === 0) return null;
  const next = withFormulas(left, (f) => adjustFormulaForStructureChange(f, change, { formulaSheet: sheet }));
  if (next === rule && ranges.length === rule.ranges.length && ranges.every((r, i) => r === rule.ranges[i])) return rule;
  return { ...next, ranges: joined(ranges) };
}

/** Neighbouring ranges that make a rectangle together, as one. The first one stays first. */
function joined(ranges: readonly SelectionRange[]): SelectionRange[] {
  const out: SelectionRange[] = [];
  for (const range of ranges) {
    const last = out[out.length - 1];
    const below = last && last.start.col === range.start.col && last.end.col === range.end.col && last.end.row + 1 === range.start.row;
    const beside = last && last.start.row === range.start.row && last.end.row === range.end.row && last.end.col + 1 === range.start.col;
    if (below || beside) out[out.length - 1] = { start: last.start, end: range.end };
    else out.push(range);
  }
  return out;
}

/** They stay in place on a sort, as in Excel. */
export const VALIDATIONS: ObjectKind<SheetValidation> = {
  key: 'validations',
  limit: 1000,
  lastWriterWins: true,
  normalize,
  adjust,
  fit(rule, rows, cols) {
    const ranges = rule.ranges.flatMap((r) => fitRange(r, rows, cols) ?? []);
    if (ranges.length === rule.ranges.length && ranges.every((r, i) => r === rule.ranges[i])) return rule;
    return onRest(rule, ranges);
  },
  mapFormulas: (rule, map) => withFormulas(rule, (f) => map(f, rule.ranges[0].start)),
};

/**
 * A rule without the cells of a range, which another rule takes: the same
 * when it has none of them, null when it has no others.
 */
export function carve(rule: SheetValidation, cut: SelectionRange): SheetValidation | null {
  if (!rule.ranges.some((r) => rangesOverlap(r, cut))) return rule;
  return onRest(rule, rule.ranges.flatMap((r) => rangeWithout(r, cut)));
}

interface RuleIndex {
  index: RangeIndex;
  /** Position in the list of the rule each range belongs to */
  rules: number[];
}

const INDEXES = new WeakMap<readonly SheetValidation[], RuleIndex>();

function indexOf(list: readonly SheetValidation[]): RuleIndex {
  let made = INDEXES.get(list);
  if (!made) {
    const rules: number[] = [];
    const ranges = list.flatMap((rule, i) => (rule.ranges.forEach(() => rules.push(i)), rule.ranges));
    made = { index: new RangeIndex(ranges), rules };
    INDEXES.set(list, made);
  }
  return made;
}

/** The rule at a cell: of several (two people set them at once), the one with the lowest id. */
export function ruleAt(list: readonly SheetValidation[], cell: CellCoord): SheetValidation | null {
  if (list.length === 0) return null;
  const { index, rules } = indexOf(list);
  // Lists are in order of ids, so the first position is the lowest id
  let first = Infinity;
  index.forEachIn({ start: cell, end: cell }, (i) => void (first = Math.min(first, rules[i])));
  return list[first] ?? null;
}
