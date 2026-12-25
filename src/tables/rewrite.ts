/**
 * Rewriting the formulas that use a table: a new table or column name, or
 * plain references when the table goes. On the token stream, so the rest of
 * a formula keeps the way it was written.
 */
import type { SelectionRange } from '../types.js';
import { MAX_FORMULA_LENGTH, type Node, type StructRef, type Token, formatStruct, parseFormula, sheetPrefix, tokenizeFormula } from '../engine/parser.js';
import { foldCase } from '../engine/values.js';
import { boundNames, formatReference, renamedFormula } from '../utils/references.js';
import { type TableShape, resolveStruct } from './structured-refs.js';

/** One use of a table in a formula: `Sales[Amount]`, `Sales`, or `[@Amount]` inside it. */
interface Use {
  start: number;
  end: number;
  /** Where the brackets start, when there are any */
  structAt?: number;
  struct?: StructRef;
  /** Written with the table's name */
  named: boolean;
}

/**
 * Replace each use of a table in a formula. `inside` says the formula is in
 * the table, so that brackets without a name mean it. `replace` returns the
 * text for a use, or null to leave it.
 */
function mapUses(formula: string, table: string, inside: boolean, replace: (use: Use) => string | null): string {
  if (!formula.startsWith('=')) return formula;
  const body = formula.slice(1);
  const key = foldCase(table);
  if (!foldCase(body).includes(key) && !(inside && body.includes('['))) return formula;
  let tokens: Token[];
  let bound: Set<string>;
  try {
    tokens = tokenizeFormula(body);
    bound = boundNames(parseFormula(body) as Node);
  } catch {
    return formula;
  }
  let out = '=';
  let last = 0;
  for (let i = 0; i < tokens.length; i++) {
    const token = tokens[i];
    const next = tokens[i + 1];
    let use: Use;
    if (token.type === 'NAME') {
      const struct = next?.type === 'STRUCT' ? next : undefined;
      if (struct) i++;
      if (foldCase(token.value) !== key) continue;
      // A LET or LAMBDA variable of the same name is not the table
      if (!struct && bound.has(key)) continue;
      use = { start: token.start, end: (struct ?? token).end, structAt: struct?.start, struct: struct?.struct, named: true };
    } else if (token.type === 'STRUCT' && inside) {
      use = { start: token.start, end: token.end, structAt: token.start, struct: token.struct, named: false };
    } else continue;
    const text = replace(use);
    if (text === null) continue;
    out += body.slice(last, use.start) + text;
    last = use.end;
  }
  return last === 0 ? formula : out + body.slice(last);
}

/** Rename a table. As with every name, a formula that would get longer than `limit` is left as it is. */
export function renameTableInFormula(formula: string, from: string, to: string, limit = MAX_FORMULA_LENGTH): string {
  const renamed = mapUses(formula, from, false, (use) =>
    to + (use.structAt === undefined ? '' : formula.slice(1 + use.structAt, 1 + use.end))
  );
  return renamedFormula(formula, renamed, limit);
}

/** Rename a column of a table; `inside` when the formula is in the table. */
export function renameColumnInFormula(formula: string, table: string, from: string, to: string, inside: boolean, limit = MAX_FORMULA_LENGTH): string {
  const key = foldCase(from);
  const renamed = mapUses(formula, table, inside, ({ struct, structAt, start }) => {
    if (!struct || struct.from === undefined) return null;
    const a = foldCase(struct.from) === key;
    const b = foldCase(struct.to!) === key;
    if (!a && !b) return null;
    const next = { ...struct, from: a ? to : struct.from, to: b ? to : struct.to };
    return formula.slice(1 + start, 1 + structAt!) + formatStruct(next);
  });
  return renamedFormula(formula, renamed, limit);
}

/** Write the table's name in front of the brackets a user typed without it, as it is stored. */
export function qualifyStructs(formula: string, table: string): string {
  return mapUses(formula, table, true, ({ named, start, end }) => (named ? null : table + formula.slice(1 + start, 1 + end)));
}

/** The cell a formula is in: its sheet's name, and where, when it is in one. */
export interface FormulaCell {
  sheet: string;
  row?: number;
  col?: number;
}

/** `Sales[Amount]` as `Data!$B$2:$B$9` and `Sales[@Amount]` as `$B5`, for a table that goes away. */
export function structsToReferences(
  formula: string,
  table: TableShape & { name: string; sheetName: string },
  at: FormulaCell | null,
  limit = MAX_FORMULA_LENGTH
): string {
  const same = at !== null && foldCase(at.sheet) === foldCase(table.sheetName);
  const row = same && at.row !== undefined ? at.row : null;
  const { start, end } = table.range;
  const inside = row !== null && at!.col !== undefined && row >= start.row && row <= end.row && at!.col >= start.col && at!.col <= end.col;
  const plain = mapUses(formula, table.name, inside, ({ struct }) => {
    const ref = struct ?? { items: [] };
    const cells = resolveStruct(ref, table, row);
    if (typeof cells === 'string') return cells;
    // This row: relative to the formula, so it keeps its meaning when copied down
    if (ref.items.includes('row')) return reference(cells, false);
    return sheetPrefix(table.sheetName) + reference(cells, true);
  });
  return renamedFormula(formula, plain, limit);
}

function reference(range: SelectionRange, rowAbs: boolean): string {
  const start = { ...range.start, rowAbs, colAbs: true };
  const end = { ...range.end, rowAbs, colAbs: true };
  const cell = start.row === end.row && start.col === end.col;
  return formatReference({ kind: cell ? 'cell' : 'range', start, end });
}
