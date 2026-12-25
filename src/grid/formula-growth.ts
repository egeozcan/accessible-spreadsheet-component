/**
 * Renaming something, or turning a table into plain cells, can make the
 * formulas that use it longer than can be entered. They would be left with
 * the old name (`renamedFormula()`), so that stops the change; only when
 * others change the workbook at the same time can it still happen.
 */
import type { Operation } from '../collab/operation-types.js';
import { functionTest } from '../collab/operations.js';
import { MAX_FORMULA_LENGTH } from '../engine/parser.js';
import type { Workbook } from '../engine/workbook.js';
import { type FormulaRewrite, formulaRewrite } from '../tables/operations.js';
import { type GridData, parseKey } from '../types.js';
import { renameNameInFormula, renameSheetInFormula } from '../utils/references.js';

/** Shorter ones can't get too long: one letter becomes at most 255 characters. */
const SHORTEST = MAX_FORMULA_LENGTH / 256;

/** What an operation makes of formulas, however long they get; null when it names nothing anew. */
function rewriteOf(op: Operation, { sheets }: Workbook, functions: readonly string[]): FormulaRewrite['rewrite'] | null {
  const sheetName = (id: string) => sheets.find((s) => s.id === id)?.name ?? '';
  switch (op.type) {
    case 'renameSheet':
      return (formula) => renameSheetInFormula(formula, sheetName(op.sheet), op.name, Infinity);
    case 'renameName': {
      const isFunction = functionTest(functions);
      return (formula) => renameNameInFormula(formula, op.name, op.newName, isFunction, Infinity);
    }
    case 'renameTable':
    case 'renameTableColumn':
    case 'removeTable':
      return formulaRewrite(op, sheetName(op.sheet), Infinity)?.rewrite ?? null;
    default:
      return null;
  }
}

/** Every text in a value that is a formula. */
function* formulasIn(value: unknown): Generator<string> {
  if (typeof value === 'string') {
    if (value.startsWith('=')) yield value;
  } else if (typeof value === 'object' && value !== null) for (const inner of Object.values(value)) yield* formulasIn(inner);
}

/**
 * Whether operations would leave a formula with an old name.
 *
 * @param read - The workbook without its cells
 * @param cells - Those of each sheet, in the same order
 */
export function growsTooLong(ops: readonly Operation[], read: () => Workbook, cells: readonly GridData[], functions: readonly string[]): boolean {
  let workbook: Workbook | undefined;
  for (const op of ops) {
    if (op.type === 'setObject' || op.type === 'setCells') continue;
    const rewrite = rewriteOf(op, (workbook ??= read()), functions);
    if (!rewrite) continue;
    const grows = (formula: string, at: Parameters<typeof rewrite>[1]) => {
      if (formula.length <= SHORTEST) return false;
      const { length } = rewrite(formula, at);
      return length > MAX_FORMULA_LENGTH && length > formula.length;
    };
    for (const formula of formulasIn([workbook.sheets, workbook.names])) if (grows(formula, null)) return true;
    for (const [i, { name }] of workbook.sheets.entries()) {
      for (const [key, { rawValue }] of cells[i]) if (rawValue.startsWith('=') && grows(rawValue, { sheet: name, ...parseKey(key) })) return true;
    }
  }
  return false;
}
