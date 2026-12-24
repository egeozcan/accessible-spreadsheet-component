/**
 * Rewriting formulas can make them longer: a reference to row 9 becomes one
 * to row 10, a name another. One that would be too long to be stored stops
 * the change.
 */
import { applyOperations } from '../collab/apply.js';
import type { Operation } from '../collab/operation-types.js';
import { DEFAULT_WORKBOOK_LIMITS, type Workbook, type WorkbookCell } from '../engine/workbook.js';
import type { GridData } from '../types.js';

const LIMIT = DEFAULT_WORKBOOK_LIMITS.formulaLength;

/** Shorter ones can't get too long: a reference (`A1`) at most five times as long, but a name of a letter one of 255. */
const SHORTEST = { moved: LIMIT / 8, renamed: LIMIT / 256 };

/** The operations that rewrite formulas they don't name */
const REWRITING: ReadonlySet<Operation['type']> = new Set(['structure', 'sort', 'renameSheet', 'renameName', 'renameTable', 'renameTableColumn', 'removeTable']);

/** Whether something in a workbook's JSON is a formula that is too long. */
function hasLongFormula(value: unknown): boolean {
  if (typeof value === 'string') return value.length > LIMIT && value.startsWith('=');
  return typeof value === 'object' && value !== null && Object.values(value).some(hasLongFormula);
}

/**
 * Whether operations would make a formula too long: tried on a workbook with
 * nothing but its long formulas, as `applyOperations()` does what the grid does.
 *
 * @param read - The workbook without its cells
 * @param cells - Those of each sheet, in the same order
 */
export function growsTooLong(ops: readonly Operation[], read: () => Workbook, cells: readonly GridData[], functions: string[]): boolean {
  const rewriting = ops.filter((op) => REWRITING.has(op.type));
  if (rewriting.length === 0) return false;
  const workbook = read();
  const shortest = rewriting.every((op) => op.type === 'structure' || op.type === 'sort') ? SHORTEST.moved : SHORTEST.renamed;
  const sheets = workbook.sheets.map((sheet, i) => {
    const long: Record<string, WorkbookCell> = {};
    // Those of a local sheet aren't stored, but its rows are named by others
    if (!sheet.local) for (const [key, { rawValue }] of cells[i]) if (rawValue.length > shortest && rawValue.startsWith('=')) long[key] = { rawValue };
    return { ...sheet, cells: long, meta: undefined, local: undefined };
  });
  const after = applyOperations({ ...workbook, sheets, meta: undefined }, { id: 'local:0', ops: rewriting, sequenced: true, source: 'user', applied: true }, { functions });
  return hasLongFormula([after.sheets, after.names]);
}
