/** Formulas of rules, conditional formats and validation, as a file has them. */
import { foldCase } from '../../engine/values.js';
import { mapFormulaReferences } from '../../utils/references.js';
import type { SheetReading } from './sheet.js';
import { decodeXString } from './xml.js';

/** A rule's formula as the grid has it, or null when there can be none; `unknown`: it uses functions there are none of. */
export function readRuleFormula(sheet: SheetReading, text: string | undefined): { formula: string; unknown: boolean } | null {
  if (text === undefined || text.trim() === '') return null;
  const read = sheet.book.names.read(decodeXString(text), { sheet: sheet.fileName, as: 'array' });
  if (read.formula === null) return null;
  // References to the rule's own sheet need no name
  const formula = mapFormulaReferences(read.formula, (ref, { ref: own }) => (ref.sheet !== undefined && foldCase(ref.sheet) === foldCase(sheet.name) ? own : null));
  return { formula, unknown: read.unknown.length > 0 };
}
