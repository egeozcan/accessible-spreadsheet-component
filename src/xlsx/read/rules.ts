/** Formulas of rules, conditional formats and validation, as a file has them. */
import { foldCase } from '../../engine/values.js';
import { mapFormulaReferences } from '../../utils/references.js';
import type { SheetReading } from './sheet.js';
import type { ReportPlace } from '../report.js';
import { hasDayNumber } from './days.js';
import { decodeXString } from './xml.js';

/** A rule's formula as the grid has it, or null when there can be none; `unknown`: it uses functions there are none of; `place`: where to point to. */
export function readRuleFormula(sheet: SheetReading, text: string | undefined, place: ReportPlace | undefined): { formula: string; unknown: boolean } | null {
  if (text === undefined || text.trim() === '') return null;
  const read = sheet.book.names.read(decodeXString(text), { sheet: sheet.fileName, as: 'array' });
  if (read.formula === null) return null;
  // References to the rule's own sheet need no name
  const formula = mapFormulaReferences(read.formula, (ref, { ref: own }) => (ref.sheet !== undefined && foldCase(ref.sheet) === foldCase(sheet.name) ? own : null));
  // A number alone is not a formula to look into: it is a day when the rule is about days
  if (sheet.book.date1904 && Number.isNaN(Number(formula.slice(1))) && hasDayNumber(formula)) sheet.add('date-formulas', place);
  return { formula, unknown: read.unknown.length > 0 };
}
