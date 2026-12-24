/** Names of sheets that Excel keeps for itself. */
import { MAX_STORED_FORMULA_LENGTH } from '../../engine/parser.js';
import type { Workbook, WorkbookSheet } from '../../engine/workbook.js';
import { mapSheetObjectFormulas, objectsOf, storeObjects } from '../../sheet-objects.js';
import { mapRuleFormulas } from '../../utils/conditional-format.js';
import { renameSheetInFormula } from '../../utils/references.js';
import { freeSheetName } from '../../utils/sheet-names.js';
import { WORK } from '../budget.js';
import type { Pace } from '../pace.js';
import type { Report } from '../report.js';

/** The list of changes in a shared workbook of old: no sheet can have its name */
const RESERVED = /^history$/i;

/** The workbook with such a sheet renamed, in formulas too; the same when there is none. */
export async function withFileSheetNames(workbook: Workbook, report: Report, pace: Pace): Promise<Workbook> {
  const reserved = workbook.sheets.find((s) => RESERVED.test(s.name));
  if (!reserved) return workbook;
  const { name } = reserved;
  const as = freeSheetName(`${name}_`, workbook.sheets.map((s) => s.name));
  report.add('renamed', undefined, { name: `${name} → ${as}` });
  const rename = (formula: string): string => {
    pace.step(WORK.formula * formula.length);
    return renameSheetInFormula(formula, name, as, MAX_STORED_FORMULA_LENGTH);
  };
  const sheets: WorkbookSheet[] = [];
  await pace.each(workbook.sheets, async (sheet) => {
    const cells: WorkbookSheet['cells'] = {};
    for (const key in sheet.cells) {
      if (pace.step()) await pace.pause();
      const cell = sheet.cells[key];
      const rawValue = rename(cell.rawValue);
      cells[key] = rawValue === cell.rawValue ? cell : { ...cell, rawValue };
    }
    const renamed: WorkbookSheet = { ...sheet, name: sheet === reserved ? as : sheet.name, cells };
    if (sheet.conditionalFormats) renamed.conditionalFormats = [...mapRuleFormulas(sheet.conditionalFormats, rename)];
    storeObjects(renamed, mapSheetObjectFormulas(objectsOf(sheet), rename));
    sheets.push(renamed);
  });
  return { ...workbook, sheets, ...(workbook.names ? { names: workbook.names.map((n) => ({ ...n, refersTo: rename(n.refersTo) })) } : {}) };
}
