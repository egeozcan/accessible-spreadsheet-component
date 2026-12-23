/**
 * Serialising `<y11n-spreadsheet>` sheets and defined names into the
 * whole-workbook JSON shape (`WorkbookSheet`, `WorkbookName`).
 */
import { type DefinedName, type FilterInfo, keepsEmptyCell } from '../types.js';
import { foldCase } from '../engine/values.js';
import type { WorkbookCell, WorkbookName, WorkbookSheet } from '../engine/workbook.js';
import { storedCell } from '../utils/cells.js';
import { cloneConditionalRule } from '../utils/conditional-format.js';
import { jsonClone } from '../utils/json.js';
import { storeObjects } from '../sheet-objects.js';
import type { FilterState, SheetState } from './state-types.js';

/** Convert defined names to workbook JSON, referring to sheets by stable id. */
export function serializeWorkbookNames(
  sheets: readonly Pick<SheetState, 'uid' | 'name'>[],
  names: readonly DefinedName[]
): WorkbookName[] {
  const idOf = new Map(sheets.map((s) => [foldCase(s.name), s.uid]));
  return names.map((n) => ({ name: n.name, refersTo: n.refersTo, sheet: idOf.get(foldCase(n.sheet)) ?? null }));
}

/** Convert one stashed `SheetState` into its JSON-ready `WorkbookSheet`. */
export function serializeWorkbookSheet(
  state: SheetState,
  omitCells: boolean,
  filterInfo: (filter: FilterState) => FilterInfo
): WorkbookSheet {
  const sheet: WorkbookSheet = { id: state.uid, name: state.name, rows: state.rows, cols: state.cols, cells: {} };
  if (state.local) sheet.local = true;
  if (!omitCells) {
    for (const [key, cell] of state.data) {
      const stored = storedCell(cell);
      if (!stored) continue;
      const out: WorkbookCell = { rawValue: stored.rawValue };
      // Through JSON: no undefined fields, nothing shared with the grid
      const format = stored.format && jsonClone(stored.format);
      if (format && Object.keys(format).length > 0) out.format = format;
      if (stored.readOnly) out.readOnly = true;
      if (stored.unlocked) out.unlocked = true;
      if (out.rawValue === '' && !keepsEmptyCell(out)) continue;
      sheet.cells[key] = out;
    }
  }
  if (state.frozenRows > 0) sheet.frozenRows = state.frozenRows;
  if (state.frozenCols > 0) sheet.frozenCols = state.frozenCols;
  const widths = [...state.colWidths].filter(([col]) => col < state.cols).sort((a, b) => a[0] - b[0]);
  if (widths.length > 0) sheet.colWidths = Object.fromEntries(widths.map(([col, w]) => [String(col), w]));
  if (state.filter) {
    const { range, columns } = filterInfo(state.filter);
    sheet.filter = { range, columns };
  }
  if (state.cfRules.length > 0) sheet.conditionalFormats = state.cfRules.map(cloneConditionalRule);
  storeObjects(sheet, state.objects);
  if (state.protection) sheet.protection = { ...state.protection };
  if (state.meta) sheet.meta = jsonClone(state.meta);
  return sheet;
}
