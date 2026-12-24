/**
 * Serialising `<y11n-spreadsheet>` sheets and defined names into the
 * whole-workbook JSON shape (`WorkbookSheet`, `WorkbookName`).
 */
import { type DefinedName, keepsEmptyCell } from '../types.js';
import { foldCase } from '../engine/values.js';
import { storeSheetFilters } from '../engine/sheet-filters.js';
import type { WorkbookCell, WorkbookName, WorkbookSheet } from '../engine/workbook.js';
import { storedCell } from '../utils/cells.js';
import { cloneConditionalRule } from '../utils/conditional-format.js';
import { jsonClone } from '../utils/json.js';
import { fitLines } from '../utils/line-ranges.js';
import { storeObjects } from '../sheet-objects.js';
import { filterInfo } from './filters.js';
import type { SheetState } from './state-types.js';

/** Convert defined names to workbook JSON, referring to sheets by stable id. */
export function serializeWorkbookNames(
  sheets: readonly Pick<SheetState, 'uid' | 'name'>[],
  names: readonly DefinedName[]
): WorkbookName[] {
  const idOf = new Map(sheets.map((s) => [foldCase(s.name), s.uid]));
  return names.map((n) => ({ name: n.name, refersTo: n.refersTo, sheet: idOf.get(foldCase(n.sheet)) ?? null }));
}

/** Sizes of the lines a sheet has, by index; undefined when there are none. */
function storedSizes(sizes: ReadonlyMap<number, number>, count: number): Record<string, number> | undefined {
  const own = [...sizes].filter(([line]) => line < count).sort((a, b) => a[0] - b[0]);
  return own.length > 0 ? Object.fromEntries(own.map(([line, size]) => [String(line), size])) : undefined;
}

/** Convert one stashed `SheetState` into its JSON-ready `WorkbookSheet`. */
export function serializeWorkbookSheet(state: SheetState, omitCells: boolean): WorkbookSheet {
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
  const widths = storedSizes(state.colWidths, state.cols);
  if (widths) sheet.colWidths = widths;
  const heights = storedSizes(state.rowHeights, state.rows);
  if (heights) sheet.rowHeights = heights;
  if (state.defaultRowHeight !== null) sheet.defaultRowHeight = state.defaultRowHeight;
  if (state.defaultColWidth !== null) sheet.defaultColWidth = state.defaultColWidth;
  const hiddenRows = fitLines(state.hiddenRows, state.rows);
  if (hiddenRows.length > 0) sheet.hiddenRows = hiddenRows;
  const hiddenCols = fitLines(state.hiddenCols, state.cols);
  if (hiddenCols.length > 0) sheet.hiddenCols = hiddenCols;
  if (state.filters.length > 0) {
    storeSheetFilters(sheet, state.filters.map(filterInfo).map(({ table = null, range, columns }) => ({ table, range, columns })));
  }
  if (state.cfRules.length > 0) sheet.conditionalFormats = state.cfRules.map(cloneConditionalRule);
  storeObjects(sheet, state.objects);
  if (state.protection) sheet.protection = { ...state.protection };
  if (state.meta) sheet.meta = jsonClone(state.meta);
  return sheet;
}
