/**
 * Serialising `<y11n-spreadsheet>` sheets and defined names into the
 * whole-workbook JSON shape (`WorkbookSheet`, `WorkbookName`).
 */
import { type DefinedName, type SelectionRange, keepsEmptyCell } from '../types.js';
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
import { sheetSize } from './storable.js';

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

/** What of a range is on a sheet that was made smaller since, or null. */
function fitRange({ start, end }: SelectionRange, rows: number, cols: number): SelectionRange | null {
  if (start.row >= rows || start.col >= cols) return null;
  return { start: { ...start }, end: { row: Math.min(end.row, rows - 1), col: Math.min(end.col, cols - 1) } };
}

/** Convert one stashed `SheetState` into its JSON-ready `WorkbookSheet`. */
export function serializeWorkbookSheet(state: SheetState, omitCells: boolean): WorkbookSheet {
  // Properties of the grid may just have been set to anything
  const rows = sheetSize(state.rows, 'rows');
  const cols = sheetSize(state.cols, 'cols');
  const sheet: WorkbookSheet = { id: state.uid, name: state.name, rows, cols, cells: {} };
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
  if (state.frozenRows >= 1) sheet.frozenRows = Math.min(rows, Math.trunc(state.frozenRows));
  if (state.frozenCols >= 1) sheet.frozenCols = Math.min(cols, Math.trunc(state.frozenCols));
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
    const filters = state.filters.map(filterInfo).flatMap(({ table = null, range, columns }) => {
      const area = fitRange(range, rows, cols);
      return area ? [{ table, range: area, columns: columns.filter(({ col }) => col <= area.end.col) }] : [];
    });
    storeSheetFilters(sheet, filters);
  }
  const rules = state.cfRules.flatMap((rule) => {
    const range = fitRange(rule.range, rows, cols);
    return range ? [{ ...cloneConditionalRule(rule), range }] : [];
  });
  if (rules.length > 0) sheet.conditionalFormats = rules;
  storeObjects(sheet, state.objects);
  if (state.protection) sheet.protection = { ...state.protection };
  if (state.meta) sheet.meta = jsonClone(state.meta);
  return sheet;
}
