/**
 * The whole-workbook JSON format: what a host saves and loads
 * (`getWorkbook()` / `loadWorkbook()` on the grid, `HeadlessWorkbook` on a
 * server). Only what a user authored is stored: no computed values, spills,
 * selection, scroll position or active sheet.
 */
import type { CellFormat, ConditionalFormatRule, FilterColumn, SelectionRange } from '../types.js';

/** Sheet protection (Excel's model: cells are locked unless `unlocked`). */
export interface SheetProtection {
  /** Whether users may filter a protected sheet. Default: true */
  allowFilter?: boolean;
}

/** A stored cell: what was typed or set, never what it computes. */
export interface WorkbookCell {
  rawValue: string;
  format?: CellFormat;
  readOnly?: true;
  unlocked?: true;
}

/** A defined name. `sheet` is the id of the sheet its unqualified references point to (null: none). */
export interface WorkbookName {
  name: string;
  refersTo: string;
  sheet: string | null;
}

export interface Workbook {
  format: 'y11n-workbook';
  version: 1;
  /** In tab order */
  sheets: WorkbookSheet[];
  names?: WorkbookName[];
  protection?: { structure?: boolean };
  /** Opaque host data, kept as is (at most 64 KB as JSON) */
  meta?: Record<string, unknown>;
}

export interface WorkbookSheet {
  /** Stable id (`getSheetId()`): letters, digits, `_` and `-`, at most 64 */
  id: string;
  name: string;
  rows: number;
  cols: number;
  /**
   * A local sheet's cells are never stored (`getWorkbook()` leaves them out):
   * the host fills them on load (`sheetCells`), for each viewer.
   */
  local?: true;
  /** Cells by `"row:col"` key */
  cells: Record<string, WorkbookCell>;
  frozenRows?: number;
  frozenCols?: number;
  /** Column widths in px by column index */
  colWidths?: Record<string, number>;
  /** The filter; which rows it hides is worked out again on load */
  filter?: { range: SelectionRange; columns: FilterColumn[] };
  conditionalFormats?: ConditionalFormatRule[];
  protection?: SheetProtection | null;
  /** Opaque host data for this sheet, kept as is */
  meta?: Record<string, unknown>;
}
