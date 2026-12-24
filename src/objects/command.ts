/**
 * Commands: what a user action on tables, pivot tables and charts is made
 * of. A command doesn't hold what it writes; it works that out (`plan()`) on
 * the workbook as it is when it is made, and again when it has to be made
 * again (a co-editor changed something first). Names no feature.
 */
import type {
  CellCoord,
  CellFormat,
  ConditionalFormatRule,
  SelectionRange,
  SheetChart,
  SheetComment,
  SheetMerge,
  SheetPivot,
  SheetScenario,
  SheetSlicer,
  SheetSparkline,
  SheetTable,
  SheetValidation,
} from '../types.js';
import type { Operation, RenameTableColumnOperation } from '../collab/operation-types.js';
import type { LineRange } from '../utils/line-ranges.js';
import type { StructureChange } from '../utils/references.js';

/** A sheet's objects, each list in order of ids. Immutable: every change makes a new one. */
export interface SheetObjects {
  readonly tables: readonly SheetTable[];
  readonly pivots: readonly SheetPivot[];
  readonly charts: readonly SheetChart[];
  readonly sparklines: readonly SheetSparkline[];
  readonly merges: readonly SheetMerge[];
  readonly validations: readonly SheetValidation[];
  readonly comments: readonly SheetComment[];
  readonly slicers: readonly SheetSlicer[];
  readonly scenarios: readonly SheetScenario[];
}

/** A sheet as commands and inverses read it: stored state, one thing at a time. */
export interface SheetView {
  readonly id: string;
  readonly name: string;
  readonly rows: number;
  readonly cols: number;
  /** A cell as stored; undefined when there is none (a spilled value is none) */
  cell(key: string): { rawValue: string; format?: CellFormat } | undefined;
  /** The stored cells of a range, row by row: without a walk over blank ones, so also of whole columns */
  cellsIn(range: SelectionRange): Array<{ key: string; cell: { rawValue: string; format?: CellFormat } }>;
  columnWidth(col: number): number | null;
  /** A height set by hand, or null */
  rowHeight(row: number): number | null;
  /** The rows or columns with a size of their own, ascending */
  sizedLines(axis: 'row' | 'col'): number[];
  /** Sizes in px of the rows and columns without their own; null for the grid's */
  defaultSizes(): { rowHeight: number | null; colWidth: number | null };
  /** Rows or columns hidden by hand */
  hidden(axis: 'row' | 'col'): readonly LineRange[];
  frozen(): { rows: number; cols: number };
  rules(): readonly ConditionalFormatRule[];
  meta(): Record<string, unknown> | undefined;
  objects(): SheetObjects;
  /** Whether a table has a filter, by its id */
  isFiltered(table: string): boolean;
}

/** The workbook as commands read it. */
export interface WorkbookView {
  sheet(id: string): SheetView | undefined;
  sheets(): readonly SheetView[];
  /** Whether a name is a defined name or a table's, ignoring case */
  isNameTaken(name: string): boolean;
  definedName(name: string): { name: string; refersTo: string; sheet: string | null } | undefined;
  /** Whether a cell shows a value it doesn't store: it is in a formula's spill */
  isSpill(sheet: string, cell: CellCoord): boolean;
  /** What a cell shows: its value as text and its format */
  shown(sheet: string, cell: CellCoord): { text: string; type: 'text' | 'number' | 'boolean' | 'error'; format?: CellFormat } | undefined;
}

export interface Command {
  /** Id of the sheet it is about: undo shows it */
  readonly sheet: string;
  /**
   * The cells it writes are extras (a calculated column's fill): those that
   * are locked or refused by validation are left out. Otherwise one refused
   * cell refuses the command.
   */
  readonly optionalCells?: boolean;
  /** It follows from something else the user did (a table grows): nothing is said when it turns out not to be needed */
  readonly automatic?: boolean;
  /** The operations it is made of on the workbook as it is now, or null when it no longer makes sense there */
  plan(view: WorkbookView): Operation[] | null;
  /** The command after rows or columns were inserted or deleted, when it holds cells of its own; null when they are gone */
  follow?(sheet: string, change: StructureChange): Command | null;
  /** The command after a column was renamed, when it names columns */
  renamed?(op: RenameTableColumnOperation): Command;
}
