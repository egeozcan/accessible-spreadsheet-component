/**
 * The operations as types, and the two things about them every module may
 * ask: whether one is sequenced, and which fields one writes. Checking,
 * transforming and applying them is in `operations.ts` and `apply.ts`; this
 * module imports nothing but types, so features can describe operations.
 */
import type {
  CellBorders,
  CellFormat,
  ConditionalFormatRule,
  SelectionRange,
  SharedObjectKind,
  SheetChart,
  SheetComment,
  SheetMerge,
  SheetPivot,
  SheetScenario,
  SheetSlicer,
  SheetSparkline,
  SheetTable,
  SheetValidation,
  SortDirection,
  WorkbookCell,
} from '../types.js';
import type { LineRange } from '../utils/line-ranges.js';
import type { StructureChange } from '../utils/references.js';

/**
 * Which operations a release knows, for hosts to compare when a client
 * connects: 1 is 2.2, 2 adds tables and sheet objects, 3 adds borders, row
 * heights, hidden lines, default sizes, merges, validation, comments,
 * slicers and scenarios. A client or server refuses operations of
 * a newer version, but 2.3 drops new fields inside a format it knows without
 * saying so: server and clients are updated together.
 */
export const OPERATIONS_VERSION = 3;

// ─── Operations ─────────────────────────────────────────

/**
 * One cell write. `value` (the canonical raw value; `''` empties the cell),
 * `format` (the whole format but its borders; `null` removes it) and
 * `borders` (all of them; `null` removes them) are separate: a write that
 * leaves one out leaves that part of the cell as it is. Borders are apart
 * because they stay where they are when the cells are sorted.
 */
export interface CellWrite {
  key: string;
  value?: string;
  /** Without `borders`: `parseOperations()` moves them to the write's own */
  format?: CellFormat | null;
  borders?: CellBorders | null;
}

/** Write cell values and/or formats. Last writer wins, per cell and field. */
export interface SetCellsOperation {
  type: 'setCells';
  sheet: string;
  cells: CellWrite[];
}

/** Set column widths in px; `null` puts a column back to the default width. */
export interface SetColumnWidthsOperation {
  type: 'setColumnWidths';
  sheet: string;
  columns: Array<{ col: number; width: number | null }>;
}

/** Set row heights in px; `null` lets a row be as tall as its cells need. */
export interface SetRowHeightsOperation {
  type: 'setRowHeights';
  sheet: string;
  rows: Array<{ row: number; height: number | null }>;
}

/** Hide exactly these rows or columns by hand: the whole list of one axis, sorted `[from, to]` pairs. */
export interface SetHiddenOperation {
  type: 'setHidden';
  sheet: string;
  axis: 'row' | 'col';
  ranges: LineRange[];
}

/** Set the size in px of the rows or columns without one of their own; `null` takes it away. */
export interface SetDefaultSizesOperation {
  type: 'setDefaultSizes';
  sheet: string;
  rowHeight?: number | null;
  colWidth?: number | null;
}

/** Set the frozen rows and columns. */
export interface SetFrozenOperation {
  type: 'setFrozen';
  sheet: string;
  rows: number;
  cols: number;
}

/** Replace a sheet's conditional-format rules (in priority order). */
export interface SetConditionalFormatsOperation {
  type: 'setConditionalFormats';
  sheet: string;
  rules: ConditionalFormatRule[];
}

/** Replace a sheet's host data (`WorkbookSheet.meta`); `null` removes it. */
export interface SetSheetMetaOperation {
  type: 'setSheetMeta';
  sheet: string;
  meta: Record<string, unknown> | null;
}

/** Insert or delete rows or columns; formulas, names and rules everywhere follow the cells. */
export interface StructureOperation extends StructureChange {
  type: 'structure';
  sheet: string;
}

/**
 * A sort, as the permutation it made (not the spec, whose outcome depends on
 * the locale's collator and the viewer's filter): the row `order[i]` moved to
 * `targets[i]`, columns `range.start.col` to `range.end.col`. `keys` and
 * `hasHeader` describe it.
 */
export interface SortOperation {
  type: 'sort';
  sheet: string;
  range: SelectionRange;
  keys: Array<{ col: number; direction: SortDirection }>;
  hasHeader: boolean;
  /** The rows that were sorted, in ascending order (rows hidden by a filter stay out) */
  targets: number[];
  /** For each of `targets`, the row its content came from: a permutation of `targets` */
  order: number[];
}

/** Add a sheet at `index` (clamped), with cells or none. */
export interface AddSheetOperation {
  type: 'addSheet';
  sheet: string;
  name: string;
  index: number;
  rows: number;
  cols: number;
  local?: true;
  meta?: Record<string, unknown>;
  cells?: Record<string, WorkbookCell>;
}

export interface RemoveSheetOperation {
  type: 'removeSheet';
  sheet: string;
}

/** Rename a sheet; formulas, names and rules that refer to it are rewritten. */
export interface RenameSheetOperation {
  type: 'renameSheet';
  sheet: string;
  name: string;
}

/** Move a sheet to `index` among the tabs (clamped). */
export interface MoveSheetOperation {
  type: 'moveSheet';
  sheet: string;
  index: number;
}

/** Define a name, or redefine one of the same name (ignoring case). */
export interface SetNameOperation {
  type: 'setName';
  name: string;
  refersTo: string;
  /** Id of the sheet its unqualified references point to, or null */
  sheet: string | null;
}

export interface RemoveNameOperation {
  type: 'removeName';
  name: string;
}

/** Rename a defined name; the formulas that use it are rewritten. */
export interface RenameNameOperation {
  type: 'renameName';
  name: string;
  newName: string;
}

/** Create a table, or replace the one with its id (range, totals row, style); a filter on exactly its data follows it. */
export interface SetTableOperation {
  type: 'setTable';
  sheet: string;
  table: SheetTable;
}

/** What a removed table was: enough to turn references to it into plain ones without a workbook. */
export interface RemovedTable {
  name: string;
  /** Name of the sheet it was on */
  sheetName: string;
  range: SelectionRange;
  totalsRow: boolean;
  /** Its column names, left to right */
  columns: string[];
}

/** Turn a table into plain cells: its cells stay, references to it become plain references. */
export interface RemoveTableOperation {
  type: 'removeTable';
  sheet: string;
  /** Id of the table */
  table: string;
  was: RemovedTable;
}

/** Rename a table; formulas that use it are rewritten. */
export interface RenameTableOperation {
  type: 'renameTable';
  sheet: string;
  table: string;
  from: string;
  to: string;
}

/** Rename a table's column: writes its header cell and rewrites the formulas that use the column. */
export interface RenameTableColumnOperation {
  type: 'renameTableColumn';
  sheet: string;
  table: string;
  tableName: string;
  /** Where the table is: in it, formulas may use the column without the table's name */
  range: SelectionRange;
  /** Position of the column in the table, from 0 */
  column: number;
  from: string;
  to: string;
}

/** Add an object (a pivot table, chart, merge, comment, scenario, ...) to a sheet, or replace the one with its id. */
export interface SetObjectOperation {
  type: 'setObject';
  sheet: string;
  /** Which of the sheet's lists of objects */
  list: SharedObjectKind;
  object: SheetPivot | SheetChart | SheetSparkline | SheetMerge | SheetValidation | SheetComment | SheetSlicer | SheetScenario;
}

export interface RemoveObjectOperation {
  type: 'removeObject';
  sheet: string;
  list: SharedObjectKind;
  id: string;
}

export type LwwOperation =
  | SetCellsOperation
  | SetColumnWidthsOperation
  | SetRowHeightsOperation
  | SetHiddenOperation
  | SetDefaultSizesOperation
  | SetFrozenOperation
  | SetConditionalFormatsOperation
  | SetSheetMetaOperation
  | SetObjectOperation
  | RemoveObjectOperation;

export type TableOperation = SetTableOperation | RemoveTableOperation | RenameTableOperation | RenameTableColumnOperation;

export type SequencedOperation =
  | StructureOperation
  | SortOperation
  | AddSheetOperation
  | RemoveSheetOperation
  | RenameSheetOperation
  | MoveSheetOperation
  | SetNameOperation
  | RemoveNameOperation
  | RenameNameOperation
  | TableOperation;

export type Operation = LwwOperation | SequencedOperation;

export type TransactionSource = 'user' | 'undo' | 'redo' | 'programmatic' | 'remote';

/** What one action did, as operations applied together. */
export interface Transaction {
  /** `clientId:n` */
  id: string;
  ops: Operation[];
  /** Whether the server must order it at the head of its log: true when any op is sequenced */
  sequenced: boolean;
  source: TransactionSource;
  /** False for a proposal not applied yet (sequenced actions in collaborative mode) */
  applied: boolean;
}

const SEQUENCED_TYPES = new Set<string>([
  'structure',
  'sort',
  'addSheet',
  'removeSheet',
  'renameSheet',
  'moveSheet',
  'setName',
  'removeName',
  'renameName',
  'setTable',
  'removeTable',
  'renameTable',
  'renameTableColumn',
]);

/** Whether an operation must be applied in sequence (it rewrites coordinates or formulas elsewhere). */
export function isSequenced(op: Operation): op is SequencedOperation {
  return SEQUENCED_TYPES.has(op.type);
}

// ─── Fields ─────────────────────────────────────────────

/** One thing a last-writer-wins operation writes: the unit two writers can collide on. */
export type FieldId =
  | { kind: 'cell'; sheet: string; key: string; part: 'v' | 'f' | 'b' }
  | { kind: 'width'; sheet: string; col: number }
  | { kind: 'height'; sheet: string; row: number }
  | { kind: 'hidden'; sheet: string; axis: 'row' | 'col' }
  | { kind: 'size'; sheet: string; axis: 'row' | 'col' }
  | { kind: 'frozen'; sheet: string }
  | { kind: 'cf'; sheet: string }
  | { kind: 'meta'; sheet: string }
  | { kind: 'object'; sheet: string; object: SharedObjectKind; id: string };

function encodeFieldId(id: FieldId): string {
  switch (id.kind) {
    case 'cell':
      return `c|${id.sheet}|${id.key}|${id.part}`;
    case 'width':
      return `w|${id.sheet}|${id.col}`;
    case 'height':
      return `h|${id.sheet}|${id.row}`;
    case 'hidden':
      return `l|${id.sheet}|${id.axis}`;
    case 'size':
      return `d|${id.sheet}|${id.axis}`;
    case 'frozen':
      return `z|${id.sheet}`;
    case 'cf':
      return `r|${id.sheet}`;
    case 'meta':
      return `m|${id.sheet}`;
    case 'object':
      return `o|${id.sheet}|${id.object}|${id.id}`;
  }
}

/** The cell, column, sheet setting or object a field belongs to. */
export function entityKeyOf(id: FieldId): string {
  switch (id.kind) {
    case 'cell':
      return `c|${id.sheet}|${id.key}`;
    case 'width':
      return `w|${id.sheet}|${id.col}`;
    case 'height':
      return `h|${id.sheet}|${id.row}`;
    case 'hidden':
      return `l|${id.sheet}|${id.axis}`;
    case 'size':
      return `d|${id.sheet}|${id.axis}`;
    case 'frozen':
      return `z|${id.sheet}`;
    case 'cf':
      return `r|${id.sheet}`;
    case 'meta':
      return `m|${id.sheet}`;
    case 'object':
      return `o|${id.sheet}|${id.object}|${id.id}`;
  }
}

/** A write with the borders its format has as a part of their own; the same write when it has none there. */
export function separateBorders(write: CellWrite): CellWrite {
  if (!write.format?.borders) return write;
  const { borders, ...format } = write.format;
  return { ...write, format, borders: write.borders === undefined ? borders : write.borders };
}

export function operationFieldEntries(op: LwwOperation): Array<[FieldId, LwwOperation]> {
  switch (op.type) {
    case 'setCells': {
      const out: Array<[FieldId, LwwOperation]> = [];
      for (const w of op.cells.map(separateBorders)) {
        if (w.value !== undefined)
          out.push([{ kind: 'cell', sheet: op.sheet, key: w.key, part: 'v' }, { type: 'setCells', sheet: op.sheet, cells: [{ key: w.key, value: w.value }] }]);
        if (w.format !== undefined)
          out.push([{ kind: 'cell', sheet: op.sheet, key: w.key, part: 'f' }, { type: 'setCells', sheet: op.sheet, cells: [{ key: w.key, format: w.format }] }]);
        if (w.borders !== undefined)
          out.push([{ kind: 'cell', sheet: op.sheet, key: w.key, part: 'b' }, { type: 'setCells', sheet: op.sheet, cells: [{ key: w.key, borders: w.borders }] }]);
      }
      return out;
    }
    case 'setColumnWidths':
      return op.columns.map((c) => [{ kind: 'width', sheet: op.sheet, col: c.col }, { type: 'setColumnWidths', sheet: op.sheet, columns: [{ ...c }] }]);
    case 'setRowHeights':
      return op.rows.map((r) => [{ kind: 'height', sheet: op.sheet, row: r.row }, { type: 'setRowHeights', sheet: op.sheet, rows: [{ ...r }] }]);
    case 'setHidden':
      return [[{ kind: 'hidden', sheet: op.sheet, axis: op.axis }, op]];
    case 'setDefaultSizes': {
      const out: Array<[FieldId, LwwOperation]> = [];
      const { sheet, rowHeight, colWidth } = op;
      if (rowHeight !== undefined) out.push([{ kind: 'size', sheet, axis: 'row' }, { type: 'setDefaultSizes', sheet, rowHeight }]);
      if (colWidth !== undefined) out.push([{ kind: 'size', sheet, axis: 'col' }, { type: 'setDefaultSizes', sheet, colWidth }]);
      return out;
    }
    case 'setFrozen':
      return [[{ kind: 'frozen', sheet: op.sheet }, op]];
    case 'setConditionalFormats':
      return [[{ kind: 'cf', sheet: op.sheet }, op]];
    case 'setSheetMeta':
      return [[{ kind: 'meta', sheet: op.sheet }, op]];
    case 'setObject':
      return [[{ kind: 'object', sheet: op.sheet, object: op.list, id: op.object.id }, op]];
    case 'removeObject':
      return [[{ kind: 'object', sheet: op.sheet, object: op.list, id: op.id }, op]];
  }
}

/** The fields an LWW operation writes, each as an operation writing only it. */
export function operationFields(op: LwwOperation): Array<[string, LwwOperation]> {
  return operationFieldEntries(op).map(([id, single]) => [encodeFieldId(id), single]);
}
