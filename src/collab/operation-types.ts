/**
 * The operations as types, and the two things about them every module may
 * ask: whether one is sequenced, and which fields one writes. Checking,
 * transforming and applying them is in `operations.ts` and `apply.ts`; this
 * module imports nothing but types, so features can describe operations.
 */
import type {
  CellFormat,
  ConditionalFormatRule,
  SelectionRange,
  SharedObjectKind,
  SheetChart,
  SheetPivot,
  SheetScenario,
  SheetSparkline,
  SheetTable,
  SortDirection,
  WorkbookCell,
} from '../types.js';
import type { StructureChange } from '../utils/references.js';

/**
 * Which operations a release knows, for hosts to compare when a client
 * connects: 1 is 2.2, 2 adds tables and sheet objects. A client or server
 * refuses the operations of a newer version.
 */
export const OPERATIONS_VERSION = 2;

// ─── Operations ─────────────────────────────────────────

/**
 * One cell write. `value` (the canonical raw value; `''` empties the cell)
 * and `format` (the whole format; `null` removes it) are separate: a write
 * that leaves one out leaves that part of the cell as it is.
 */
export interface CellWrite {
  key: string;
  value?: string;
  format?: CellFormat | null;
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

/** Add an object (pivot table, chart, sparklines, scenario) to a sheet, or replace the one with its id. */
export interface SetObjectOperation {
  type: 'setObject';
  sheet: string;
  /** Which of the sheet's lists of objects */
  list: SharedObjectKind;
  object: SheetPivot | SheetChart | SheetSparkline | SheetScenario;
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
  | { kind: 'cell'; sheet: string; key: string; part: 'v' | 'f' }
  | { kind: 'width'; sheet: string; col: number }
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

export function operationFieldEntries(op: LwwOperation): Array<[FieldId, LwwOperation]> {
  switch (op.type) {
    case 'setCells': {
      const out: Array<[FieldId, LwwOperation]> = [];
      for (const w of op.cells) {
        if (w.value !== undefined)
          out.push([{ kind: 'cell', sheet: op.sheet, key: w.key, part: 'v' }, { type: 'setCells', sheet: op.sheet, cells: [{ key: w.key, value: w.value }] }]);
        if (w.format !== undefined)
          out.push([{ kind: 'cell', sheet: op.sheet, key: w.key, part: 'f' }, { type: 'setCells', sheet: op.sheet, cells: [{ key: w.key, format: w.format }] }]);
      }
      return out;
    }
    case 'setColumnWidths':
      return op.columns.map((c) => [{ kind: 'width', sheet: op.sheet, col: c.col }, { type: 'setColumnWidths', sheet: op.sheet, columns: [{ ...c }] }]);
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
