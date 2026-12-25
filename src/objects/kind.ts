/**
 * What the workbook's plumbing (storage, operations, undo, structure
 * changes) needs to know about a kind of sheet object. A feature describes
 * its objects with one `ObjectKind`; `sheet-objects.ts` lists them all.
 * Names no feature.
 */
import type { NumberFormatOptions, SelectionRange } from '../types.js';
import type { StructureChange } from '../utils/references.js';

/** Checks of plain values, shared by everything that is stored. Each reports what is wrong and returns undefined. */
export interface ValueChecks {
  text(value: unknown, path: string, max: number): string | undefined;
  color(value: unknown, path: string): string | undefined;
  numberFormat(value: unknown, path: string): NumberFormatOptions | undefined;
  range(value: unknown, path: string, rows: number, cols: number): SelectionRange | undefined;
}

/** What `normalize()` checks an object against. */
export interface NormalizeContext {
  /** Where the object is in the input, for messages */
  path: string;
  /** Size of the sheet it is on */
  rows: number;
  cols: number;
  formulaLength: number;
  problem(path: string, message: string): void;
  check: ValueChecks;
}

export interface ObjectKind<T extends { id: string } = { id: string }> {
  /** The field of a stored sheet that holds the objects */
  readonly key: string;
  /** How many a user may have on one sheet */
  readonly limit: number;
  /** Shared as whole objects, last writer wins (`setObject`); false when the kind has operations of its own */
  readonly lastWriterWins: boolean;
  /** A clean copy of an object from outside, or null after reporting what is wrong with it */
  normalize(input: unknown, ctx: NormalizeContext): T | null;
  /**
   * The object after rows or columns of its own sheet (`sheet` is its name)
   * were inserted or deleted, formulas included; the same object when nothing
   * changes, null when what it is on was deleted.
   */
  adjust(object: T, change: StructureChange, sheet: string): T | null;
  /** The object on a sheet of `rows` x `cols`: the same when it fits, clipped where that makes sense, or null. */
  fit(object: T, rows: number, cols: number): T | null;
  /**
   * Rewrite the formulas it holds. `at` is the cell a relative formula is
   * written for. The same object when nothing changes.
   */
  mapFormulas(object: T, map: (formula: string, at?: { row: number; col: number }) => string): T;
  /**
   * The object after a sort on its sheet, for kinds that go with a cell's
   * content: `rowAfter` tells the row a cell's content is in now. The same
   * object when it isn't moved. Kinds without this stay in place.
   */
  permute?(object: T, rowAfter: RowAfterSort): T;
}

/** The row a cell's content went to with a sort; its own row when it stayed. */
export type RowAfterSort = (row: number, col: number) => number;

/** What a sort did: the row `order[i]` went to `targets[i]`, in the columns of `range`. */
export interface SortMove {
  range: SelectionRange;
  targets: readonly number[];
  order: readonly number[];
}

/** Made once for a sort, asked for every cell. */
export function rowsAfterSort({ range, targets, order }: SortMove): RowAfterSort {
  const to = new Map(order.map((from, i) => [from, targets[i]]));
  return (row, col) => (col >= range.start.col && col <= range.end.col ? (to.get(row) ?? row) : row);
}

/** An object id: 1 to 64 letters, digits, `_` or `-`. */
export function isObjectId(value: unknown): value is string {
  return typeof value === 'string' && /^[A-Za-z0-9_-]{1,64}$/.test(value);
}
