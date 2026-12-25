/** What was copied or cut last: what is on its cells, and which of them the next paste moves. */
import { isTableOperation } from '../collab/batch.js';
import type { Operation, TransformContext } from '../collab/operations.js';
import { inRange, moveRange, rangesOverlap } from '../objects/collection.js';
import type { SheetObjects } from '../sheet-objects.js';
import { formulaRewrite } from '../tables/operations.js';
import { type CellCoord, type SelectionRange, type SheetMerge, cellKey, parseKey } from '../types.js';
import { type StructureChange, adjustFormulaForStructureChange, renameSheetInFormula } from '../utils/references.js';

/** The sheet something was copied from, by id, and its objects at the time. */
export interface CopySource {
  readonly sheet: string;
  readonly objects: SheetObjects;
}

/** A cut whose formulas the next paste moves as they are, unless the grid changes before. */
export class PendingCut {
  /** The formulas that were cleared, by the cell they were in */
  readonly formulas = new Map<string, string>();
  /** A paste is about to move them */
  claimed = false;
  /** The cells were cleared: before that, the clipboard is still being written */
  cleared = false;

  /** @param mutations - The count of changes to the grid (`_mutationCount`) with the one that clears the cells */
  constructor(public mutations: number) {}
}

export class CopiedCells {
  private _source: CopySource | null = null;
  /** Of a cut that was made: the cells whose content stayed, and the count of changes to the grid since (`_mutationCount`) */
  private _cut: { stayed: ReadonlySet<string>; mutations: number } | null = null;
  /** Where the copied cells are now: rows and columns can move while they wait */
  private _range: SelectionRange | null = null;
  private _moved: StructureChange[] = [];

  get source(): CopySource | null {
    return this._source;
  }

  copy(source: CopySource, range: SelectionRange): void {
    this._source = source;
    this._range = range;
    this._moved = [];
    this._cut = null;
  }

  /** The copied cells were cleared, all but `stayed` (locked, or kept by the page). */
  cut(source: CopySource, stayed: Iterable<string>, mutations: number): void {
    if (this._source === source) this._cut = { stayed: new Set(stayed), mutations };
  }

  /** Another sheet is shown: a cut goes on there. */
  sheetShown(): void {
    if (this._cut) this._cut.mutations++;
  }

  /** The cells were pasted, or the cut was given up: from now on they are copies. */
  settle(source = this._source): void {
    if (this._source === source) this._cut = null;
  }

  /**
   * A change that is not the user's is about to be made: a cut goes on being
   * one unless it writes into the cells that were cut or sorts them. The
   * formulas that are moved as they are follow rows, columns and names.
   * Everything else stays as it was when it was cut: comments are found by
   * their id, merged cells by where they are now (`merges()`).
   *
   * @param mutations - The count of changes to the grid now
   * @returns To be called with the count after it
   */
  follow(ops: readonly Operation[], mutations: number, pending: PendingCut | null, names: TransformContext): (mutations: number) => void {
    const cuts = [this._cut?.mutations === mutations ? this._cut : null, pending && pending.mutations === mutations + (pending.cleared ? 0 : 1) ? pending : null];
    if (!cuts.some(Boolean)) return () => {};
    // An operation finds the names that those before it gave
    const renamed = new Map<string, string>();
    const now: TransformContext = { ...names, sheetName: (id) => renamed.get(id) ?? names.sheetName(id) };
    for (const op of ops) {
      if (!this._follows(op, pending, now)) return () => {};
      if (op.type === 'renameSheet') renamed.set(op.sheet, op.name);
    }
    return (after) => {
      for (const cut of cuts) if (cut) cut.mutations += after - mutations;
    };
  }

  /** Whether a cut goes on over an operation. */
  private _follows(op: Operation, pending: PendingCut | null, names: TransformContext): boolean {
    const { sheet } = this._source!;
    const here = 'sheet' in op && op.sheet === sheet;
    const own = names.sheetName(sheet) ?? '';
    const range = this._range;
    const rewrite = (change: (formula: string, at: string) => string) => {
      for (const [key, formula] of pending?.formulas ?? []) pending!.formulas.set(key, change(formula, key));
    };
    switch (op.type) {
      case 'setCells':
        return !here || !range || !op.cells.some(({ key }) => inRange(range, parseKey(key).row, parseKey(key).col));
      case 'sort':
        return !here || !range || !rangesOverlap(range, op.range);
      case 'removeSheet':
        return !here;
      case 'structure':
        if (here) {
          // The cells to clear are known by where they are
          if (pending && !pending.cleared) return false;
          this._range = range && moveRange(range, op);
          this._moved.push(op);
        }
        rewrite((formula) => adjustFormulaForStructureChange(formula, op, { formulaSheet: own, changedSheet: names.sheetName(op.sheet) }));
        return true;
      case 'renameSheet':
        rewrite((formula) => renameSheetInFormula(formula, names.sheetName(op.sheet) ?? '', op.name));
        return true;
    }
    const by = isTableOperation(op) ? formulaRewrite(op, names.sheetName(op.sheet) ?? '') : undefined;
    if (by) rewrite((formula, key) => (by.mentions(formula) ? by.rewrite(formula, { sheet: own, ...parseKey(key) }) : formula));
    return true;
  }

  /** Copied merges where they are on their sheet now; without those that are gone. */
  merges(copied: readonly SheetMerge[]): SheetMerge[] {
    return copied.flatMap((merge) => {
      const range = this._moved.reduce<SelectionRange | null>((r, change) => r && moveRange(r, change), merge.range);
      return range ? [{ ...merge, range }] : [];
    });
  }

  /**
   * Whether a paste of `source` moves what is on a cell; null when it moves
   * nothing: it was copied, pasted before, or the grid changed since (the cut
   * was undone, another value was entered).
   */
  moves(source: CopySource | null, mutations: number): ((cell: CellCoord) => boolean) | null {
    const cut = this._source === source ? this._cut : null;
    return cut && cut.mutations === mutations ? ({ row, col }) => !cut.stayed.has(cellKey(row, col)) : null;
  }
}
