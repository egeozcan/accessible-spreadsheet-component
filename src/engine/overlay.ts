/**
 * The state of a what-if evaluation (`FormulaEngine.evaluateWith()` and the
 * `TABLE` function): cells read as if they held something else, on top of the
 * workbook as it is computed. Nothing of it reaches the sheets or the
 * engine's caches.
 */
import type { CellData } from '../types.js';
import { MAX_COLS } from './parser.js';
import type { EngineSheet, RangeValue } from './values.js';

/** What a cell is read as: raw text or, with `raw` just `=`, a value that no text gives exactly. */
export interface Replacement {
  sheet: EngineSheet;
  row: number;
  col: number;
  cell: Pick<CellData, 'rawValue'>;
  /** The value, when `cell` can't say it; an error is its code */
  value?: unknown;
}

export interface Size {
  rows: number;
  cols: number;
}

/** A range read before: its values, and where in it the cells are that must be read again. */
export interface RangeTemplate {
  value: RangeValue;
  again: number[];
}

/** What the replaced cells can change, by cell id. The same for every value put into them. */
export interface Reach {
  /** The state of the engine's dependency graph it was made from */
  readonly version: number;
  /** Cells whose value may be another one, with the cells they spill over */
  affected: Set<number>;
  /** Those of them that are formulas whose spill may be larger or smaller */
  spillers: number[];
  /** Ranges read, by sheet and corners; null for one that is mostly affected */
  ranges: Map<string, RangeTemplate | null>;
  /** About how many bytes these take, counted when there is a limit */
  bytes: number;
}

export class Overlay<Pass> {
  /** The cells read as something else, by id */
  replaced: ReadonlyMap<number, Replacement> = new Map();
  reach: Reach | null = null;
  /** Ids of cells that turned out to be affected too (a spill now reaches them) */
  also: number[] = [];
  /** How far the spills of affected formulas go now, where that was found to differ; null for one that doesn't spill */
  sizes: ReadonlyMap<number, Size | null> = new Map();
  /** Cells these spill over, with their formula's cell */
  private _covered = new Map<number, number>();
  /** The used part of sheets with replaced cells, once worked out */
  readonly used = new Map<number, Size>();
  /** How far the spills on all sheets go, once worked out */
  spillReach: SpillReach | null = null;

  constructor(
    /** The recalculation it is part of, which computes unaffected cells; null when they are as last computed */
    readonly base: Pass | null,
    /** The cells being evaluated in `base` */
    readonly baseEvaluating: Set<number>,
    /** Those, and the ones being evaluated here */
    readonly evaluating: Set<number>,
    /** Whether the dependency graph says what is affected; otherwise everything counts as such */
    readonly known: boolean,
    /** Set for the `TABLE` function: the formula's cell, or -1 when it is in none */
    readonly table: number | null
  ) {}

  /** Start evaluating with other replacements (of the same cells). */
  replace(replaced: ReadonlyMap<number, Replacement>): void {
    this.replaced = replaced;
    this.used.clear();
    this.setSizes(new Map());
  }

  setSizes(sizes: ReadonlyMap<number, Size | null>): void {
    this.sizes = sizes;
    this.spillReach = null;
    this._covered.clear();
    for (const [anchor, size] of sizes) {
      if (size) for (const id of spilledIds(anchor, size)) if (!this._covered.has(id)) this._covered.set(id, anchor);
    }
  }

  /** The formula cell that spills over a cell; `shown` is the one that does on the sheet. */
  ownerOf(id: number, shown: number | undefined): number | undefined {
    const owner = this._covered.get(id);
    if (owner !== undefined) return owner;
    return shown !== undefined && this.sizes.has(shown) ? undefined : shown;
  }
}

/** The cells a spill covers beside its formula's own. */
export function* spilledIds(anchor: number, size: Size): Iterable<number> {
  for (let r = 0; r < size.rows; r++) {
    for (let c = r === 0 ? 1 : 0; c < size.cols; c++) yield anchor + r * MAX_COLS + c;
  }
}

/** Whether two spills are the same, or neither is one. */
export function sameSize(a: Size | null, b: Size | null): boolean {
  return a === b || (a !== null && b !== null && a.rows === b.rows && a.cols === b.cols);
}

/**
 * How far spills go down and to the right: the furthest and the second
 * furthest, so that one formula's own spill can be left out.
 */
export interface SpillReach {
  rows: number;
  rowsBy: number;
  rowsNext: number;
  cols: number;
  colsBy: number;
  colsNext: number;
}
