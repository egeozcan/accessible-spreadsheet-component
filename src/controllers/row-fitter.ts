/**
 * How tall rows have to be for the wrapped and large text in them. Measured
 * on this client, with its fonts and the reader's own spacing, so it is
 * never stored or sent. Rows that were not drawn yet count as the default.
 */
import type { CellData, GridData } from '../types.js';
import { cellKey, parseKey } from '../types.js';
import { hasContent } from '../utils/cells.js';
import { mayNeedHeight } from '../utils/row-fit.js';

/** A cell as it is drawn, for what decides its height. */
export interface FitCell {
  text: string;
  /** Width of its column in px */
  width: number;
  /** Classes and inline styles that decide its padding and font */
  classes: string;
  styles: Record<string, string>;
  /** Px taken beside the text by what is in the cell */
  beside: number;
}

/** The sheet whose rows are fitted. `id` is any object that stands for it. */
export interface FitSheet {
  id: object;
  data: GridData;
  /** Height of a row that has nothing to fit */
  height: number;
  /** A cell that may need more; null when it doesn't after all (its column is hidden) */
  cell(row: number, col: number, stored: CellData): FitCell | null;
}

type Heights = ReadonlyMap<number, number>;
const NONE: Heights = new Map();
/** Space between text and the lines around it */
const AIR = 2;
const MOST_KEPT = 5000;

export class RowFitter {
  /** Rows taller than the default, for each sheet */
  private readonly _sheets = new WeakMap<object, Heights>();
  /** Columns of the cells that may need more than the default, by row; null when it has to be found out again */
  private _tall: { sheet: object; height: number; rows: Map<number, Set<number>> } | null = null;
  /** Rows whose cells changed since they were fitted; `all` after a change that can be anywhere */
  private _changed: Set<number> | 'all' = new Set();
  private _merged: { fitted: Heights; own: Heights; sizes: Heights } | null = null;
  private readonly _measured = new Map<string, number>();
  /** Something was to be measured before there was a layout to do it in */
  unmet = false;

  /** @param _root - An empty, hidden element inside the grid that has its font */
  constructor(private readonly _root: () => HTMLElement | null) {}

  /** The heights found so far, of rows that need more than the default. The same map until one changes. */
  heights(sheet: object): Heights {
    return this._sheets.get(sheet) ?? NONE;
  }

  /** These with the heights set by hand, which win. */
  sizes(sheet: object, own: Heights): Heights {
    const fitted = this.heights(sheet);
    if (fitted.size === 0) return own;
    if (this._merged?.fitted !== fitted || this._merged.own !== own) this._merged = { fitted, own, sizes: new Map([...fitted, ...own]) };
    return this._merged.sizes;
  }

  /** Whether any row of the sheet is or may have to be fitted. */
  hasWork(sheet: Pick<FitSheet, 'id' | 'data' | 'height'>): boolean {
    return this.heights(sheet.id).size > 0 || this.hasTall(sheet);
  }

  /** Cells changed: those of the sheet shown with these keys, or any of any sheet. */
  invalidate(sheet: Pick<FitSheet, 'id' | 'data'> | null, keys?: Iterable<string>): void {
    if (!sheet || !keys) {
      this._tall = null;
      this._changed = 'all';
      return;
    }
    const tall = this._tall?.sheet === sheet.id ? this._tall : null;
    if (!tall) this._tall = null;
    for (const key of keys) {
      const { row, col } = parseKey(key);
      if (this._changed !== 'all') this._changed.add(row);
      if (!tall) continue;
      const cell = sheet.data.get(key);
      const cols = tall.rows.get(row);
      if (cell && hasContent(cell) && mayNeedHeight(cell.format, tall.height)) {
        if (cols) cols.add(col);
        else tall.rows.set(row, new Set([col]));
      } else if (cols?.delete(col) && cols.size === 0) tall.rows.delete(row);
    }
  }

  /** The font, the spacing or the columns changed: everything has to be measured again. */
  reset(): void {
    this._measured.clear();
    this.unmet = false;
    this._changed = 'all';
  }

  /** Whether a cell of the sheet may need more than the default height. Decided from the cells alone, not from what is in view. */
  hasTall(sheet: Pick<FitSheet, 'id' | 'data' | 'height'>): boolean {
    return this._tallCells(sheet).size > 0;
  }

  private _tallCells({ id, data, height }: Pick<FitSheet, 'id' | 'data' | 'height'>): Map<number, Set<number>> {
    if (this._tall?.sheet === id && this._tall.height === height) return this._tall.rows;
    const rows = new Map<number, Set<number>>();
    for (const [key, cell] of data) {
      if (!cell.format || !mayNeedHeight(cell.format, height) || !hasContent(cell)) continue;
      const { row, col } = parseKey(key);
      const cols = rows.get(row);
      if (cols) cols.add(col);
      else rows.set(row, new Set([col]));
    }
    this._tall = { sheet: id, height, rows };
    return rows;
  }

  /**
   * Fit the rows about to be drawn; the others keep what was found, unless
   * their cells changed: then they count as the default until they are drawn.
   * Everything new is measured in one layout. Returns whether a height changed.
   */
  fit(sheet: FitSheet, drawn: readonly number[]): boolean {
    const before = this.heights(sheet.id);
    const tall = this._tallCells(sheet);
    const changed = this._changed;
    this._changed = new Set();
    if (tall.size === 0 && before.size === 0) return false;

    const next = new Map<number, number>();
    if (changed !== 'all') for (const [row, height] of before) if (!changed.has(row)) next.set(row, height);
    const cells = new Map<number, Array<{ key: string; cell: FitCell }>>();
    for (const row of drawn) {
      next.delete(row);
      const found = [];
      for (const col of tall.get(row) ?? []) {
        const stored = sheet.data.get(cellKey(row, col));
        const cell = stored && sheet.cell(row, col, stored);
        if (cell && cell.text !== '') found.push({ key: keyOf(cell), cell });
      }
      if (found.length > 0) cells.set(row, found);
    }
    if (!this._measure([...cells.values()].flat())) {
      this._changed = 'all';
      return false;
    }
    for (const [row, found] of cells) {
      const height = Math.max(...found.map(({ key }) => this._measured.get(key) ?? 0));
      if (height > sheet.height) next.set(row, height);
    }
    if (next.size === before.size && [...next].every(([row, height]) => before.get(row) === height)) return false;
    this._sheets.set(sheet.id, next);
    return true;
  }

  /** False when there is nothing to measure in: the grid is not drawn yet, or hidden. */
  private _measure(cells: ReadonlyArray<{ key: string; cell: FitCell }>): boolean {
    const missing = new Map(cells.filter(({ key }) => !this._measured.has(key)).map(({ key, cell }) => [key, cell]));
    if (missing.size === 0) return true;
    const root = this._root();
    if (!root) {
      this.unmet = true;
      return false;
    }
    if (this._measured.size + missing.size > MOST_KEPT) {
      this._measured.clear();
      for (const { key, cell } of cells) missing.set(key, cell);
    }
    const box = document.createElement('div');
    const drawn = [...missing].map(([key, cell]) => ({ key, el: drawnCell(cell) }));
    box.append(...drawn.map(({ el }) => el));
    root.append(box);
    const heights = drawn.map(({ key, el }) => ({ key, height: el.offsetHeight }));
    box.remove();
    if (heights.every(({ height }) => height === 0)) {
      this.unmet = true;
      return false;
    }
    for (const { key, height } of heights) this._measured.set(key, height + AIR);
    return true;
  }
}

const keyOf = ({ text, width, classes, styles, beside }: FitCell): string =>
  `${width}|${beside}|${classes}|${Object.entries(styles).map((entry) => entry.join(':')).join(';')}|${text}`;

function drawnCell({ text, width, classes, styles, beside }: FitCell): HTMLElement {
  const el = document.createElement('div');
  el.className = `ls-cell ${classes}`;
  // Through the CSSOM: a strict content security policy refuses a style attribute
  for (const [name, value] of Object.entries({ ...styles, width: `${width}px`, height: 'auto' })) el.style.setProperty(name, value);
  if (beside > 0) {
    const space = document.createElement('span');
    space.style.flex = `0 0 ${beside}px`;
    el.append(space);
  }
  const span = document.createElement('span');
  span.className = 'cell-text';
  span.textContent = text;
  el.append(span);
  return el;
}
