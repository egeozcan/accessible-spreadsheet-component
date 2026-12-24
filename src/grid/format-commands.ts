/**
 * What users and the API do to the formats of cells: the grid's formatting
 * methods, without what they say. A user's change leaves out locked cells
 * and hidden lines, can be vetoed (`before-format-change`) and is one undo
 * step.
 */
import { type BorderPreset, bordersOfRange, changeRangeBorders, presetEdges } from '../formats/borders.js';
import { changeCodeDecimals } from '../formats/decimals.js';
import { type CellFormatChange, type SelectionFormat, type SelectionFormatChange, mergeFormat, summarizeFormats } from '../formats/merge.js';
import {
  type BorderEdge, type CellCoord, type CellData, type CellFormat, type FormatChangeDetail, type GridData, type NumberFormatOptions,
  type RangeBorderChange, type SelectionRange, cellKey, formatsEqual, parseKey,
} from '../types.js';
import { inRange } from '../objects/collection.js';
import type { MergeIndex } from '../merges/merge.js';
import type { AxisLayout } from './axis-layout.js';
import type { CellDelta } from './state-types.js';

export interface FormatHost {
  readonly cells: GridData;
  readonly range: SelectionRange;
  readonly active: CellCoord;
  readonly rows: AxisLayout;
  readonly cols: AxisLayout;
  readonly merges: MergeIndex;
  isLocked(key: string): boolean;
  /** Finish a large paste under way: what it holds back are the cells as they were */
  finish(): void;
  /** Record and apply a change, as the user or as code */
  commit(deltas: CellDelta[], source: 'user' | 'programmatic'): void;
  /** Mark cells as locked or unlocked; not undoable */
  setUnlocked(range: SelectionRange, unlocked: boolean): void;
  /** Fires `before-format-change`; false when a listener refused */
  allowed(detail: FormatChangeDetail): boolean;
  changed(detail: FormatChangeDetail): void;
  /** Say how many cells were left out because they are locked */
  skipped(count: number): void;
}

const TOGGLES = ['bold', 'italic', 'underline', 'strikethrough'] as const;
export type FormatToggle = (typeof TOGGLES)[number];

export class FormatCommands {
  constructor(private readonly _host: FormatHost) {}

  // ─── Reading ───

  /** The format all selected cells have in common. */
  shared(): CellFormat {
    const { cells, range } = this._host;
    const rows = this._visibleRows();
    // More cells than the sheet stores: some have no format, so nothing is shared
    if (rows.length * (range.end.col - range.start.col + 1) - this._coveredCount() > cells.size) return {};
    const formats: CellFormat[] = [];
    for (const row of rows) {
      for (let col = range.start.col; col <= range.end.col; col++) {
        const id = this._contentKey(row, col);
        if (id === null) continue;
        const format = cells.get(id)?.format;
        if (!format) return {};
        formats.push(format);
      }
    }
    return withoutBlanks(summarizeFormats(formats).shared);
  }

  summary(): SelectionFormat {
    const { cells, range, rows, cols, merges } = this._host;
    const formats = new Set<CellFormat | undefined>();
    const borders: Array<[number, number, NonNullable<CellFormat['borders']>]> = [];
    let selected = 0;
    let unlocked = 0;
    const visit = (row: number, col: number, cell: CellData) => {
      if (cell.format?.borders) borders.push([rows.visibleIndex(row), cols.visibleIndex(col), cell.format.borders]);
      if (!inRange(range, row, col) || merges.mergeAt({ row, col })) return;
      count(cell);
    };
    const count = (cell: CellData) => {
      selected++;
      formats.add(cell.format);
      if (cell.unlocked) unlocked++;
    };
    // Merged cells count as one, which is as their anchor
    for (const { range: merged } of merges.intersecting(range)) {
      const shown = merges.mergeAt(merged.start)?.display;
      const anchor = shown && inRange(range, shown.row, shown.col) && cells.get(cellKey(merged.start.row, merged.start.col));
      if (anchor) count(anchor);
    }
    const { start, end } = this._visibleRange();
    const area = (end.row - start.row + 1) * (end.col - start.col + 1);
    if (area + 2 * (end.row - start.row + end.col - start.col) > cells.size) {
      for (const [key, cell] of cells) {
        const { row, col } = parseKey(key);
        if (!rows.isHidden(row) && !cols.isHidden(col)) visit(row, col, cell);
      }
    } else {
      // The lines at its edges may be on the cells around it
      for (let r = Math.max(0, start.row - 1); r <= Math.min(rows.visibleCount - 1, end.row + 1); r++) {
        for (let c = Math.max(0, start.col - 1); c <= Math.min(cols.visibleCount - 1, end.col + 1); c++) {
          const row = rows.visibleAt(r);
          const col = cols.visibleAt(c);
          const cell = cells.get(cellKey(row, col));
          if (cell) visit(row, col, cell);
        }
      }
    }
    const total = area - this._coveredCount();
    if (selected < total) formats.add(undefined);
    const { shared, mixed } = summarizeFormats(formats);
    // Merged cells are one, without lines inside
    const single = merges.isOneMerge(range);
    return {
      shared: withoutBlanks(shared),
      mixed,
      borders: bordersOfRange({ start, end }, borders),
      rows: single ? 1 : end.row - start.row + 1,
      cols: single ? 1 : end.col - start.col + 1,
      locked: unlocked === 0 ? true : unlocked === total ? false : 'mixed',
    };
  }

  // ─── Changing ───

  apply(cellIds: string[], format: CellFormatChange, source: 'user' | 'programmatic'): boolean {
    return this._change(new Map(cellIds.map((id) => [id, format])), { cellIds, format: format as CellFormat, source });
  }

  clear(cellIds: string[], source: 'user' | 'programmatic'): boolean {
    return this._change(new Map(cellIds.map((id) => [id, null])), { cellIds, format: {}, source });
  }

  /** The selected cells a user's change applies to; how many are locked is said. */
  selected(): { cellIds: string[]; locked: number } {
    const { range } = this._host;
    const cellIds: string[] = [];
    let locked = 0;
    for (const row of this._visibleRows()) {
      for (const col of this._host.cols.visibleBetween(range.start.col, range.end.col)) {
        const id = this._contentKey(row, col);
        if (id === null) continue;
        if (this._host.isLocked(id)) locked++;
        else cellIds.push(id);
      }
    }
    if (locked > 0) this._host.skipped(locked);
    return { cellIds, locked };
  }

  applyToSelection(format: CellFormatChange): number {
    const { cellIds } = this.selected();
    return cellIds.length > 0 && this.apply(cellIds, format, 'user') ? cellIds.length : 0;
  }

  /** Turn something on in all selected cells, or off when all have it. */
  toggle(prop: FormatToggle): void {
    const { cellIds } = this.selected();
    if (cellIds.length === 0) return;
    const on = cellIds.every((id) => this._host.cells.get(id)?.format?.[prop]);
    this.apply(cellIds, { [prop]: !on }, 'user');
  }

  setBorders(preset: BorderPreset, edge: BorderEdge | null): { count: number; locked: number } | null {
    return this.changeSelection({ borders: presetEdges(preset, edge) });
  }

  /**
   * Several changes to the selected cells as one step.
   *
   * @returns How many selected cells it was for and how many were left out; null when there was none, or a listener refused
   */
  changeSelection({ format, borders, unlocked }: SelectionFormatChange): { count: number; locked: number } | null {
    const { range, rows } = this._host;
    const { cellIds, locked } = this.selected();
    if (cellIds.length === 0 && unlocked === undefined) return null;
    const changes = new Map<string, CellFormatChange>(format ? cellIds.map((id) => [id, format]) : []);
    if (borders) {
      const chosen = new Set(cellIds);
      for (const [key, sides] of this._borderChanges(borders)) {
        // The cells around the selection have its outer lines too, and those a merge covers the lines around it
        const { row, col } = this._host.merges.anchorOf(parseKey(key));
        if (chosen.has(key) || !this._host.isLocked(cellKey(row, col))) changes.set(key, { ...changes.get(key), borders: sides });
      }
    }
    const detail: FormatChangeDetail = { cellIds: changes.size > 0 ? [...changes.keys()] : cellIds, format: { ...(format as CellFormat) }, source: 'user' };
    if (borders) detail.borders = borders;
    if (unlocked !== undefined) detail.unlocked = unlocked;
    if (!this._change(changes, detail)) return null;
    if (unlocked !== undefined) {
      for (const { range: merged } of this._host.merges.intersecting(range)) {
        if (rows.isHidden(merged.start.row)) this._host.setUnlocked({ start: merged.start, end: merged.start }, unlocked);
      }
      for (const [from, to] of runs(rows.visibleBetween(range.start.row, range.end.row))) {
        this._host.setUnlocked({ start: { row: from, col: range.start.col }, end: { row: to, col: range.end.col } }, unlocked);
      }
    }
    return { count: cellIds.length, locked };
  }

  /**
   * More or fewer decimal places, each cell in its own kind of number format.
   *
   * @returns The decimal places now shown (the active cell's, if it has some), null when no selected cell is a
   *   number; or null when a listener refused
   */
  changeDecimals(step: number): { shown: number | null; locked: number } | null {
    const { cells, active } = this._host;
    const { cellIds, locked } = this.selected();
    const activeKey = cellKey(active.row, active.col);
    const changes = new Map<string, CellFormatChange>();
    let shown: number | null = null;
    for (const id of cellIds) {
      const cell = cells.get(id);
      const next = cell && decimalsChanged(cell, step);
      if (!next) continue;
      if (id === activeKey || shown === null) shown = next.decimals;
      if (next.format) changes.set(id, { numberFormat: next.format });
    }
    if (changes.size > 0) {
      const [first] = changes.values();
      if (!this._change(changes, { cellIds: [...changes.keys()], format: { numberFormat: first.numberFormat }, source: 'user' })) return null;
    }
    return { shown, locked };
  }

  /** @param changes - By cell; null clears its format */
  private _change(changes: ReadonlyMap<string, CellFormatChange | null>, detail: FormatChangeDetail): boolean {
    const source = detail.source as 'user' | 'programmatic';
    this._host.finish();
    if (source === 'user' && !this._host.allowed(detail)) return false;
    const deltas: CellDelta[] = [];
    for (const [id, change] of changes) {
      const cell = this._host.cells.get(id);
      const before = cell?.format;
      const after = change ? mergeFormat(before, change) : undefined;
      // None at all is the same as an empty one
      if (change ? formatsEqual(before ?? {}, after ?? {}) : !before) continue;
      const value = cell?.rawValue ?? '';
      deltas.push({ id, before: value, after: value, formatBefore: before && { ...before }, formatAfter: after });
    }
    if (deltas.length === 0) return true;
    this._host.commit(deltas, source);
    this._host.changed(detail);
    return true;
  }

  // ─── Lines ───

  private _visibleRows(): number[] {
    const { rows, range } = this._host;
    return rows.visibleBetween(range.start.row, range.end.row);
  }

  /** The key of the cell whose format a cell shows, null for one that a merge covers. */
  private _contentKey(row: number, col: number): string | null {
    const { merges } = this._host;
    const at = merges.size === 0 ? { row, col } : merges.contentAt({ row, col });
    return at && cellKey(at.row, at.col);
  }

  /** How many visible cells of the selection are under a merge. */
  private _coveredCount(): number {
    const { merges, range, rows, cols } = this._host;
    let count = 0;
    for (const { range: merged } of merges.intersecting(range)) {
      const inside = (axis: AxisLayout, side: 'row' | 'col') =>
        axis.visibleBetween(Math.max(merged.start[side], range.start[side]), Math.min(merged.end[side], range.end[side])).length;
      const display = merges.mergeAt(merged.start)?.display;
      if (!display) continue;
      const { row, col } = display;
      const shown = row >= range.start.row && row <= range.end.row && col >= range.start.col && col <= range.end.col;
      count += inside(rows, 'row') * inside(cols, 'col') - (shown ? 1 : 0);
    }
    return count;
  }

  /** The selection counted in visible lines, where hidden ones are not between their neighbours. */
  private _visibleRange(): SelectionRange {
    const { range, rows, cols } = this._host;
    const at = (axis: AxisLayout, from: number, to: number) => {
      const lines = axis.visibleBetween(from, to);
      const first = axis.visibleIndex(lines[0] ?? axis.nearest(from));
      return [first, first + Math.max(0, lines.length - 1)];
    };
    const [top, bottom] = at(rows, range.start.row, range.end.row);
    const [left, right] = at(cols, range.start.col, range.end.col);
    return { start: { row: top, col: left }, end: { row: bottom, col: right } };
  }

  /** The sides of a cell that aren't inside a merge, where there are no lines. */
  private _outside(cell: CellCoord, sides: NonNullable<CellFormatChange['borders']>): NonNullable<CellFormatChange['borders']> {
    const { rows, cols, merges } = this._host;
    const range = merges.mergeAt(cell)?.range;
    if (!range) return sides;
    const { row, col } = cell;
    const out = { ...sides };
    const inside = (axis: AxisLayout, line: number, side: 'row' | 'col') => line >= 0 && line >= range.start[side] && line <= range.end[side] && !axis.isHidden(line);
    if (inside(rows, rows.next(row, -1), 'row')) delete out.top;
    if (inside(rows, rows.next(row, 1), 'row')) delete out.bottom;
    if (inside(cols, cols.next(col, -1), 'col')) delete out.left;
    if (inside(cols, cols.next(col, 1), 'col')) delete out.right;
    return out;
  }

  private _borderChanges(borders: RangeBorderChange): Map<string, NonNullable<CellFormatChange['borders']>> {
    const { rows, cols, merges } = this._host;
    const out = new Map<string, NonNullable<CellFormatChange['borders']>>();
    for (const [key, sides] of changeRangeBorders(this._visibleRange(), borders, { rows: rows.visibleCount, cols: cols.visibleCount })) {
      const { row, col } = parseKey(key);
      const cell = { row: rows.visibleAt(row), col: cols.visibleAt(col) };
      const shown = merges.size > 0 ? this._outside(cell, sides) : sides;
      if (Object.keys(shown).length > 0) out.set(cellKey(cell.row, cell.col), shown);
    }
    return out;
  }
}

/** What is set, and not to `false`; copies, so that the cells' own stay theirs. */
function withoutBlanks(format: CellFormat): CellFormat {
  const out: Record<string, unknown> = {};
  for (const [key, value] of Object.entries(format)) {
    if (value !== undefined && value !== false) out[key] = typeof value === 'object' ? { ...value } : value;
  }
  return out;
}

/** Sorted lines as runs of neighbours. */
function runs(lines: readonly number[]): Array<[from: number, to: number]> {
  const out: Array<[number, number]> = [];
  for (const line of lines) {
    const last = out[out.length - 1];
    if (last && line === last[1] + 1) last[1] = line;
    else out.push([line, line]);
  }
  return out;
}

const MOST_DECIMALS = 10;

/** The decimal places a cell gets, and its format when that is another one; null for dates and what is no number. */
function decimalsChanged(cell: CellData, step: number): { decimals: number; format?: NumberFormatOptions } | null {
  const current = cell.format?.numberFormat;
  if (current?.type === 'date') return null;
  if (current?.type === 'custom') {
    const custom = changeCodeDecimals(current.code ?? 'General', step, MOST_DECIMALS);
    if (!custom) return null;
    return custom.code === current.code ? { decimals: custom.decimals } : { decimals: custom.decimals, format: { type: 'custom', code: custom.code } };
  }
  if (!current && cell.type !== 'number') return null;
  // A number without a format starts from the decimals it shows
  const before = current ? (current.decimals ?? 2) : (/\.(\d+)/.exec(cell.displayValue)?.[1].length ?? 0);
  const decimals = Math.max(0, Math.min(MOST_DECIMALS, before + step));
  return decimals === before ? { decimals } : { decimals, format: { ...(current ?? { type: 'number' }), decimals } };
}

/** The codes of the custom number formats in cells, each once, in the order they are met. */
export function customCodes(sheets: Iterable<GridData>): string[] {
  const codes = new Set<string>();
  for (const cells of sheets) {
    for (const { format } of cells.values()) if (format?.numberFormat?.type === 'custom' && format.numberFormat.code) codes.add(format.numberFormat.code);
  }
  return [...codes].slice(0, 100);
}
