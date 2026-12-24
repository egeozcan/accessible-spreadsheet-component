/**
 * What of a sheet is in view, and where: pure functions of the layout of the
 * rows or columns (`AxisLayout`) and of the scrolled view on it. Everything
 * works on one axis; the grid has a `Pane` for its rows and one for its columns.
 */
import type { AxisLayout } from './axis-layout.js';

/** One axis of the scrolled view: a header that stays, frozen lines that stay under it, and the rest, which scrolls. */
export interface Pane {
  axis: AxisLayout;
  /** Scroll position in px */
  scroll: number;
  /** Size of the view in px, the header included; 0 before it has one */
  view: number;
  /** Size to go by until then */
  initial: number;
  /** Size of the header (the column letters above the rows, the row numbers left of the columns) */
  header: number;
  /** Number of frozen lines */
  frozen: number;
}

/** Size in px of the frozen lines (those that are not hidden). */
export function frozenSize({ axis, frozen }: Pane): number {
  return axis.start(frozen);
}

/** Lines rendered beyond each end of the view, for smooth scrolling. */
export const BUFFER = 5;

/**
 * The lines to render, ascending: those in view and a few around them, the
 * frozen ones, and `extras` (lines that must exist wherever the view is, such
 * as the active cell's: rendered on their own, not with all lines up to them).
 * `touching` counts a line that starts exactly where the view ends.
 */
export function renderedLines(pane: Pane, extras: readonly number[], touching = false): number[] {
  const { axis, scroll, frozen } = pane;
  const view = pane.view || pane.initial;
  const first = Math.max(0, axis.visibleIndex(axis.at(scroll)) - BUFFER);
  const inView = touching ? axis.visibleIndex(axis.at(scroll + view)) + 1 : axis.countBefore(scroll + view);
  const last = Math.min(axis.visibleCount, inView + BUFFER) - 1;
  const lines = last < first ? [] : axis.visibleBetween(axis.visibleAt(first), axis.visibleAt(last));
  const rendered = new Set(lines);
  // Frozen lines are always on screen, those that start inside the view: the
  // rest sit under its edge whatever the scroll, and a workbook freezing a
  // million rows would otherwise render them all
  for (let i = axis.toward(0, 1); i >= 0 && i < frozen && axis.start(i) < view; i = axis.next(i, 1)) rendered.add(i);
  for (const i of extras) if (!axis.isHidden(i)) rendered.add(i);
  return [...rendered].sort((a, b) => a - b);
}

/** The first and last line in view, without the header but with what the frozen lines cover. */
export function linesInView({ axis, scroll }: Pane, size: number): { first: number; last: number } {
  const first = axis.at(scroll);
  const end = axis.visibleAt(Math.max(0, axis.countBefore(scroll + size) - 1));
  return { first, last: Math.max(first, end) };
}

/**
 * How much of the lines from `first` to `last` is drawn, in px: all of them,
 * but of merged cells that start in the frozen lines and go on after them
 * only what is still scrolled into view, or they would lie over other cells.
 */
export function spanSize({ axis, scroll, frozen }: Pane, first: number, last: number): number {
  const start = axis.start(first);
  const end = axis.start(last + 1);
  return (first < frozen && last >= frozen ? Math.max(axis.start(frozen), end - scroll) : end) - start;
}

/** Px of the view in which lines scroll: without the header and the frozen lines. */
function scrollingRoom(pane: Pane): number {
  return Math.max(0, (pane.view || pane.initial) - pane.header - frozenSize(pane));
}

/**
 * The scroll position that shows a line, or those up to `last` (merged
 * cells): the present one when they are in view, else the nearest that puts
 * them there. With `snaps`, the nearest at which a line starts, where the
 * browser would go too, but maybe to the one before.
 */
export function scrollToShow(pane: Pane, line: number, last = line, snaps = false): number {
  const { axis, scroll, frozen, header } = pane;
  // Frozen lines never need scrolling; the others must clear the frozen area, which covers the start of the view
  if (line < frozen) return scroll;
  const start = axis.start(line);
  const size = spanSize(pane, line, last);
  const covered = frozenSize(pane);
  const free = scrollingRoom(pane);
  if (size > free) {
    // It can't be shown as a whole: left alone while it takes up most of the
    // view, else from its start. Aligning an end would alternate between the two.
    const shown = Math.min(start + size, scroll + covered + free) - Math.max(start, scroll + covered);
    return free > 0 && shown * 2 >= free ? scroll : Math.max(0, start - covered);
  }
  if (start - covered < scroll) return Math.max(0, start - covered);
  // Without the header, which would hide the line
  const room = (pane.view || pane.initial) - header;
  if (start + size <= scroll + room) return scroll;
  const top = start + size - room;
  if (!snaps) return top;
  const at = axis.at(top);
  return Math.min(axis.start(at) < top ? axis.start(at + 1) : top, start - covered);
}

/**
 * The scroll position that keeps what is at the start of the scrolling area
 * in place after lines got other sizes (`axis`). At the very start it stays there.
 */
export function scrollAfterResize(before: Pane, axis: AxisLayout): number {
  const { scroll, frozen } = before;
  if (scroll <= 0) return scroll;
  const top = scroll + frozenSize(before);
  const line = before.axis.at(top);
  return Math.max(0, axis.start(line) - axis.start(frozen) + Math.min(top - before.axis.start(line), axis.size(line)));
}

/**
 * Whether frozen lines leave room to scroll: for the two visible lines after
 * them, or half of the view when those are taller than that.
 */
export function canFreeze({ axis, view, header }: Pane, lines: number): boolean {
  const next = axis.nearest(lines);
  const after = axis.next(next, 1);
  const wanted = axis.size(next) + (after < 0 ? axis.defaultSize : axis.size(after));
  const room = view - header;
  return room - axis.start(lines) >= Math.min(wanted, Math.max(2 * axis.defaultSize, room / 2));
}

/** Whether any part of a line, or of those up to `last`, is in view. Frozen ones always are. */
export function isLineInView(pane: Pane, line: number, last = line): boolean {
  const { axis, scroll, frozen, header, view } = pane;
  if (line < frozen) return true;
  return axis.start(last + 1) > scroll + frozenSize(pane) && axis.start(line) < scroll + view - header;
}

/** How many visible lines Page Down (1) or Page Up (-1) moves from a line: what fits in the scrolling area, at least one. */
export function pageStep(pane: Pane, from: number, dir: 1 | -1): number {
  const { axis } = pane;
  const room = (pane.view || pane.initial) - frozenSize(pane) - pane.header;
  const start = axis.start(from);
  const index = axis.visibleIndex(from);
  const lines = dir === 1 ? axis.visibleIndex(axis.at(start + room)) - index : index - axis.countBefore(start - room);
  return Math.max(1, lines);
}

/**
 * The scroll position Page Down (1) or Page Up (-1) goes to inside a line
 * that is larger than the view, or null when it moves on to another line:
 * what is in the middle of such a line can't be reached otherwise.
 */
export function pageWithin(pane: Pane, line: number, dir: 1 | -1): number | null {
  const { axis, scroll, frozen } = pane;
  const room = scrollingRoom(pane);
  if (line < frozen || room <= 0 || axis.size(line) <= room) return null;
  const top = scroll + frozenSize(pane);
  const start = axis.start(line);
  const end = start + axis.size(line);
  if (start >= top + room || end <= top) return null;
  const left = dir === 1 ? end - top - room : top - start;
  return left < 1 ? null : scroll + dir * Math.min(left, room);
}

/**
 * Where a line, or those up to `last`, is in the view, in px from its edge,
 * header included, and how much of its start the header and the frozen lines
 * cover. For what is drawn over the cells and does not scroll with them.
 */
export function placeOf(pane: Pane, line: number, last = line): { start: number; size: number; covered: number } {
  const { axis, scroll, frozen, header } = pane;
  const fixed = line < frozen;
  const start = header + axis.start(line) - (fixed ? 0 : scroll);
  return { start, size: spanSize(pane, line, last), covered: fixed ? 0 : Math.max(0, header + frozenSize(pane) - start) };
}

/**
 * Place a menu or popup under a cell, inside the grid area. In a grid smaller
 * than the popup it takes the whole area and its content scrolls, so every
 * control stays reachable.
 *
 * @param last - The last row of the cell, when it is a merged one
 */
export function popupStyle(rows: Pane, cols: Pane, row: number, col: number, last = row): Record<string, string> {
  const margin = 4;
  const width = cols.view ? Math.max(0, Math.min(260, cols.view - 2 * margin)) : 260;
  const cell = placeOf(rows, row, last);
  let top = cell.start + cell.size;
  let left = placeOf(cols, col).start;
  if (cols.view) left = Math.max(margin, Math.min(left, cols.view - width - margin));
  // Room for 200px when the grid has it, moving up if needed; the whole height when it has not
  const wanted = rows.view ? Math.min(200, rows.view - 2 * margin) : 200;
  if (rows.view && top + wanted > rows.view - margin) top = rows.view - wanted - margin;
  top = Math.max(rows.view ? margin : 0, top);
  const styles: Record<string, string> = { top: `${top}px`, left: `${Math.max(0, left)}px`, width: `${width}px` };
  if (rows.view) styles['max-height'] = `${Math.max(0, rows.view - top - margin)}px`;
  return styles;
}

/** Place a note over the cells at the edge of the grid that has more room beside a row: it doesn't cover it. */
export function notePlace(rows: Pane, row: number, last = row): Record<string, string> {
  const { start, size } = placeOf(rows, row, last);
  return rows.view && start > rows.view - start - size ? { top: '4px' } : { bottom: '4px' };
}

// ─── In CSS ─────────────────────────────────────────
// Lines of the default size stay `var(…)`, so what is computed here follows
// the CSS variable exactly, whatever its unit.

/**
 * Sticky `top` of a frozen row: under the header and the visible rows before
 * it. `ownHeader`: the sheet has another default height than the header.
 */
export function stickyTop(rows: AxisLayout, row: number, ownHeader = false): string {
  const { defaults, px } = rows.before(row);
  const lines = ownHeader ? `var(--_header-height) + var(--_cell-height) * ${defaults}` : `var(--_cell-height) * ${defaults + 1}`;
  return `calc(${lines}${px ? ` + ${px}px` : ''})`;
}

/** Sticky `left` of a frozen column: right of the row header and the columns before it. */
export function stickyLeft(cols: AxisLayout, col: number): string {
  const { defaults, px } = cols.before(col);
  return `calc(var(--_row-header-width) + ${px}px + ${defaults} * var(--_cell-width))`;
}

/** `grid-template-columns`, with runs of default-width columns kept as `repeat()`. */
export function gridTemplateColumns(cols: AxisLayout): string {
  const parts = ['var(--_row-header-width)'];
  for (const { count, size, hidden } of cols.runs()) {
    const width = size === null ? 'var(--_cell-width)' : `${size}px`;
    if (count === 1) parts.push(width);
    else if (size === null || hidden) parts.push(`repeat(${count}, ${width})`);
    else parts.push(...Array<string>(count).fill(width));
  }
  return parts.join(' ');
}

// ─── Lines and the gaps between them ────────────────

/**
 * Lay out a sorted list of rendered lines across `total` slots, with a
 * spacer for every run of others, so the CSS grid keeps its geometry.
 */
export function layoutWithGaps<T>(lines: number[], total: number, item: (line: number) => T, gap: (start: number, count: number) => T): T[] {
  const out: T[] = [];
  let next = 0;
  for (const i of lines) {
    if (i > next) out.push(gap(next, i - next));
    out.push(item(i));
    next = i + 1;
  }
  if (total > next) out.push(gap(next, total - next));
  return out;
}
