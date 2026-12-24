/**
 * What fills and AutoSum write, worked out from the sheet and the selection.
 * Rows hidden by the filter are neither filled from nor written to. Nothing
 * here writes: the component vets the updates, applies and records them.
 */
import { numberFormatKind } from '../formats/options.js';
import type { LocaleDefinition } from '../locale/locale.js';
import type { MergeIndex } from '../merges/merge.js';
import { repeatedMerges } from '../merges/writes.js';
import { type CellData, type SelectionRange, cellKey, coordToRef } from '../types.js';
import { seriesFor } from '../utils/series.js';
import type { AxisLayout } from './axis-layout.js';
import { shiftFormula } from './formula-text.js';
import type { CellUpdate } from './state-types.js';

export interface FillSheet {
  rows: AxisLayout;
  cols: number;
  locale: LocaleDefinition | null;
  /** Whether a cell shows something */
  isFilled(row: number, col: number): boolean;
  /** The cell a fill copies from; a value spilled into it is a plain value unless `inSource` has the formula */
  source(key: string, inSource: (row: number, col: number) => boolean): CellData | undefined;
  /** The number a cell holds as a literal, or null */
  literalNumber(cell: CellData | undefined): number | null;
  /** The merged cells: those of what is filled from are filled along */
  merges?: MergeIndex;
}

/** The cell that has what a cell shows, null for one that a merge covers. */
const contentAt = ({ merges }: FillSheet, row: number, col: number) => (merges ? merges.contentAt({ row, col }) : { row, col });

export type FillDirection = 'down' | 'right';

const steps = (from: number, to: number) => Array.from({ length: Math.max(0, to - from + 1) }, (_, i) => from + i);
const inRange = ({ start, end }: SelectionRange, row: number, col: number) =>
  row >= start.row && row <= end.row && col >= start.col && col <= end.col;
const copyRange = ({ start, end }: SelectionRange): SelectionRange => ({ start: { ...start }, end: { ...end } });

/** The lines Ctrl+D (Ctrl+R) fills from and to: see `planFill()`. Null when there is nothing to fill from. */
function linesToFill(sheet: FillSheet, { start, end }: SelectionRange, direction: FillDirection): { source: number; targets: number[] } | null {
  const down = direction === 'down';
  const along = down ? sheet.rows.visibleBetween(start.row, end.row) : steps(start.col, end.col);
  if (along.length === 0) return null;
  if (along.length > 1) return { source: along[0], targets: along.slice(1) };
  const before = down ? sheet.rows.next(along[0], -1) : along[0] - 1;
  return before < 0 ? null : { source: before, targets: along };
}

/**
 * Fill down (Ctrl+D) or right (Ctrl+R): the first row/column of the range
 * goes into the rest of it, with relative references shifted and formats
 * copied. A single row/column is filled from the row above / column to the
 * left instead. Null when there is nothing to fill from.
 */
export function planFill(sheet: FillSheet, { start, end }: SelectionRange, direction: FillDirection): CellUpdate[] | null {
  const down = direction === 'down';
  const lines = linesToFill(sheet, { start, end }, direction);
  if (!lines) return null;
  const { source, targets } = lines;
  const rows = sheet.rows.visibleBetween(start.row, end.row);
  const cols = steps(start.col, end.col);

  const updates: CellUpdate[] = [];
  for (const target of targets) {
    for (const cross of down ? cols : rows) {
      const keyAt = (p: number) => (down ? cellKey(p, cross) : cellKey(cross, p));
      const at = down ? contentAt(sheet, source, cross) : contentAt(sheet, cross, source);
      const own = at && sheet.source(cellKey(at.row, at.col), (r, c) =>
        down ? r === source && cols.includes(c) : c === source && rows.includes(r)
      );
      // A cell under a merge gives its lines on, not a value
      const from = own ?? (at ? undefined : blanked(sheet.source(keyAt(source), () => false)));
      const offset = target - source;
      updates.push({
        id: keyAt(target),
        value: shiftFormula(from?.rawValue ?? '', down ? offset : 0, down ? 0 : offset),
        format: from?.format ?? null,
      });
    }
  }
  return updates;
}

function blanked(cell: CellData | undefined): CellData | undefined {
  return cell && { ...cell, rawValue: '' };
}

/** The merged cells that `planFill()` or, with a `target`, `planAutoFill()` makes where it fills to. */
export function filledMerges(sheet: FillSheet, range: SelectionRange, direction: FillDirection, target?: SelectionRange): SelectionRange[] {
  const { merges, rows } = sheet;
  if (!merges || merges.size === 0) return [];
  const axis = direction === 'down' ? 'row' : 'col';
  let source = range;
  let [from, to]: number[][] = [[], []];
  if (target) {
    const lines = ({ start, end }: SelectionRange) => (axis === 'row' ? rows.visibleBetween(start.row, end.row) : steps(start.col, end.col));
    [from, to] = [lines(range), lines(target)];
  } else {
    const lines = linesToFill(sheet, range, direction);
    if (!lines) return [];
    [from, to] = [[lines.source], [lines.source, ...lines.targets]];
    source = { start: { ...range.start, [axis]: lines.source }, end: { ...range.end, [axis]: lines.source } };
  }
  const whole = merges.intersecting(source).map((m) => m.range).filter(({ start, end }) => inRange(source, start.row, start.col) && inRange(source, end.row, end.col));
  return repeatedMerges(whole, from, to, axis);
}

/**
 * The leading rows (or columns) of a range that contain data, which a series
 * is filled from: how many of its lines there are, and the last with data.
 */
export function seedLines(
  sheet: FillSheet,
  { start, end }: SelectionRange,
  direction: FillDirection
): { seeds: number; of: number; last: number } {
  const down = direction === 'down';
  const rows = sheet.rows.visibleBetween(start.row, end.row);
  const cols = steps(start.col, end.col);
  const along = down ? rows : cols;
  const cross = down ? cols : rows;
  const hasData = (line: number) => cross.some((x) => (down ? sheet.isFilled(line, x) : sheet.isFilled(x, line)));
  const empty = along.findIndex((line) => !hasData(line));
  const seeds = empty < 0 ? along.length : empty;
  return { seeds, of: along.length, last: along[seeds - 1] };
}

/**
 * The range a fill-handle drag from `source` to cell (row, col) covers, along
 * the axis the pointer has moved further past the source, or null while it
 * is still inside.
 */
export function fillTargetFor(source: SelectionRange, row: number, col: number): SelectionRange | null {
  const below = row - source.end.row;
  const above = source.start.row - row;
  const right = col - source.end.col;
  const left = source.start.col - col;
  const vertical = Math.max(below, above, 0);
  const horizontal = Math.max(right, left, 0);
  if (vertical === 0 && horizontal === 0) return null;
  const target = copyRange(source);
  if (vertical >= horizontal) {
    if (below > 0) target.end.row = row;
    else target.start.row = row;
  } else if (right > 0) target.end.col = col;
  else target.start.col = col;
  return target;
}

/**
 * The range extended down to the last row of the data in the column to its
 * left (or, if that is empty, to its right), as Excel does on a fill-handle
 * double-click, stopping above the first filled cell below the range. Null
 * when there is nothing to fill.
 */
export function fillDownTarget(sheet: FillSheet, range: SelectionRange): SelectionRange | null {
  const { start, end } = range;
  const cols = steps(start.col, end.col);
  for (const beside of [start.col - 1, end.col + 1]) {
    if (beside < 0 || beside >= sheet.cols) continue;
    let last = end.row;
    for (let r = sheet.rows.next(end.row, 1); r >= 0; r = sheet.rows.next(r, 1)) {
      if (!sheet.isFilled(r, beside) || cols.some((c) => sheet.isFilled(r, c))) break;
      last = r;
    }
    if (last > end.row) return { start: { ...start }, end: { row: last, col: end.col } };
  }
  return null;
}

/**
 * Fill `target` (which contains `source` and extends it along one axis) from
 * `source`, as the fill handle does. Each line of the source along the fill
 * direction is handled separately:
 *
 * - series continue as `seriesFor()` describes: numbers by their linear
 *   trend (1, 2 → 3, 4), single dates by a day, day and month names, and
 *   text ending in a number (Item 1 → Item 2);
 * - anything else repeats, with formulas' relative references shifted and
 *   formats copied.
 */
export function planAutoFill(sheet: FillSheet, source: SelectionRange, target: SelectionRange): CellUpdate[] {
  const vertical = target.start.row < source.start.row || target.end.row > source.end.row;
  const along = vertical ? 'row' : 'col';
  const cross = vertical ? 'col' : 'row';
  // Positions along and across the fill, without rows hidden by the filter:
  // a series continues on the visible rows as if the hidden ones weren't there
  const positions = (axis: 'row' | 'col', { start, end }: SelectionRange) =>
    axis === 'row' ? sheet.rows.visibleBetween(start.row, end.row) : steps(start.col, end.col);
  const span = positions(along, target);
  const linePositions = positions(along, source);
  const lineLength = linePositions.length;
  if (lineLength === 0) return [];
  const lineStart = span.indexOf(linePositions[0]);
  // A formula on a row the filter hides is not part of what is filled from
  const inSource = (r: number, c: number) => inRange(source, r, c) && !sheet.rows.isHidden(r);

  const updates: CellUpdate[] = [];
  for (const x of positions(cross, source)) {
    const keyAt = (p: number) => (vertical ? cellKey(p, x) : cellKey(x, p));
    const contents = linePositions.map((p) => (vertical ? contentAt(sheet, p, x) : contentAt(sheet, x, p)));
    const line = contents.map((at, i) => (at ? sheet.source(cellKey(at.row, at.col), inSource) : blanked(sheet.source(keyAt(linePositions[i]), inSource))));
    // The cells under a merge are not part of a series
    const items = contents.flatMap((at, i) => (at ? [i] : []));
    const series = items.length > 0 && seriesFor(
      items.map((i) => line[i]).map((cell) => ({
        raw: cell?.rawValue ?? '',
        number: sheet.literalNumber(cell),
        isDate: numberFormatKind(cell?.format?.numberFormat) === 'date',
      })),
      // The reader's day and month names continue first (tr Pazartesi → Salı)
      sheet.locale ?? undefined
    );
    span.forEach((p, i) => {
      const offset = i - lineStart;
      if (offset >= 0 && offset < lineLength) return;
      const at = ((offset % lineLength) + lineLength) % lineLength;
      const from = line[at];
      // Shift references by how far the cell actually moves
      const shift = p - linePositions[at];
      const value = !contents[at]
        ? ''
        : series
        ? series(Math.floor(offset / lineLength) * items.length + items.indexOf(at))
        : shiftFormula(from?.rawValue ?? '', vertical ? shift : 0, vertical ? 0 : shift);
      updates.push({ id: keyAt(p), value, format: from?.format ?? null });
    });
  }
  return updates;
}

/** What AutoSum does: a formula to start editing with, sums to write, or why there is no room for them. */
export type AutoSum = { edit: string } | { updates: CellUpdate[] } | { problem: 'noRoomBelow' | 'noRoomRight' };

/**
 * Alt+=. On a single cell: a SUM of the numbers directly above it (or, if
 * there are none, to its left) to edit. On a range: a SUM under each column,
 * in the range's last row if that row is empty, otherwise in the row below.
 * A single-row range gets its sum to the right instead.
 */
export function planAutoSum(
  sheet: FillSheet,
  { start, end }: SelectionRange,
  isNumber: (row: number, col: number) => boolean
): AutoSum {
  const { rows } = sheet;
  const cells = (top: number, left: number, bottom: number, right: number) =>
    `${coordToRef({ row: top, col: left })}:${coordToRef({ row: bottom, col: right })}`;

  if (start.row === end.row && start.col === end.col) {
    const { row, col } = start;
    let top = row;
    for (let r = rows.next(row, -1); r >= 0 && isNumber(r, col); r = rows.next(r, -1)) top = r;
    let left = col;
    while (top === row && left > 0 && isNumber(row, left - 1)) left--;
    const ref = top < row ? cells(top, col, row - 1, col) : left < col ? cells(row, left, row, col - 1) : '';
    return { edit: `=SUM(${ref})` };
  }

  if (start.row === end.row) {
    const lastEmpty = !sheet.isFilled(start.row, end.col);
    const target = lastEmpty ? end.col : end.col + 1;
    if (target >= sheet.cols) return { problem: 'noRoomRight' };
    return { updates: [{ id: cellKey(start.row, target), value: `=SUM(${cells(start.row, start.col, start.row, target - 1)})` }] };
  }

  const visible = rows.visibleBetween(start.row, end.row);
  const last = visible[visible.length - 1];
  const columns = steps(start.col, end.col);
  const lastEmpty = visible.length > 1 && !columns.some((c) => sheet.isFilled(last, c));
  const target = lastEmpty ? last : rows.toward(end.row + 1, 1);
  if (!lastEmpty && (end.row + 1 >= rows.count || target <= end.row)) return { problem: 'noRoomBelow' };
  const sumEnd = lastEmpty ? visible[visible.length - 2] : end.row;
  return {
    updates: columns.map((c) => ({ id: cellKey(target, c), value: `=SUM(${cells(start.row, c, sumEnd, c)})` })),
  };
}
