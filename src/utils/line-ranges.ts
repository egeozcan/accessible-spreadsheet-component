/**
 * Lists of rows or of columns as `[from, to]` pairs: sorted, disjoint and
 * not touching, so the same lines are always the same list and hiding a
 * million rows is one pair. Every function returns a new list.
 */

/** Neighbouring rows or columns, both ends included. */
export type LineRange = readonly [from: number, to: number];

/** Any pairs as a list: sorted, those that overlap or touch joined. */
export function normalizeLines(ranges: Iterable<LineRange>): LineRange[] {
  const sorted = [...ranges].filter(([from, to]) => from <= to).sort((a, b) => a[0] - b[0]);
  const out: Array<[number, number]> = [];
  for (const [from, to] of sorted) {
    const last = out[out.length - 1];
    if (last && from <= last[1] + 1) last[1] = Math.max(last[1], to);
    else out.push([from, to]);
  }
  return out;
}

export function addLines(lines: readonly LineRange[], ranges: Iterable<LineRange>): LineRange[] {
  return normalizeLines([...lines, ...ranges]);
}

export function removeLines(lines: readonly LineRange[], ranges: Iterable<LineRange>): LineRange[] {
  const cuts = normalizeLines(ranges);
  const out: LineRange[] = [];
  let i = 0;
  for (const [from, to] of lines) {
    let at = from;
    while (i < cuts.length && cuts[i][1] < at) i++;
    for (let k = i; k < cuts.length && cuts[k][0] <= to; k++) {
      if (cuts[k][0] > at) out.push([at, cuts[k][0] - 1]);
      at = Math.max(at, cuts[k][1] + 1);
    }
    if (at <= to) out.push([at, to]);
  }
  return out;
}

/** The lines of a sheet of `count`: those past its end are left out. */
export function fitLines(lines: readonly LineRange[], count: number): LineRange[] {
  return lines.flatMap(([from, to]): LineRange[] => (from >= count ? [] : [[from, Math.min(to, count - 1)]]));
}

/** The numbers pairs stand for, for those who have to go through them. */
export function lineSet(lines: readonly LineRange[]): Set<number> {
  const out = new Set<number>();
  for (const [from, to] of lines) for (let i = from; i <= to; i++) out.add(i);
  return out;
}

/** Neighbouring numbers of a sorted list or set as pairs. */
export function linesOf(numbers: Iterable<number>): LineRange[] {
  const out: LineRange[] = [];
  let from = -1;
  let to = -2;
  for (const i of numbers) {
    if (i === to + 1) {
      to = i;
      continue;
    }
    if (from >= 0) out.push([from, to]);
    from = to = i;
  }
  if (from >= 0) out.push([from, to]);
  return normalizeLines(out);
}

/** Index of the last pair that starts at or before a line, or -1. */
function pairAt(lines: readonly LineRange[], line: number): number {
  let lo = 0;
  let hi = lines.length;
  while (lo < hi) {
    const mid = (lo + hi) >> 1;
    if (lines[mid][0] <= line) lo = mid + 1;
    else hi = mid;
  }
  return lo - 1;
}

export function hasLine(lines: readonly LineRange[], line: number): boolean {
  const k = pairAt(lines, line);
  return k >= 0 && line <= lines[k][1];
}

export function sameLines(a: readonly LineRange[], b: readonly LineRange[]): boolean {
  return a.length === b.length && a.every(([from, to], i) => from === b[i][0] && to === b[i][1]);
}

/**
 * The list with one change to it taken back, whatever else was hidden or
 * shown since: the lines the change added go, those it removed return.
 */
export function withoutLineChange(
  now: readonly LineRange[],
  change: { before: readonly LineRange[]; after: readonly LineRange[] }
): LineRange[] {
  const added = removeLines(change.after, change.before);
  const removed = removeLines(change.before, change.after);
  return addLines(removeLines(now, added), removed);
}

/**
 * Which rows or columns are shown, as what steps over hidden ones asks it
 * (the grid's `AxisLayout` answers the same).
 */
export interface LineAxis {
  readonly count: number;
  isHidden(line: number): boolean;
  /** The next visible line after `line` in a direction, or -1 */
  next(line: number, direction: 1 | -1): number;
  /** Number of visible lines before a line */
  visibleIndex(line: number): number;
}

/** The lines hidden on an axis as they count: of an axis hidden as a whole, the first line is shown. */
export function effectiveLines(lines: readonly LineRange[], count: number): LineRange[] {
  const fitted = fitLines(lines, count);
  if (fitted.length === 1 && fitted[0][0] === 0 && fitted[0][1] === count - 1) return count === 1 ? [] : [[1, count - 1]];
  return fitted;
}

export function lineAxis(count: number, hidden: readonly LineRange[]): LineAxis {
  const lines = effectiveLines(hidden, count);
  /** Hidden lines before each pair */
  const before: number[] = [];
  let total = 0;
  for (const [from, to] of lines) {
    before.push(total);
    total += to - from + 1;
  }
  return {
    count,
    isHidden: (line) => hasLine(lines, line),
    next(line, direction) {
      let at = line + direction;
      const k = pairAt(lines, at);
      // Pairs never touch, so the line past one is visible
      if (k >= 0 && at <= lines[k][1]) at = direction === 1 ? lines[k][1] + 1 : lines[k][0] - 1;
      return at >= 0 && at < count ? at : -1;
    },
    visibleIndex(line) {
      const k = pairAt(lines, line);
      return k < 0 ? line : line - before[k] - Math.min(line - lines[k][0], lines[k][1] - lines[k][0] + 1);
    },
  };
}
