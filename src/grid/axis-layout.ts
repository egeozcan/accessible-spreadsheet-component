/**
 * Where the rows or the columns of a sheet are, in px from the first one.
 * Only the lines that differ from the default size are kept, so a million
 * plain rows cost nothing and every question is answered in O(log exceptions).
 * Without a DOM; `grid/window.ts` works out from it what is in view.
 */

/** Lines that take no space: a set of them, or sorted or unsorted `[from, to]` pairs (inclusive). */
export type HiddenLines = ReadonlySet<number> | ReadonlyArray<readonly [from: number, to: number]>;

export interface AxisLines {
  /** Number of rows or columns, at least 1 */
  count: number;
  /** Size in px of a line that has none of its own */
  size: number;
  /** Sizes of the lines that have one */
  sizes?: ReadonlyMap<number, number>;
  /** Shown instead of the size a line has, while it is being changed */
  preview?: { lines: readonly number[]; size: number } | null;
  /** What hides lines (a filter, the user): their union is hidden */
  hidden?: ReadonlyArray<HiddenLines | null | undefined>;
}

/** Neighbouring lines laid out the same: `size` is null for the default size, 0 for hidden ones. */
export interface LineRun {
  from: number;
  count: number;
  size: number | null;
  hidden: boolean;
}

/** Sorted, disjoint pairs inside the axis, from anything that hides lines. */
function hiddenRanges(hidden: NonNullable<AxisLines['hidden']>, count: number): Array<[number, number]> {
  const all: Array<[number, number]> = [];
  for (const lines of hidden) {
    if (!lines) continue;
    if (Array.isArray(lines)) {
      for (const [from, to] of lines as ReadonlyArray<readonly [number, number]>) all.push([from, to]);
      continue;
    }
    // A filter lists its rows in ascending order: neighbours become one pair as they come
    let last: [number, number] | null = null;
    for (const i of lines as ReadonlySet<number>) {
      if (last && i === last[1] + 1) last[1] = i;
      else all.push((last = [i, i]));
    }
  }
  all.sort((a, b) => a[0] - b[0]);
  const out: Array<[number, number]> = [];
  for (const [f, t] of all) {
    const from = Math.max(0, f);
    const to = Math.min(count - 1, t);
    if (from > to) continue;
    const last = out[out.length - 1];
    if (last && from <= last[1] + 1) last[1] = Math.max(last[1], to);
    else out.push([from, to]);
  }
  // Something has to be shown: of an axis hidden as a whole, the first line
  if (out.length > 0 && out[0][0] === 0 && out[0][1] === count - 1) {
    if (count === 1) return [];
    out[0][0] = 1;
  }
  return out;
}

/** Index of the last element of a sorted array that is <= `value`, or -1. */
function lastAtMost(sorted: ArrayLike<number>, value: number): number {
  let lo = 0;
  let hi = sorted.length;
  while (lo < hi) {
    const mid = (lo + hi) >> 1;
    if (sorted[mid] <= value) lo = mid + 1;
    else hi = mid;
  }
  return lo - 1;
}

export class AxisLayout {
  readonly count: number;
  /** The default size */
  readonly defaultSize: number;
  /** Number of lines that are not hidden, at least 1 */
  readonly visibleCount: number;
  /** Size of all lines together */
  readonly total: number;

  // The exceptions in order, each a run of lines of one size (0: hidden) that
  // does not overlap the next. `_defaults` and `_px` say what is before one:
  // lines of the default size, and the px of the lines with a size of their own.
  private readonly _from: number[] = [];
  private readonly _to: number[] = [];
  private readonly _size: number[] = [];
  private readonly _hidden: boolean[] = [];
  private readonly _defaults: number[] = [];
  private readonly _px: number[] = [];
  /** Visible lines before an exception */
  private readonly _visible: number[] = [];
  /** Where an exception starts, in px */
  private readonly _start: number[] = [];

  constructor({ count, size, sizes, preview, hidden = [] }: AxisLines) {
    this.count = Math.max(1, count);
    this.defaultSize = size;
    const hiddenPairs = hiddenRanges(hidden, this.count);

    let own = sizes;
    if (preview) {
      const merged = new Map(sizes);
      for (const line of preview.lines) merged.set(line, preview.size);
      own = merged;
    }
    const sized = own ? [...own].filter(([i]) => i >= 0 && i < this.count).sort((a, b) => a[0] - b[0]) : [];

    let next = 0;
    let defaults = 0;
    let px = 0;
    let visible = 0;
    const add = (from: number, to: number, lineSize: number, isHidden: boolean) => {
      defaults += from - next;
      visible += from - next;
      this._from.push(from);
      this._to.push(to);
      this._size.push(lineSize);
      this._hidden.push(isHidden);
      this._defaults.push(defaults);
      this._px.push(px);
      this._visible.push(visible);
      this._start.push(defaults * size + px);
      if (!isHidden) {
        px += (to - from + 1) * lineSize;
        visible += to - from + 1;
      }
      next = to + 1;
    };
    let h = 0;
    for (const [line, lineSize] of sized) {
      while (h < hiddenPairs.length && hiddenPairs[h][1] < line) add(hiddenPairs[h][0], hiddenPairs[h++][1], 0, true);
      // A size of a hidden line is kept for when it is shown again
      if (h < hiddenPairs.length && hiddenPairs[h][0] <= line) continue;
      const k = this._from.length - 1;
      // Neighbours of one size (whole columns resized together) are one exception
      if (k >= 0 && !this._hidden[k] && this._size[k] === lineSize && this._to[k] === line - 1) {
        this._to[k] = line;
        px += lineSize;
        visible++;
        next = line + 1;
      } else {
        add(line, line, lineSize, false);
      }
    }
    for (; h < hiddenPairs.length; h++) add(hiddenPairs[h][0], hiddenPairs[h][1], 0, true);

    this.visibleCount = visible + this.count - next;
    this.total = (defaults + this.count - next) * size + px;
  }

  /** The exception a line is in, or the last one before it (-1 when there is none). */
  private _exceptionAt(i: number): number {
    return lastAtMost(this._from, i);
  }

  isHidden(i: number): boolean {
    const k = this._exceptionAt(i);
    return k >= 0 && i <= this._to[k] && this._hidden[k];
  }

  /** What a line takes: 0 when it is hidden. */
  size(i: number): number {
    const k = this._exceptionAt(i);
    return k >= 0 && i <= this._to[k] ? this._size[k] : this.defaultSize;
  }

  /**
   * What is before a line: a number of lines of the default size, and the px
   * of the others. For CSS, where the default size is a variable.
   */
  before(i: number): { defaults: number; px: number } {
    const line = Math.max(0, Math.min(i, this.count));
    const k = this._exceptionAt(line);
    if (k < 0) return { defaults: line, px: 0 };
    const inside = Math.min(line, this._to[k] + 1) - this._from[k];
    return {
      defaults: this._defaults[k] + Math.max(0, line - this._to[k] - 1),
      px: this._px[k] + inside * this._size[k],
    };
  }

  /** Where a line starts; `count` gives the end of the last one. A hidden line starts where the next one does. */
  start(i: number): number {
    const { defaults, px } = this.before(i);
    return defaults * this.defaultSize + px;
  }

  /** The visible line at a position, the first or last one for a position outside. */
  at(px: number): number {
    const first = this.isHidden(0) ? this.next(0, 1) : 0;
    if (!(px > 0)) return first;
    const k = lastAtMost(this._start, px);
    const from = k < 0 ? 0 : this._from[k];
    const start = k < 0 ? 0 : this._start[k];
    let i: number;
    if (k >= 0 && !this._hidden[k] && px < start + (this._to[k] - from + 1) * this._size[k]) {
      i = from + Math.floor((px - start) / this._size[k]);
    } else {
      const after = k < 0 ? 0 : this._to[k] + 1;
      i = after + Math.floor((px - this.start(after)) / this.defaultSize);
    }
    // Rounding can end one line early or late
    i = Math.max(first, Math.min(i, this.count - 1));
    if (this.start(i) > px) i = this.next(i, -1);
    else if (i + 1 < this.count && this.start(i + 1) <= px) i++;
    return this.isHidden(i) ? this.nearest(i) : i;
  }

  /** Number of visible lines before a line: its position among those shown. */
  visibleIndex(i: number): number {
    const line = Math.max(0, Math.min(i, this.count));
    const k = this._exceptionAt(line);
    if (k < 0) return line;
    const inside = this._hidden[k] ? 0 : Math.min(line, this._to[k] + 1) - this._from[k];
    return this._visible[k] + inside + Math.max(0, line - this._to[k] - 1);
  }

  /** The visible line at a position among those shown (clamped). */
  visibleAt(index: number): number {
    const n = Math.max(0, Math.min(index, this.visibleCount - 1));
    const k = lastAtMost(this._visible, n);
    if (k < 0) return n;
    const inside = this._hidden[k] ? 0 : this._to[k] - this._from[k] + 1;
    const rest = n - this._visible[k];
    return rest < inside ? this._from[k] + rest : this._to[k] + 1 + rest - inside;
  }

  /** Number of visible lines that start before a position. */
  countBefore(px: number): number {
    if (!(px > 0)) return 0;
    const i = this.at(px);
    return this.visibleIndex(i) + (this.start(i) < px ? 1 : 0);
  }

  /** The next visible line after `i` in a direction, or -1 when there is none. */
  next(i: number, dir: 1 | -1): number {
    let line = i + dir;
    for (;;) {
      if (line < 0 || line >= this.count) return -1;
      const k = this._exceptionAt(line);
      if (k < 0 || line > this._to[k] || !this._hidden[k]) return line;
      line = dir === 1 ? this._to[k] + 1 : this._from[k] - 1;
    }
  }

  /** `i` when it is visible, else the next visible line in a direction, else the nearest the other way. */
  toward(i: number, dir: 1 | -1): number {
    if (!this.isHidden(i)) return i;
    const line = this.next(i, dir);
    return line >= 0 ? line : this.next(i, dir === 1 ? -1 : 1);
  }

  /** `i` when it is visible, else the nearest visible line after it, else before it. */
  nearest(i: number): number {
    return this.toward(i, 1);
  }

  /** The same among the lines from `from` to `to`; -1 when none of them is visible. */
  nearestIn(i: number, from: number, to: number): number {
    const line = this.nearest(i);
    if (line >= from && line <= to) return line;
    const before = this.next(i, -1);
    return before >= from && before <= to ? before : -1;
  }

  /** The visible lines from `from` to `to` (inclusive), ascending. */
  visibleBetween(from: number, to: number): number[] {
    const lines: number[] = [];
    const last = Math.min(to, this.count - 1);
    let line = Math.max(0, from);
    if (line <= last && this.isHidden(line)) line = this.next(line, 1);
    while (line >= 0 && line <= last) {
      const k = this._exceptionAt(line);
      // To the end of the exception, or of the plain lines after it
      const inside = k >= 0 && line <= this._to[k];
      const end = Math.min(last, inside ? this._to[k] : (this._from[k + 1] ?? this.count) - 1);
      while (line <= end) lines.push(line++);
      if (line <= last && this.isHidden(line)) line = this.next(line, 1);
    }
    return lines;
  }

  /** The whole axis as runs of lines laid out the same, for `grid-template-columns`. */
  runs(): LineRun[] {
    const out: LineRun[] = [];
    let next = 0;
    this._from.forEach((from, k) => {
      if (from > next) out.push({ from: next, count: from - next, size: null, hidden: false });
      out.push({ from, count: this._to[k] - from + 1, size: this._size[k], hidden: this._hidden[k] });
      next = this._to[k] + 1;
    });
    if (next < this.count) out.push({ from: next, count: this.count - next, size: null, hidden: false });
    return out;
  }
}

/** Keeps a layout until what it is made of changes. Sizes may be changed in place: then their revision has to change. */
export class AxisMemo {
  private _made: { lines: AxisLines; revision: number; layout: AxisLayout } | null = null;

  get(lines: AxisLines, revision = 0): AxisLayout {
    const made = this._made;
    const before = made?.lines;
    const hidden = lines.hidden ?? [];
    if (
      made &&
      before &&
      made.revision === revision &&
      before.count === lines.count &&
      before.size === lines.size &&
      before.sizes === lines.sizes &&
      before.preview === lines.preview &&
      (before.hidden ?? []).length === hidden.length &&
      hidden.every((h, i) => h === before.hidden![i])
    ) {
      return made.layout;
    }
    const layout = new AxisLayout(lines);
    this._made = { lines, revision, layout };
    return layout;
  }
}
