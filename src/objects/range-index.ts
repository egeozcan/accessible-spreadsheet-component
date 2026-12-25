/**
 * Finding the ranges at a cell or in a window without going through all of
 * them: a packed tree of bounding boxes, made once from a list. A range over
 * a million rows is one entry, like any other.
 */
import type { SelectionRange } from '../types.js';

/** Entries of a node */
const FANOUT = 16;

export class RangeIndex {
  /** Boxes as four numbers each (top, left, bottom, right): the ranges, then each level above them, the root last */
  private readonly _boxes: Float64Array;
  /** Where each level starts, and the end */
  private readonly _levels: number[];
  /** Position in the list of the range at each place of the first level */
  private readonly _items: Uint32Array;
  /** The place of each range in the first level */
  private readonly _places: Uint32Array;
  /** Ranges in effect below each node, when they are added one by one */
  private readonly _on: Uint32Array | null;

  /** @param empty - Start with none of them, for `add()` */
  constructor(ranges: readonly SelectionRange[], empty = false) {
    const n = ranges.length;
    // Tiles: cut into slices by row, each slice by column, so that neighbours share a node
    const order = Array.from({ length: n }, (_, i) => i);
    const row = (i: number) => ranges[i].start.row + ranges[i].end.row;
    const col = (i: number) => ranges[i].start.col + ranges[i].end.col;
    order.sort((a, b) => row(a) - row(b) || col(a) - col(b));
    const slice = FANOUT * Math.max(1, Math.ceil(Math.sqrt(n / FANOUT)));
    const sorted: number[] = [];
    for (let i = 0; i < n; i += slice) sorted.push(...order.slice(i, i + slice).sort((a, b) => col(a) - col(b) || row(a) - row(b)));
    this._items = Uint32Array.from(sorted);
    this._places = new Uint32Array(n);
    sorted.forEach((item, place) => (this._places[item] = place));

    const levels = [0];
    let nodes = n;
    for (let size = n; size > 1; ) {
      size = Math.ceil(size / FANOUT);
      levels.push(nodes);
      nodes += size;
    }
    levels.push(nodes);
    this._levels = levels;
    this._boxes = new Float64Array(nodes * 4);
    sorted.forEach((item, place) => {
      const { start, end } = ranges[item];
      this._boxes.set([start.row, start.col, end.row, end.col], place * 4);
    });
    for (let level = 1; level < levels.length - 1; level++) {
      for (let node = levels[level]; node < levels[level + 1]; node++) {
        const first = levels[level - 1] + (node - levels[level]) * FANOUT;
        const box = [Infinity, Infinity, -1, -1];
        for (let child = first; child < Math.min(first + FANOUT, levels[level]); child++) {
          const at = child * 4;
          box[0] = Math.min(box[0], this._boxes[at]);
          box[1] = Math.min(box[1], this._boxes[at + 1]);
          box[2] = Math.max(box[2], this._boxes[at + 2]);
          box[3] = Math.max(box[3], this._boxes[at + 3]);
        }
        this._boxes.set(box, node * 4);
      }
    }
    this._on = empty ? new Uint32Array(nodes) : null;
  }

  /** Put a range of the list in the index, when it was made empty. */
  add(item: number): void {
    if (!this._on) return;
    let place = this._places[item];
    for (let level = 0; level < this._levels.length - 1; level++) {
      this._on[this._levels[level] + place]++;
      place = Math.floor(place / FANOUT);
    }
  }

  /** The positions in the list of the ranges that overlap one, in no order; `visit` returns false to stop. */
  forEachIn(range: SelectionRange, visit: (item: number) => boolean | void): void {
    if (this._items.length === 0) return;
    const { start, end } = range;
    const search = (level: number, node: number): boolean => {
      const at = node * 4;
      const box = this._boxes;
      if (this._on && this._on[node] === 0) return true;
      if (box[at] > end.row || box[at + 2] < start.row || box[at + 1] > end.col || box[at + 3] < start.col) return true;
      if (level === 0) return visit(this._items[node]) !== false;
      const first = this._levels[level - 1] + (node - this._levels[level]) * FANOUT;
      const last = Math.min(first + FANOUT, this._levels[level]);
      for (let child = first; child < last; child++) if (!search(level - 1, child)) return false;
      return true;
    };
    const root = this._levels.length - 2;
    search(root, this._levels[root]);
  }

  /** The position of the first range found that overlaps one, or -1. */
  anyIn(range: SelectionRange): number {
    let found = -1;
    this.forEachIn(range, (item) => {
      found = item;
      return false;
    });
    return found;
  }

  at(row: number, col: number): number {
    const cell = { row, col };
    return this.anyIn({ start: cell, end: cell });
  }
}
