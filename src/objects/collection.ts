/**
 * Lists of sheet objects of any kind: always in order of their ids, so two
 * grids that made the same changes in another order store the same thing.
 * Every function returns a new list, or the same one when nothing changes.
 */
import { type SelectionRange, parseKey } from '../types.js';
import { hasOwn, jsonEqual } from '../utils/json.js';
import { type StructureChange, shiftIndex } from '../utils/references.js';
import type { NormalizeContext, ObjectKind } from './kind.js';

type Identified = { id: string };

function byId(a: Identified, b: Identified): number {
  return a.id < b.id ? -1 : a.id > b.id ? 1 : 0;
}

export function findObject<T extends Identified>(list: readonly T[], id: string): T | undefined {
  return list.find((o) => o.id === id);
}

/** The list with `object` in place of the one with its id, or added. */
export function withObject<T extends Identified>(list: readonly T[], object: T): readonly T[] {
  const at = list.findIndex((o) => o.id === object.id);
  if (at < 0) return [...list, object].sort(byId);
  if (jsonEqual(list[at], object)) return list;
  return list.map((o, i) => (i === at ? object : o));
}

/**
 * The list after many changes at once, sorted once: `objects` in place of
 * those with their ids, or added, and `removed` (ids) left out.
 */
export function withObjects<T extends Identified>(list: readonly T[], objects: readonly T[], removed: Iterable<string> = []): readonly T[] {
  const byKey = new Map(list.map((o) => [o.id, o]));
  let changed = false;
  let added = false;
  for (const id of removed) if (byKey.delete(id)) changed = true;
  for (const object of objects) {
    const before = byKey.get(object.id);
    if (before && jsonEqual(before, object)) continue;
    changed = true;
    if (!before) added = true;
    byKey.set(object.id, object);
  }
  if (!changed) return list;
  const out = [...byKey.values()];
  return added ? out.sort(byId) : out;
}

export function withoutObject<T extends Identified>(list: readonly T[], id: string): readonly T[] {
  return list.some((o) => o.id === id) ? list.filter((o) => o.id !== id) : list;
}

/** The list after `map` of each object; null drops one. */
export function mapObjects<T extends Identified>(list: readonly T[], map: (object: T) => T | null): readonly T[] {
  let changed = false;
  const out: T[] = [];
  for (const object of list) {
    const next = map(object);
    if (next !== object) changed = true;
    if (next) out.push(next);
  }
  return changed ? out : list;
}

/** Objects from outside: a list of at most `max`, each checked by its kind, ids unique. */
export function normalizeObjects<T extends Identified>(
  kind: ObjectKind<T>,
  value: unknown,
  ctx: NormalizeContext,
  max: number
): readonly T[] {
  if (value === undefined) return [];
  if (!Array.isArray(value)) return ctx.problem(ctx.path, 'must be a list'), [];
  if (value.length > max) return ctx.problem(ctx.path, `must be at most ${max} entries`), [];
  const ids = new Set<string>();
  const out: T[] = [];
  value.forEach((entry, i) => {
    const path = `${ctx.path}[${i}]`;
    const object = kind.normalize(entry, { ...ctx, path });
    if (!object) return;
    if (ids.has(object.id)) return ctx.problem(`${path}.id`, `"${object.id}" is used twice`);
    ids.add(object.id);
    out.push(object);
  });
  return out.sort(byId);
}

/** An own property of an input object. */
export function field(input: object, key: string): unknown {
  return hasOwn(input, key) ? (input as Record<string, unknown>)[key] : undefined;
}

/** Whether an input is an object with fields (not a list, not null). */
export function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === 'object' && value !== null && !Array.isArray(value);
}

/**
 * A range after rows or columns are inserted or deleted: it moves with its
 * cells and grows with what is inserted inside it. Null when all of it is deleted.
 */
export function moveRange(range: SelectionRange, change: StructureChange): SelectionRange | null {
  const { axis, kind, index, count } = change;
  const lo = axis === 'row' ? range.start.row : range.start.col;
  const hi = axis === 'row' ? range.end.row : range.end.col;
  let start = shiftIndex(lo, change);
  let end = shiftIndex(hi, change);
  if (kind === 'delete') {
    if (start === null) start = index;
    if (end === null) end = index - 1;
    if (end < start || (lo >= index && hi < index + count)) return null;
  }
  if (start === lo && end === hi) return range;
  return axis === 'row'
    ? { start: { row: start!, col: range.start.col }, end: { row: end!, col: range.end.col } }
    : { start: { row: range.start.row, col: start! }, end: { row: range.end.row, col: end! } };
}

export function sameRange(a: SelectionRange, b: SelectionRange): boolean {
  return a.start.row === b.start.row && a.start.col === b.start.col && a.end.row === b.end.row && a.end.col === b.end.col;
}

export function rangesOverlap(a: SelectionRange, b: SelectionRange): boolean {
  return a.start.row <= b.end.row && b.start.row <= a.end.row && a.start.col <= b.end.col && b.start.col <= a.end.col;
}

/** The cells of a map or list of entries that are in a range, row by row. */
export function entriesIn<T>(entries: Iterable<readonly [key: string, cell: T]>, range: SelectionRange): Array<{ key: string; cell: T }> {
  const found: Array<{ row: number; col: number; key: string; cell: T }> = [];
  for (const [key, cell] of entries) {
    const { row, col } = parseKey(key);
    if (inRange(range, row, col)) found.push({ row, col, key, cell });
  }
  return found.sort((a, b) => a.row - b.row || a.col - b.col).map(({ key, cell }) => ({ key, cell }));
}

/** What is left of a range when another is taken out of it: up to four ranges. */
export function rangeWithout(range: SelectionRange, cut: SelectionRange): SelectionRange[] {
  if (!rangesOverlap(range, cut)) return [range];
  const { start, end } = range;
  const top = Math.max(start.row, cut.start.row);
  const bottom = Math.min(end.row, cut.end.row);
  const parts: SelectionRange[] = [];
  if (start.row < cut.start.row) parts.push({ start, end: { row: cut.start.row - 1, col: end.col } });
  if (start.col < cut.start.col) parts.push({ start: { row: top, col: start.col }, end: { row: bottom, col: cut.start.col - 1 } });
  if (end.col > cut.end.col) parts.push({ start: { row: top, col: cut.end.col + 1 }, end: { row: bottom, col: end.col } });
  if (end.row > cut.end.row) parts.push({ start: { row: cut.end.row + 1, col: start.col }, end });
  return parts;
}

/** The part of a range on a sheet of a size: the same when all of it is, null when none is. */
export function fitRange(range: SelectionRange, rows: number, cols: number): SelectionRange | null {
  const { start, end } = range;
  if (end.row < rows && end.col < cols) return range;
  if (start.row >= rows || start.col >= cols) return null;
  return { start, end: { row: Math.min(end.row, rows - 1), col: Math.min(end.col, cols - 1) } };
}

export function inRange(range: SelectionRange, row: number, col: number): boolean {
  return row >= range.start.row && row <= range.end.row && col >= range.start.col && col <= range.end.col;
}
