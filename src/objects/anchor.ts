/** Where an object lies over the cells: read, moved with its cell, kept on the sheet. Shared by charts and slicers. */
import type { ChartAnchor } from '../types.js';
import { type StructureChange, shiftIndex } from '../utils/references.js';
import { isRecord } from './collection.js';
import { fieldReader } from './fields.js';
import type { NormalizeContext } from './kind.js';

/** Largest size of an object, in px. */
export const MAX_OBJECT_SIZE = 4000;

/** @param min - Smallest width and height, in px */
export function readAnchor(value: unknown, path: string, ctx: NormalizeContext, min: number): ChartAnchor | undefined {
  if (!isRecord(value)) return ctx.problem(path, 'must be an object'), undefined;
  const read = fieldReader(value, ctx, path);
  const row = read.number('row', 0, ctx.rows - 1);
  const col = read.number('col', 0, ctx.cols - 1);
  const dx = read.number('dx', 0, 100_000, true) ?? 0;
  const dy = read.number('dy', 0, 100_000, true) ?? 0;
  const width = read.number('width', min, MAX_OBJECT_SIZE);
  const height = read.number('height', min, MAX_OBJECT_SIZE);
  if (row === undefined || col === undefined || width === undefined || height === undefined) return undefined;
  if (!Number.isInteger(row) || !Number.isInteger(col)) return ctx.problem(path, 'must be at a cell of the sheet'), undefined;
  return { row, col, dx, dy, width, height };
}

/** It moves with its cell; when that is deleted, to the first cell left. The same anchor when it stays. */
export function moveAnchor(anchor: ChartAnchor, change: StructureChange): ChartAnchor {
  const isRow = change.axis === 'row';
  const from = isRow ? anchor.row : anchor.col;
  const moved = shiftIndex(from, change);
  if (moved === from) return anchor;
  const next = { ...anchor, [isRow ? 'row' : 'col']: moved ?? Math.max(0, change.index - 1) };
  if (moved === null) next[isRow ? 'dy' : 'dx'] = 0;
  return next;
}

/** An object is not on cells: when its corner is outside, it moves to the last row or column. */
export function fitAnchor(anchor: ChartAnchor, rows: number, cols: number): ChartAnchor {
  if (anchor.row < rows && anchor.col < cols) return anchor;
  return { ...anchor, row: Math.min(anchor.row, rows - 1), col: Math.min(anchor.col, cols - 1), dx: 0, dy: 0 };
}
