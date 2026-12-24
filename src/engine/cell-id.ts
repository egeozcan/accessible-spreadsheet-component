/** A cell of any sheet as one number: what the engine's dependency graph and caches are keyed by. */
import { MAX_COLS, MAX_ROWS } from './parser.js';

export function cellId(sheet: { id: number }, row: number, col: number): number {
  return (sheet.id * MAX_ROWS + row) * MAX_COLS + col;
}

export function idCol(id: number): number {
  return id % MAX_COLS;
}

export function idRow(id: number): number {
  return Math.floor(id / MAX_COLS) % MAX_ROWS;
}

export function idSheet(id: number): number {
  return Math.floor(Math.floor(id / MAX_COLS) / MAX_ROWS);
}
