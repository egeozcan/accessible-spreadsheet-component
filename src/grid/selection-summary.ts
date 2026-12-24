/** Sum, Average and Count of the selection, as the status bar shows and Alt+Shift+S says them. */
import { type CellData, type GridData, type NumberFormatOptions, type SelectionRange, cellKey, parseKey } from '../types.js';
import { hasContent } from '../utils/cells.js';
import type { AxisLayout } from './axis-layout.js';

export interface SelectionSummary {
  count: number;
  /** Formatted sum of the number cells; undefined when there are none */
  sum?: string;
  average?: string;
}

export interface SummarySheet {
  data: GridData;
  rows: AxisLayout;
  /** The number behind a number cell, and its number format */
  number(key: string, cell: CellData): number;
  format(key: string, cell: CellData): NumberFormatOptions | undefined;
  /** A number as the reader sees it; without a format, plain */
  show(value: number, format: NumberFormatOptions | undefined): string;
}

/** Whether a cell comes before another in reading order (row, then column). */
function isBefore(a: string, b: string): boolean {
  const pa = parseKey(a);
  const pb = parseKey(b);
  return (pa.row - pb.row || pa.col - pb.col) < 0;
}

/**
 * Count is the number of non-empty cells; Sum and Average cover the number
 * cells (formula results included) and use the first one's number format.
 * Rows hidden by the filter are left out. Null for a single cell, or when
 * fewer than two cells are filled.
 */
export function summarizeSelection(sheet: SummarySheet, { start, end }: SelectionRange): SelectionSummary | null {
  const area = (end.row - start.row + 1) * (end.col - start.col + 1);
  if (area <= 1) return null;
  let count = 0;
  let numbers = 0;
  let sum = 0;
  let first: { key: string; cell: CellData } | null = null;
  const visit = (key: string, cell: CellData) => {
    if (!hasContent(cell)) return;
    count++;
    if (cell.type !== 'number') return;
    const n = sheet.number(key, cell);
    if (!Number.isFinite(n)) return;
    numbers++;
    sum += n;
    if (!first || isBefore(key, first.key)) first = { key, cell };
  };
  if (area > sheet.data.size) {
    for (const [key, cell] of sheet.data) {
      const { row, col } = parseKey(key);
      if (row < start.row || row > end.row || col < start.col || col > end.col || sheet.rows.isHidden(row)) continue;
      visit(key, cell);
    }
  } else {
    for (const r of sheet.rows.visibleBetween(start.row, end.row)) {
      for (let c = start.col; c <= end.col; c++) {
        const key = cellKey(r, c);
        const cell = sheet.data.get(key);
        if (cell) visit(key, cell);
      }
    }
  }
  if (count < 2) return null;
  const from = first as { key: string; cell: CellData } | null;
  if (!from) return { count };
  const format = sheet.format(from.key, from.cell);
  return { count, sum: sheet.show(sum, format), average: sheet.show(sum / numbers, format) };
}
