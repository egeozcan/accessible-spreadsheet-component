/** What a user's sort is over, worked out from the data around the selection, and what is said of it. */
import type { GridStrings } from '../i18n/strings.js';
import type { MessageParams } from '../i18n/messages.js';
import { type CellCoord, type GridData, type SelectionRange, type SortDetail, cellKey, colToLetter, coordToRef, parseKey } from '../types.js';
import { hasContent } from '../utils/cells.js';
import { type SortValue, compareSortValues } from '../utils/sort.js';

/**
 * A selection trimmed to its last filled row and column, so sorting whole
 * columns doesn't move blank rows around. Keeps the active cell's column
 * (the sort key) inside. Null when the selection has no data.
 */
export function clipToData(range: SelectionRange, active: CellCoord, cells: GridData): SelectionRange | null {
  let lastRow = -1;
  let lastCol = -1;
  for (const [key, cell] of cells) {
    if (!hasContent(cell)) continue;
    const { row, col } = parseKey(key);
    if (row < range.start.row || row > range.end.row || col < range.start.col || col > range.end.col) continue;
    if (row > lastRow) lastRow = row;
    if (col > lastCol) lastCol = col;
  }
  if (lastRow < 0) return null;
  return {
    start: { ...range.start },
    end: { row: lastRow, col: Math.max(lastCol, active.col) },
  };
}

/**
 * Whether the range's first row looks like column headers: every cell is
 * non-empty text, and either some column has non-text data below it or
 * the first row is bold while the second isn't.
 */
export function looksLikeHeader({ start, end }: SelectionRange, cells: GridData): boolean {
  if (end.row <= start.row) return false;
  for (let c = start.col; c <= end.col; c++) {
    const cell = cells.get(cellKey(start.row, c));
    if (!hasContent(cell) || cell.type !== 'text') return false;
  }
  for (const [key, cell] of cells) {
    if (!hasContent(cell) || cell.type === 'text') continue;
    const { row, col } = parseKey(key);
    if (row > start.row && row <= end.row && col >= start.col && col <= end.col) return true;
  }
  const bold = (row: number) => {
    for (let c = start.col; c <= end.col; c++) {
      if (!cells.get(cellKey(row, c))?.format?.bold) return false;
    }
    return true;
  };
  return bold(start.row) && !bold(start.row + 1);
}

/** The smallest range with both in it. */
export function rangeAround(a: SelectionRange, b: SelectionRange): SelectionRange {
  return {
    start: { row: Math.min(a.start.row, b.start.row), col: Math.min(a.start.col, b.start.col) },
    end: { row: Math.max(a.end.row, b.end.row), col: Math.max(a.end.col, b.end.col) },
  };
}

/** "Sorted A2:C9 by B, descending", after the user's sort. */
export function sortText(
  { range, keys, hasHeader }: Omit<SortDetail, 'source'>,
  skipped: number,
  t: (key: keyof GridStrings, params?: MessageParams) => string
): string {
  const ref = `${coordToRef({ row: range.start.row + (hasHeader ? 1 : 0), col: range.start.col })}:${coordToRef(range.end)}`;
  const by = keys
    .map((k) => t(k.direction === 'descending' ? 'sortKeyDescending' : 'sortKeyAscending', { col: colToLetter(k.col) }))
    .join(t('sortKeysSeparator'));
  const params: MessageParams = { range: ref, keys: by };
  if (hasHeader) params.header = t('sortHeaderKept', { row: range.start.row + 1 });
  if (skipped > 0) params.hidden = t('sortHiddenNotMoved', { count: skipped });
  return t(hasHeader ? (skipped > 0 ? 'sortedWithHeaderAndHidden' : 'sortedWithHeader') : skipped > 0 ? 'sortedWithHidden' : 'sorted', params);
}

/** Source row for each of the `targets` rows, in sorted order (stable). */
export function sortedOrder(targets: readonly number[], keys: SortDetail['keys'], valueOf: (key: string) => SortValue, textOrder: Intl.Collator | undefined): number[] {
  const rows = targets.map((row) => ({ row, values: keys.map((k) => valueOf(cellKey(row, k.col))) }));
  // Array.prototype.sort is stable (ES2019)
  rows.sort((a, b) => {
    for (let i = 0; i < keys.length; i++) {
      const result = compareSortValues(a.values[i], b.values[i], keys[i].direction, textOrder);
      if (result !== 0) return result;
    }
    return 0;
  });
  return rows.map((r) => r.row);
}

/** What a sort is asked for with, as a copy that nobody else changes. */
export function copiedSort({ range, keys, hasHeader }: Omit<SortDetail, 'source'>): Omit<SortDetail, 'source'> {
  return { range: { start: { ...range.start }, end: { ...range.end } }, keys: keys.map((k) => ({ ...k })), hasHeader };
}
