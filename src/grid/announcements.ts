/** Sentences the grid says about rows, columns and what is selected. */
import type { CollabStrings, GridStrings } from '../i18n/strings.js';
import type { MessageParams } from '../i18n/messages.js';
import { type SelectionRange, colToLetter } from '../types.js';
import type { StructureChange } from '../utils/references.js';

type Say<Key> = (key: Key, params?: MessageParams) => string;

const lineLabel = (axis: StructureChange['axis'], i: number) => (axis === 'row' ? String(i + 1) : colToLetter(i));

/** "Inserted rows 3 to 4", after the user's row or column change. */
export function structureText({ axis, kind, index, count }: StructureChange, t: Say<keyof GridStrings>): string {
  const key = `${kind === 'insert' ? 'inserted' : 'deleted'}${axis === 'row' ? 'Row' : 'Column'}${count === 1 ? '' : 's'}` as const;
  return t(key, { first: lineLabel(axis, index), last: lineLabel(axis, index + count - 1) });
}

/** "Ana inserted 2 rows above row 5", "Ana deleted columns C to D". `size` is how many there were. */
export function remoteStructureText(
  { axis, kind, index, count }: StructureChange,
  size: number,
  who: string,
  t: Say<keyof CollabStrings>
): string {
  const isRow = axis === 'row';
  if (kind === 'delete') {
    const key = isRow ? (count === 1 ? 'deletedRow' : 'deletedRows') : count === 1 ? 'deletedColumn' : 'deletedColumns';
    return t(key, { who, first: lineLabel(axis, index), last: lineLabel(axis, index + count - 1) });
  }
  if (index < size) return t(isRow ? 'insertedRowsAbove' : 'insertedColumnsLeft', { who, count, at: lineLabel(axis, index) });
  return t(isRow ? 'insertedRowsBelow' : 'insertedColumnsRight', { who, count, at: lineLabel(axis, index - 1) });
}

/** The active cell's text (`base`) with what is selected around it: columns, rows or a range. */
export function selectionText(
  base: string,
  { start, end }: SelectionRange,
  sheet: { rows: number; cols: number },
  t: Say<keyof GridStrings>
): string {
  const rows = end.row - start.row + 1;
  const cols = end.col - start.col + 1;
  if (rows === 1 && cols === 1) return base;
  const allRows = rows === sheet.rows;
  const allCols = cols === sheet.cols;
  if (allRows && !allCols) {
    return t(cols > 1 ? 'selectedColumns' : 'selectedColumn', { base, first: colToLetter(start.col), last: colToLetter(end.col) });
  }
  if (allCols && !allRows) {
    return t(rows > 1 ? 'selectedRows' : 'selectedRow', { base, first: start.row + 1, last: end.row + 1 });
  }
  return t('selectedRange', {
    base,
    rows: t('selectionRows', { count: rows }),
    cols: t('selectionColumns', { count: cols }),
  });
}

/** The refusal message for inserting or deleting rows or columns. */
export function structureRefusal(kind: 'insert' | 'delete', axis: 'row' | 'col'): keyof GridStrings {
  if (kind === 'insert') return axis === 'row' ? 'cannotInsertRows' : 'cannotInsertColumns';
  return axis === 'row' ? 'cannotDeleteRows' : 'cannotDeleteColumns';
}

/** What `data-change` calls it. */
export const structureOperation = (kind: 'insert' | 'delete', axis: 'row' | 'col') => `${kind}-${axis === 'row' ? 'rows' : 'columns'}` as const;
