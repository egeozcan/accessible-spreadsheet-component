/** Cells that hold several values, as text. */
import type { Localization } from '../i18n/messages.js';
import type { CellArray, CellArrayItem } from '../types.js';

/** The text of one value of a cell that holds several, as shown in the values popup and the filter menu. */
export function arrayItemText(item: CellArrayItem): string {
  if (item === null) return '';
  if (typeof item === 'object') return `{${arrayText(item)}}`;
  return typeof item === 'boolean' ? (item ? 'TRUE' : 'FALSE') : String(item);
}

export function arrayText(array: CellArray): string {
  const rows: string[] = [];
  for (let r = 0; r < array.rows; r++) {
    rows.push(array.values.slice(r * array.cols, (r + 1) * array.cols).map(arrayItemText).join(', '));
  }
  return array.cols === 1 ? rows.join(', ') : rows.join('; ');
}

/** "list of 3 items" / "array of 2 rows and 3 columns", for announcements. */
export function describeArray(array: CellArray, l10n: Localization): string {
  const strings = l10n.strings.grid;
  if (array.cols === 1 || array.rows === 1) {
    return l10n.t(strings.arrayList, { count: array.rows * array.cols });
  }
  return l10n.t(strings.arrayTable, { rows: array.rows, cols: array.cols });
}
