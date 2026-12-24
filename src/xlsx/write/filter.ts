/** Writes the filters of a sheet: its own, and those of the tables on it. */
import { type SheetFilter, sheetFilters } from '../../engine/sheet-filters.js';
import { rangeToA1 } from '../../utils/conditional-format.js';
import { rangesOverlap } from '../../objects/collection.js';
import { fileSheetPrefix } from '../references.js';
import { attributes, escapeAttribute } from '../xml.js';
import { encodeXString } from './xml.js';
import type { SheetWriting } from './sheet.js';

export function filterXml({ range, columns }: Pick<SheetFilter, 'range' | 'columns'>): string {
  const criteria = [...columns]
    .sort((a, b) => a.col - b.col)
    .map(({ col, values }) => {
      const texts = values.filter((v) => v !== '').map((v) => `<filter val="${escapeAttribute(encodeXString(v))}"/>`);
      return `<filterColumn colId="${col - range.start.col}"><filters${attributes({ blank: values.includes('') || undefined })}>${texts.join('')}</filters></filterColumn>`;
    });
  return `<autoFilter ref="${rangeToA1(range)}">${criteria.join('')}</autoFilter>`;
}

/** Rows are hidden for all filters together; those of tables are written with them (`tables.ts`). */
export function writeFilter(target: SheetWriting): void {
  const { tables = [], name, id } = target.sheet;
  for (const row of target.book.computed.hiddenRows(id)) target.rows.set(row, { hidden: true });
  const filter = sheetFilters(target.sheet).find((f) => f.table === null);
  if (!filter) return;
  // Excel takes a file for damaged when the sheet's filter is on part of a table
  if (tables.some((t) => rangesOverlap(t.range, filter.range))) return target.add('filters');
  target.element('autoFilter', filterXml(filter));
  const absolute = rangeToA1(filter.range).replace(/([A-Z]+)([0-9]+)/g, '$$$1$$$2');
  target.ownNames.push({ name: '_xlnm._FilterDatabase', text: fileSheetPrefix(name) + absolute });
}
