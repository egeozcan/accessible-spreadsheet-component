/** Writes the filters of a sheet: its own, and those of the tables on it. */
import { type SheetFilter, sheetFilters } from '../../engine/sheet-filters.js';
import { rangeToA1 } from '../../utils/conditional-format.js';
import { rangesOverlap } from '../../objects/collection.js';
import { fileSheetPrefix } from '../references.js';
import { attributes, escapeAttribute } from '../xml.js';
import { encodeXString } from './xml.js';
import type { SheetWriting } from './sheet.js';

export async function filterXml({ range, columns }: Pick<SheetFilter, 'range' | 'columns'>, target: SheetWriting): Promise<string> {
  const { pace } = target.book;
  let criteria = '';
  await pace.each([...columns].sort((a, b) => a.col - b.col), async ({ col, values }) => {
    criteria += `<filterColumn colId="${col - range.start.col}"><filters${attributes({ blank: values.includes('') || undefined })}>`;
    await pace.each(values, (v) => {
      if (v !== '') criteria += target.text(`<filter val="${escapeAttribute(encodeXString(v))}"/>`);
    });
    criteria += '</filters></filterColumn>';
  });
  return `<autoFilter ref="${rangeToA1(range)}">${criteria}</autoFilter>`;
}

const HIDDEN = { hidden: true };

/** Rows are hidden for all filters together; those of tables are written with them (`tables.ts`). */
export async function writeFilter(target: SheetWriting): Promise<void> {
  const { tables = [], name, id } = target.sheet;
  await target.book.pace.each(target.book.computed.hiddenRows(id), (row) => target.row(row, HIDDEN));
  const filter = sheetFilters(target.sheet).find((f) => f.table === null);
  if (!filter) return;
  // Excel takes a file for damaged when the sheet's filter is on part of a table
  if (tables.some((t) => rangesOverlap(t.range, filter.range))) return target.add('filters');
  target.element('autoFilter', await filterXml(filter, target));
  const absolute = rangeToA1(filter.range).replace(/([A-Z]+)([0-9]+)/g, '$$$1$$$2');
  target.ownNames.push({ name: '_xlnm._FilterDatabase', text: fileSheetPrefix(name) + absolute });
}
