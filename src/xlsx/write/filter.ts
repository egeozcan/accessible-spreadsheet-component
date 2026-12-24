/** Writes the filter of a sheet, or of a table on it. */
import type { WorkbookSheet } from '../../engine/workbook.js';
import { rangeToA1 } from '../../utils/conditional-format.js';
import type { SelectionRange, SheetTable } from '../../types.js';
import { headerAndData } from '../../tables/table.js';
import { rangesOverlap } from '../../objects/collection.js';
import { sheetPrefix } from '../../engine/parser.js';
import { attributes, escapeAttribute } from '../xml.js';
import { encodeXString } from './xml.js';
import type { SheetWriting } from './sheet.js';

function filterXml({ range, columns }: NonNullable<WorkbookSheet['filter']>): string {
  const criteria = [...columns]
    .sort((a, b) => a.col - b.col)
    .map(({ col, values }) => {
      const texts = values.filter((v) => v !== '').map((v) => `<filter val="${escapeAttribute(encodeXString(v))}"/>`);
      return `<filterColumn colId="${col - range.start.col}"><filters${attributes({ blank: values.includes('') || undefined })}>${texts.join('')}</filters></filterColumn>`;
    });
  return `<autoFilter ref="${rangeToA1(range)}">${criteria.join('')}</autoFilter>`;
}

const sameRange = (a: SelectionRange, b: SelectionRange) => rangeToA1(a) === rangeToA1(b);

/** The `<autoFilter>` of a table, when the sheet's filter is on it. */
export function tableFilterXml(sheet: WorkbookSheet, table: SheetTable): string {
  return sheet.filter && sameRange(sheet.filter.range, headerAndData(table)) ? filterXml(sheet.filter) : '';
}

export function writeFilter(target: SheetWriting): void {
  const { filter, tables = [], name, id } = target.sheet;
  if (!filter) return;
  const hide = () => {
    for (const row of target.book.computed.hiddenRows(id)) target.rows.set(row, { ...target.rows.get(row), hidden: true });
  };
  if (tables.some((t) => sameRange(filter.range, headerAndData(t)))) return hide();
  // Excel takes a file for damaged when the sheet's filter is on part of a table
  if (tables.some((t) => rangesOverlap(t.range, filter.range))) return target.add('filters');
  hide();
  target.element('autoFilter', filterXml(filter));
  const absolute = rangeToA1(filter.range).replace(/([A-Z]+)([0-9]+)/g, '$$$1$$$2');
  target.ownNames.push({ name: '_xlnm._FilterDatabase', text: sheetPrefix(name) + absolute });
}
