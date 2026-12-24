/** Writes tables, `xl/tables/table1.xml`: their columns have to be the texts of their header cells. */
import { type TableTotal, totalOf } from '../../tables/totals.js';
import { columnNames, headerText } from '../../tables/columns.js';
import type { RenderedCell } from '../../engine/headless.js';
import { dataRows, headerAndData } from '../../tables/table.js';
import { rangeToA1 } from '../../utils/conditional-format.js';
import { attributes, element } from '../xml.js';
import { FILE_STYLES } from '../tables.js';
import type { SheetWriting } from './sheet.js';
import type { XlsxReportCode } from '../report.js';
import { COST, WORK } from '../budget.js';
import { writeFormula } from './formulas.js';
import { encodeXString, textElement } from './xml.js';
import { NS } from './package.js';
import { type SheetFilter, sheetFilters } from '../../engine/sheet-filters.js';
import { filterXml } from './filter.js';

const FILE_TOTALS: Partial<Record<TableTotal, string>> = { countNumbers: 'countNums' };

/** The names of a sheet's table columns by their header cells: here, and in the file, whose cells have to say just that. */
export async function headerCells(target: SheetWriting): Promise<Map<string, { name: string; text: string }>> {
  const { sheet, book } = target;
  const { names, pace } = book;
  const out = new Map<string, { name: string; text: string }>();
  await pace.each(sheet.tables ?? [], async ({ name: table, range }) => {
    const { start, end } = range;
    if (pace.step(WORK.column * (end.col - start.col))) await pace.pause();
    target.spend(COST.item * (end.col - start.col + 1));
    const keys = Array.from({ length: end.col - start.col + 1 }, (_, i) => `${start.row}:${start.col + i}`);
    columnNames(keys.map((key) => sheet.cells[key])).forEach((name, i) => out.set(keys[i], { name, text: names.columnFor(table, name)! }));
  });
  return out;
}

/** What has to be told of a header cell that says something else than the name of its column. */
export function headerIssue(cell: RenderedCell | null, text: string): XlsxReportCode | null {
  if (!cell) return 'table-headers';
  if (typeof cell.value === 'string' && cell.value.replace(/\r\n?/g, () => '\n') === text) return null;
  return typeof cell.value === 'string' && cell.value.length > text.length && headerText({ rawValue: cell.raw }) !== '' ? 'long-text' : 'table-headers';
}

/** A line break in an attribute Excel reads names from. */
export const columnAttribute = (text: string) => encodeXString(text).replace(/\n/g, () => '_x000a_');

export async function writeTables(target: SheetWriting): Promise<void> {
  const { sheet, book } = target;
  const { cells } = sheet;
  const { pace } = book;
  const headers = await headerCells(target);
  const filters = new Map(sheetFilters(sheet).map((f) => [f.table, f]));
  let parts = '';
  await pace.each(sheet.tables ?? [], async (table) => {
    const { start, end } = table.range;
    const rows = dataRows(table);
    let columns = '';
    for (let col = start.col; col <= end.col; col++) {
      if (pace.step(WORK.column)) await pace.pause();
      const { name, text } = headers.get(`${start.row}:${col}`)!;
      const raw = cells[`${rows.first}:${col}`]?.rawValue ?? '';
      let calculated = raw.startsWith('=') ? writeFormula(raw, book.names, table.name) : null;
      for (let row = rows.first + 1; calculated && row <= rows.last; row++) {
        if (pace.step(1 + (raw.length >> 4))) await pace.pause();
        if (cells[`${row}:${col}`]?.rawValue !== raw) calculated = null;
      }
      let content = calculated?.text && !calculated.array ? textElement('calculatedColumnFormula', encodeXString(calculated.text)) : '';
      const attrs: Record<string, string | number | undefined> = { id: col - start.col + 1, name: columnAttribute(text) };
      if (table.totalsRow) {
        const stored = cells[`${end.row}:${col}`]?.rawValue ?? '';
        const total = totalOf(table, name, stored);
        if (total !== 'none' && total !== 'custom') attrs.totalsRowFunction = FILE_TOTALS[total] ?? total;
        else if (total === 'custom') {
          const label = headerText({ rawValue: stored });
          const formula = stored.startsWith('=') && label === '' ? writeFormula(stored, book.names, table.name) : null;
          if (label !== '') attrs.totalsRowLabel = encodeXString(label);
          else if (formula?.text && !formula.array) {
            attrs.totalsRowFunction = 'custom';
            content += textElement('totalsRowFormula', encodeXString(formula.text));
          }
        }
      }
      columns += target.text(element('tableColumn', attrs, content));
    }
    const { style } = table;
    const { number: id, sliced } = book.tables.get(table.id)!;
    // Excel wants a filter under a slicer
    const filter: Pick<SheetFilter, 'range' | 'columns'> | undefined = filters.get(table.id) ?? (sliced ? { range: headerAndData(table), columns: [] } : undefined);
    const as = book.names.tableFor(table.name)!;
    const info = {
      name: FILE_STYLES[style.name],
      showFirstColumn: style.firstColumn,
      showLastColumn: style.lastColumn,
      showRowStripes: style.bandedRows,
      showColumnStripes: style.bandedColumns,
    };
    const xml =
      `<table${attributes({ xmlns: NS.main, id, name: as, displayName: as, ref: rangeToA1(table.range), totalsRowCount: table.totalsRow ? 1 : undefined, totalsRowShown: table.totalsRow ? undefined : false })}>` +
      (filter ? await filterXml(filter, target) : '') +
      element('tableColumns', { count: end.col - start.col + 1 }, columns) +
      element('tableStyleInfo', info) +
      '</table>';
    const path = book.pkg.path('xl/tables/table#.xml');
    await book.pkg.add(path, 'application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml', xml);
    target.relatedPart(xml);
    parts += element('tablePart', { 'r:id': target.relate('table', path) });
  });
  if (parts) target.element('tableParts', element('tableParts', { count: sheet.tables!.length }, parts));
}
