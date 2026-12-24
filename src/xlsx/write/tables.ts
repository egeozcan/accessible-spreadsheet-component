/** Writes tables, `xl/tables/table1.xml`: their columns have to be the texts of their header cells. */
import { type TableTotal, totalOf } from '../../tables/totals.js';
import { columnNames, headerText } from '../../tables/columns.js';
import type { RenderedCell } from '../../engine/headless.js';
import { dataRows, headerAndData } from '../../tables/table.js';
import { rangeToA1 } from '../../utils/conditional-format.js';
import { attributes, element } from '../xml.js';
import { FILE_STYLES } from '../tables.js';
import type { SheetWriting } from './sheet.js';
import { writeFormula } from './formulas.js';
import { encodeXString, textElement } from './xml.js';
import { NS } from './package.js';
import { type SheetFilter, sheetFilters } from '../../engine/sheet-filters.js';
import { filterXml } from './filter.js';

const FILE_TOTALS: Partial<Record<TableTotal, string>> = { countNumbers: 'countNums' };

/** The texts of a table's header cells, which have to be the names of its columns. */
export function headerCells(sheet: SheetWriting['sheet']): Map<string, string> {
  const out = new Map<string, string>();
  for (const { range } of sheet.tables ?? []) {
    const { start, end } = range;
    const keys = Array.from({ length: end.col - start.col + 1 }, (_, i) => `${start.row}:${start.col + i}`);
    columnNames(keys.map((key) => sheet.cells[key])).forEach((name, i) => out.set(keys[i], name));
  }
  return out;
}

/** Whether a header cell says something else than the name of its column. */
export function isRenamedHeader(cell: RenderedCell, name: string): boolean {
  return cell.value !== name || headerText({ rawValue: cell.raw }) !== name;
}

export async function writeTables(target: SheetWriting): Promise<void> {
  const { sheet, book } = target;
  const { cells } = sheet;
  const headers = headerCells(sheet);
  const filters = new Map(sheetFilters(sheet).map((f) => [f.table, f]));
  let parts = '';
  for (const table of sheet.tables ?? []) {
    const { start, end } = table.range;
    const rows = dataRows(table);
    let columns = '';
    for (let col = start.col; col <= end.col; col++) {
      const name = headers.get(`${start.row}:${col}`)!;
      const raw = cells[`${rows.first}:${col}`]?.rawValue ?? '';
      let calculated = raw.startsWith('=') ? writeFormula(raw, book.names, table.name) : null;
      for (let row = rows.first + 1; calculated && row <= rows.last; row++) if (cells[`${row}:${col}`]?.rawValue !== raw) calculated = null;
      let content = calculated?.text && !calculated.array ? textElement('calculatedColumnFormula', encodeXString(calculated.text)) : '';
      const attrs: Record<string, string | number | undefined> = { id: col - start.col + 1, name: encodeXString(name) };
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
      columns += element('tableColumn', attrs, content);
    }
    const { style } = table;
    const { number: id, sliced } = book.tables.get(table.id)!;
    let filter: Pick<SheetFilter, 'range' | 'columns'> | undefined = filters.get(table.id);
    if (!filter && sliced) {
      filter = { range: headerAndData(table), columns: [] };
      target.unfiltered.push(table.id);
    }
    const info = {
      name: FILE_STYLES[style.name],
      showFirstColumn: style.firstColumn,
      showLastColumn: style.lastColumn,
      showRowStripes: style.bandedRows,
      showColumnStripes: style.bandedColumns,
    };
    const xml =
      `<table${attributes({ xmlns: NS.main, id, name: table.name, displayName: table.name, ref: rangeToA1(table.range), totalsRowCount: table.totalsRow ? 1 : undefined, totalsRowShown: table.totalsRow ? undefined : false })}>` +
      (filter ? filterXml(filter) : '') +
      element('tableColumns', { count: end.col - start.col + 1 }, columns) +
      element('tableStyleInfo', info) +
      '</table>';
    const path = book.pkg.path('xl/tables/table#.xml');
    await book.pkg.add(path, 'application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml', xml);
    target.related.push(xml);
    parts += element('tablePart', { 'r:id': target.relate('table', path) });
  }
  if (parts) target.element('tableParts', element('tableParts', { count: sheet.tables!.length }, parts));
}
