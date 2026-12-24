/** Tables, `xl/tables/table1.xml`, both ways: their columns are the texts of their header cells. */
import type { RenderedCell } from '../engine/headless.js';
import { foldCase } from '../engine/values.js';
import { columnNames, headerText, headerValue } from '../tables/columns.js';
import { TABLES, dataRows, isTableName } from '../tables/table.js';
import { type TableTotal, totalOf } from '../tables/totals.js';
import type { SheetTable, TableStyleName } from '../types.js';
import { rangesOverlap } from '../objects/collection.js';
import { rangeToA1 } from '../utils/conditional-format.js';
import { ACCENTS, nearestAccent } from './colors.js';
import { noteTableFilter, tableFilterXml } from './filter.js';
import { writeFormula } from './formulas.js';
import { NS } from './package.js';
import { type SheetPart, type SheetReading, parseRange } from './reading.js';
import type { StyleReader } from './styles.js';
import type { SheetWriting } from './writing.js';
import { type XmlNode, attributes, boolAttr, child, children, decodeXString, element, encodeXString, indexAttr, parseXml, textElement } from './xml.js';

/** Our styles as Excel's, given the theme we write. */
const FILE_STYLES: Readonly<Record<TableStyleName, string>> = {
  plain: 'TableStyleLight1',
  blue: 'TableStyleMedium2',
  orange: 'TableStyleMedium3',
  grey: 'TableStyleMedium4',
  purple: 'TableStyleMedium5',
  green: 'TableStyleMedium7',
};
const FILE_TOTALS: Partial<Record<TableTotal, string>> = { countNumbers: 'countNums' };

/** The nearest of our styles; a style of Excel's has the colour of one of the theme's accents, by its number. */
function readStyle(name: string | undefined, styles: StyleReader): { name: TableStyleName; exact: boolean } {
  if (name === undefined || name === FILE_STYLES.plain) return { name: 'plain', exact: true };
  const m = /^TableStyle(Light|Medium|Dark)(\d{1,2})$/.exec(name);
  if (!m) return { name: 'plain', exact: false };
  const number = Number(m[2]) - 1;
  const accent = m[1] === 'Dark' && number > 6 ? [0, 1, 3, 5][number - 7] : number % 7;
  if (!accent) return { name: m[1] === 'Light' ? 'plain' : 'grey', exact: false };
  const nearest = nearestAccent(styles.theme(ACCENTS.blue + accent - 1));
  return { name: nearest, exact: name === FILE_STYLES[nearest] };
}

interface FileTable {
  table: SheetTable;
  columns: string[];
}

const tablesOf = new WeakMap<SheetReading, FileTable[]>();
const columnName = (name: string) => decodeXString(name).replace(/\r\n?|\n/g, ' ');

function readTable(node: XmlNode, sheet: SheetReading): void {
  const { attrs } = node;
  const { tableNames } = sheet.book;
  const name = decodeXString(attrs.displayName ?? attrs.name ?? '');
  const range = parseRange(attrs.ref);
  const totals = indexAttr(attrs.totalsRowCount) ?? 0;
  const tables = tablesOf.get(sheet) ?? [];
  const { rows, cols } = sheet.book.limits;
  const fits =
    range &&
    attrs.headerRowCount !== '0' &&
    totals < 2 &&
    range.end.row - range.start.row >= 1 + totals &&
    range.end.row < rows &&
    range.end.col < cols &&
    !tables.some((t) => rangesOverlap(t.table.range, range));
  if (attrs.tableType === 'queryTable') sheet.add('queries');
  if (!fits || !isTableName(name) || tableNames.has(foldCase(name)) || tables.length >= TABLES.limit) return sheet.add('tables', { name });
  tableNames.add(foldCase(name));
  const style = child(node, 'tableStyleInfo');
  const look = readStyle(style?.attrs.name, sheet.book.styles);
  if (!look.exact) sheet.add('table-styles', { name });
  if (child(node, 'sortState')) sheet.add('sort-state');
  tables.push({
    table: {
      id: `table${tableNames.size}`,
      name,
      range,
      totalsRow: totals === 1,
      style: {
        name: look.name,
        bandedRows: boolAttr(style?.attrs.showRowStripes),
        bandedColumns: boolAttr(style?.attrs.showColumnStripes),
        firstColumn: boolAttr(style?.attrs.showFirstColumn),
        lastColumn: boolAttr(style?.attrs.showLastColumn),
      },
    },
    columns: children(child(node, 'tableColumns'), 'tableColumn').map((c) => columnName(c.attrs.name ?? '')),
  });
  tablesOf.set(sheet, tables);
  sheet.uses(range.end.row, range.end.col);
  noteTableFilter(sheet, child(node, 'autoFilter'), name);
}

export const TABLES_PART: SheetPart = {
  elements: ['tableParts'],
  relations: ['table'],

  // Formulas in the cells say `[#This Row]`, so tables come first
  async prepare(sheet) {
    const { pkg } = sheet.book;
    for (const relation of sheet.relations) {
      if (relation.type !== 'table' || relation.external) continue;
      const xml = await pkg.text(relation.target);
      if (xml === null) continue;
      sheet.related.push(xml);
      const { node, filtered } = parseTable(xml);
      if (node) readTable(node, sheet);
      sheet.keepsValues ||= filtered;
      for (const query of await pkg.relations(relation.target)) pkg.mark(query.target);
    }
    const tables = tablesOf.get(sheet) ?? [];
    if (tables.length === 0) return;
    sheet.tableAt = (row, col) => {
      for (const { table } of tables) {
        const { start, end } = table.range;
        if (row >= start.row && row <= end.row && col >= start.col && col <= end.col) return table.name;
      }
      return undefined;
    };
  },

  finish(sheet) {
    const tables = tablesOf.get(sheet) ?? [];
    const { cells } = sheet.out;
    for (const { table, columns } of tables) {
      const { start, end } = table.range;
      const key = (i: number) => `${start.row}:${start.col + i}`;
      const names = columnNames(Array.from({ length: end.col - start.col + 1 }, (_, i) => cells[key(i)]));
      // What the file calls a column is what formulas call it, whatever its cell says
      names.forEach((name, i) => {
        const wanted = columns[i];
        if (!wanted || wanted === name) return;
        cells[key(i)] = { ...cells[key(i)], rawValue: headerValue(wanted) };
        sheet.add('table-headers', { row: start.row, col: start.col + i });
      });
    }
    if (tables.length === 0) return;
    const known = Array.isArray(sheet.memo?.tables) ? sheet.memo.tables : [];
    sheet.out.tables = tables
      .map(({ table }) => ({ ...table, id: known.find((t) => t?.name === table.name)?.id ?? table.id }))
      .sort((a, b) => (a.id < b.id ? -1 : 1));
  },
};

function parseTable(xml: string): { node: XmlNode | null; filtered: boolean } {
  const node = parseXml(xml);
  return { node: node.name === 'table' ? node : null, filtered: !!child(child(node, 'autoFilter'), 'filterColumn') };
}

// ─── Writing ────────────────────────────────────────────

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
    const id = ++book.tables;
    const info = {
      name: FILE_STYLES[style.name],
      showFirstColumn: style.firstColumn,
      showLastColumn: style.lastColumn,
      showRowStripes: style.bandedRows,
      showColumnStripes: style.bandedColumns,
    };
    const xml =
      `<table${attributes({ xmlns: NS.main, id, name: table.name, displayName: table.name, ref: rangeToA1(table.range), totalsRowCount: table.totalsRow ? 1 : undefined, totalsRowShown: table.totalsRow ? undefined : false })}>` +
      tableFilterXml(sheet, table) +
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
