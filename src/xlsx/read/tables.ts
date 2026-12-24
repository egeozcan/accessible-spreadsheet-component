/** Reads tables, `xl/tables/table1.xml`. */
import type { SheetTable, TableStyleName } from '../../types.js';
import { rangesOverlap } from '../../objects/collection.js';
import { RangeIndex } from '../../objects/range-index.js';
import { TABLES, isTableName } from '../../tables/table.js';
import { isObjectId } from '../../objects/kind.js';
import { foldCase } from '../../engine/values.js';
import { columnNames } from '../../tables/columns.js';
import { FILE_STYLES } from '../tables.js';
import type { StyleReader } from './styles.js';
import { ACCENTS, nearestAccent } from './colors.js';
import { type BookReading, type SheetPart, type SheetReading, parseRange } from './sheet.js';
import { type XmlNode, boolAttr, child, children, decodeXString, indexAttr } from './xml.js';
import { noteTableFilter } from './filter.js';
import { COST } from '../budget.js';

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

export interface FileTable {
  table: SheetTable;
  /** What the file calls the columns, and their numbers in it */
  columns: string[];
  /** Where each is in the list, by the numbers they have */
  columnIds: ReadonlyMap<string, number>;
}

const tablesOf = new WeakMap<SheetReading, FileTable[]>();
/** The tables of all sheets by their number in the file, which slicers know them by */
const byNumber = new WeakMap<BookReading, Map<string, FileTable>>();

export function tableByNumber(book: BookReading, id: string | undefined): FileTable | undefined {
  return byNumber.get(book)?.get(id ?? '');
}
/** Whose ids are taken, by workbook */
const idsOf = new WeakMap<BookReading, { taken: Set<string>; next: number }>();

/** The id the table with a number in the file had when it was written, else a new one. */
function idFor({ book }: SheetReading, number: string | undefined): string {
  let ids = idsOf.get(book);
  if (!ids) idsOf.set(book, (ids = { taken: new Set(), next: 1 }));
  const known: unknown = book.tableIds[(indexAttr(number) ?? 0) - 1];
  let id = isObjectId(known) ? known : '';
  // Bound: once over the ids there are, for all tables together
  while (id === '' || ids.taken.has(id)) id = `table${ids.next++}`;
  ids.taken.add(id);
  return id;
}
export const tableName = ({ attrs }: XmlNode) => decodeXString(attrs.displayName ?? attrs.name ?? '');
const columnName = (name: string) => decodeXString(name).replace(/\r\n?|\n/g, () => ' ');

async function readTable(node: XmlNode, sheet: SheetReading): Promise<void> {
  const { attrs } = node;
  const { tableNames, goneTables } = sheet.book;
  const name = tableName(node);
  const range = parseRange(attrs.ref);
  const totals = indexAttr(attrs.totalsRowCount) ?? 0;
  const tables = tablesOf.get(sheet) ?? [];
  // It is compared with each of the others
  if (sheet.book.pace.step(tables.length)) await sheet.book.pace.pause();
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
  if (!fits || !isTableName(name) || tableNames.has(foldCase(name)) || tables.length >= TABLES.limit) {
    goneTables.add(foldCase(name));
    return sheet.add('tables', { name });
  }
  tableNames.add(foldCase(name));
  const id = idFor(sheet, attrs.id);
  const style = child(node, 'tableStyleInfo');
  const look = readStyle(style?.attrs.name, sheet.book.styles);
  if (!look.exact) sheet.add('table-styles', { name });
  if (child(node, 'sortState')) sheet.add('sort-state');
  const columns = children(child(node, 'tableColumns'), 'tableColumn').slice(0, range.end.col - range.start.col + 1);
  sheet.budget.spend(columns.length * COST.item);
  const found: FileTable = {
    table: {
      id,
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
    columns: columns.map((c) => columnName(c.attrs.name ?? '')),
    columnIds: new Map(columns.map((c, i): [string, number] => [c.attrs.id ?? '', i]).reverse()),
  };
  tables.push(found);
  tablesOf.set(sheet, tables);
  const numbers = byNumber.get(sheet.book) ?? new Map<string, FileTable>();
  byNumber.set(sheet.book, numbers.set(attrs.id ?? '', found));
  sheet.uses(range.end.row, range.end.col);
  await noteTableFilter(sheet, child(node, 'autoFilter'), found.table);
}

export const TABLES_PART: SheetPart = {
  elements: ['tableParts'],
  relations: ['table'],

  // Formulas in the cells say `[#This Row]`, so tables come first
  async prepare(sheet) {
    const { pkg, pace } = sheet.book;
    await pace.each(sheet.relations, async (relation) => {
      if (relation.type !== 'table' || relation.external) return;
      const xml = await pkg.text(relation.target);
      if (xml === null) return;
      sheet.relatedText(xml);
      const { node, filtered } = parseTable(await pkg.parse(xml, ['autoFilter', 'tableColumns']));
      if (node) await readTable(node, sheet);
      sheet.keepsValues ||= filtered;
      await pace.each(await pkg.relations(relation.target), (query) => pkg.mark(query.target));
    });
    const tables = tablesOf.get(sheet) ?? [];
    if (tables.length === 0) return;
    const index = new RangeIndex(tables.map((t) => t.table.range));
    sheet.tableAt = (row, col) => tables[index.at(row, col)]?.table.name;
  },

  async finish(sheet) {
    const { pace } = sheet.book;
    const tables = tablesOf.get(sheet) ?? [];
    const { cells } = sheet.out;
    await pace.each(tables, async ({ table, columns }) => {
      // A name is made for each, which is compared with those before it
      if (pace.step(5 * columns.length)) await pace.pause();
      const { start } = table.range;
      const key = (i: number) => `${start.row}:${start.col + i}`;
      const names = columnNames(columns.map((_, i) => cells[key(i)]));
      // What the file calls a column is what formulas call it, whatever its cell says
      names.forEach((name, i) => {
        const wanted = columns[i];
        if (!wanted || wanted === name) return;
        cells[key(i)] = { ...cells[key(i)], rawValue: sheet.literal(wanted, { row: start.row, col: start.col + i }) };
        sheet.add('table-headers', { row: start.row, col: start.col + i });
      });
    });
    if (tables.length > 0) sheet.out.tables = tables.map((t) => t.table).sort((a, b) => (a.id < b.id ? -1 : 1));
  },
};

function parseTable(node: XmlNode): { node: XmlNode | null; filtered: boolean } {
  return { node: node.name === 'table' ? node : null, filtered: !!child(child(node, 'autoFilter'), 'filterColumn') };
}
