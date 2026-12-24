/**
 * Reads the filters of a sheet: its own, and one for each table. Files
 * filter by lists of texts too, but also by comparisons, colours, dates, …:
 * those become the list of what they show, taken from the rows that are not
 * hidden.
 *
 * A file only says that a row is hidden, not why. Rows that a filter's
 * lists leave out are the filter's; any other is hidden by hand, also inside
 * a filter's range. So nothing the file hides is shown, and clearing the
 * filter shows what clearing it in Excel would, but for rows in its range
 * that no list leaves out.
 */
import { type GridData, type SelectionRange, type SheetTable, formatNumber, parseKey } from '../../types.js';
import { numberToText } from '../../engine/values.js';
import { type SheetFilter, storeSheetFilters } from '../../engine/sheet-filters.js';
import { filteredRows } from '../../engine/filter.js';
import { headerAndData } from '../../tables/table.js';
import { RangeIndex } from '../../objects/range-index.js';
import { COST, WORK } from '../budget.js';
import { type XmlNode, boolAttr, child, children, decodeXString, indexAttr } from './xml.js';
import { type SheetPart, type SheetReading, parseRange } from './sheet.js';

interface FileFilter {
  range: SelectionRange;
  /** `values` is null for a filter by something else than a list of texts */
  columns: Array<{ col: number; values: string[] | null }>;
  table?: SheetTable;
}

/** An `<autoFilter>`, of a worksheet or a table. */
async function readFilter(node: XmlNode, sheet: SheetReading, table?: SheetTable): Promise<FileFilter | null> {
  const given = parseRange(node.attrs.ref);
  const range = table ? headerAndData(table) : given;
  if (!range) return null;
  const first = (given ?? range).start.col;
  const columns: FileFilter['columns'] = [];
  const seen = new Set<number>();
  await sheet.book.pace.each(children(node, 'filterColumn'), (column) => {
    const col = first + (indexAttr(column.attrs.colId) ?? 0);
    const criteria = column.children.filter((c) => c.name !== 'extLst')[0];
    if (!criteria || col < range.start.col || col > range.end.col || seen.has(col)) return;
    seen.add(col);
    const list = criteria.name === 'filters' && !child(criteria, 'dateGroupItem');
    const values = children(criteria, 'filter').map((f) => decodeXString(f.attrs.val ?? ''));
    if (boolAttr(criteria.attrs.blank)) values.push('');
    sheet.budget.spend(COST.item + (list ? values.length * COST.text : 0));
    columns.push({ col, values: list ? [...new Set(values)] : null });
  });
  return { range, columns, table };
}

const found = new WeakMap<SheetReading, FileFilter[]>();

function note(sheet: SheetReading, filter: FileFilter | null): void {
  if (!filter) return;
  sheet.claim(filter.range);
  const filters = found.get(sheet);
  if (filters) filters.push(filter);
  else found.set(sheet, [filter]);
}

/** Called for every table. */
export async function noteTableFilter(sheet: SheetReading, node: XmlNode | undefined, table: SheetTable): Promise<void> {
  if (node) note(sheet, await readFilter(node, sheet, table));
}

/** What a cell shows, as filters compare it. */
function shownText(sheet: SheetReading, key: string): string {
  const { rawValue, format } = sheet.out.cells[key];
  // A formula shows what the file has as its value
  const raw = sheet.values.get(key) ?? rawValue;
  if (raw === '') return '';
  const constant = /^="((?:[^"]|"")*)"$/.exec(raw);
  const number = Number(raw);
  return constant ? constant[1].replace(/""/g, () => '"') : Number.isNaN(number) ? raw : format?.numberFormat ? formatNumber(number, format.numberFormat) : numberToText(number);
}

/** What the filtered columns of each filter show, in one pass over the cells: no two filters share one. */
async function shownCells(sheet: SheetReading, filters: readonly FileFilter[]): Promise<GridData[]> {
  const index = new RangeIndex(filters.map((f) => f.range));
  const wanted = filters.map((f) => new Set(f.columns.map((c) => c.col)));
  const out = filters.map((): GridData => new Map());
  if (wanted.every((columns) => columns.size === 0)) return out;
  const { pace } = sheet.book;
  for (const key in sheet.out.cells) {
    if (pace.step(WORK.cell)) await pace.pause();
    const { row, col } = parseKey(key);
    const at = index.at(row, col);
    if (at < 0 || !wanted[at].has(col) || row === filters[at].range.start.row) continue;
    const text = shownText(sheet, key);
    if (text === '') continue;
    pace.budget.spend(COST.item);
    out[at].set(key, { rawValue: text, displayValue: text, type: 'text' });
  }
  return out;
}

const hiddenBy = (shown: GridData, rows: number, range: SelectionRange, columns: SheetFilter['columns']) =>
  filteredRows(shown, rows, range, new Map(columns.map((c) => [c.col, new Set(c.values)])));

/** The lists of texts that the rows still to be seen have. */
async function listsOf(sheet: SheetReading, { range, columns }: FileFilter, shown: GridData): Promise<SheetFilter['columns']> {
  const { hiddenRows } = sheet;
  const visible = new Map(columns.map((c) => [c.col, { values: new Set<string>(), filled: 0 }]));
  const { pace } = sheet.book;
  await pace.each(shown, ([key, { displayValue }]) => {
    const { row, col } = parseKey(key);
    if (hiddenRows.has(row)) return;
    const column = visible.get(col)!;
    column.values.add(displayValue);
    column.filled++;
  }, 5);
  let rows = 0;
  for (let row = range.start.row + 1; row <= Math.min(range.end.row, sheet.rows - 1); row++) {
    if (pace.step()) await pace.pause();
    if (!hiddenRows.has(row)) rows++;
  }
  return [...visible].map(([col, { values, filled }]) => ({ col, values: [...values, ...(filled < rows ? [''] : [])] }));
}

/** The filters that can be: on the sheet, and with no cell in two of them. */
function kept(sheet: SheetReading): FileFilter[] {
  // Once over them: one of the sheet, and one for each table
  const inside = (found.get(sheet) ?? []).flatMap((filter) => {
    const range = sheet.clip(filter.range);
    if (range && filter.columns.every((c) => c.col <= range.end.col)) return [{ ...filter, range }];
    sheet.add('filters');
    return [];
  });
  const index = new RangeIndex(inside.map((f) => f.range), true);
  return inside.filter(({ range }, i) => {
    const free = index.anyIn(range) < 0;
    if (free) index.add(i);
    else sheet.add('filters');
    return free;
  });
}

export const FILTER: SheetPart = {
  elements: ['autoFilter'],
  async read(node, sheet) {
    if (!found.get(sheet)?.some((f) => !f.table)) note(sheet, await readFilter(node, sheet));
  },

  async finish(sheet) {
    const { hiddenRows, filteredRows: explained } = sheet;
    const { pace } = sheet.book;
    const filters = kept(sheet);
    const shown = await shownCells(sheet, filters);
    const out: SheetFilter[] = [];
    await pace.each(filters, async (filter, i) => {
      const { range, columns, table } = filter;
      let lists = columns.flatMap(({ col, values }) => (values ? [{ col, values }] : []));
      if (columns.length > 0) {
        // A file can have thousands of tables, each as long as the sheet
        const work = 2 * (Math.max(0, Math.min(range.end.row, sheet.rows - 1) - range.start.row) + shown[i].size);
        if (pace.step(work)) await pace.pause();
        let hides = lists.length === columns.length ? hiddenBy(shown[i], sheet.rows, range, lists) : null;
        if (!hides || ![...hides].every((row) => hiddenRows.has(row))) {
          if (pace.step(work)) await pace.pause();
          sheet.add('filter-criteria', { count: columns.length });
          lists = await listsOf(sheet, filter, shown[i]);
          hides = hiddenBy(shown[i], sheet.rows, range, lists);
        }
        await pace.each(hides, (row) => void (hiddenRows.has(row) && explained.add(row)));
      }
      out.push({ table: table?.id ?? null, range, columns: lists });
    });
    storeSheetFilters(sheet.out, out);
  },
};
