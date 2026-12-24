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
import { type CellData, type GridData, type SelectionRange, type SheetTable, formatNumber, parseKey } from '../../types.js';
import { formatSteps } from '../../engine/display.js';
import { numberToText } from '../../engine/values.js';
import type { WorkbookCell } from '../../engine/workbook.js';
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

/** What a filter has of the cells it goes by. Their texts are made to be compared and dropped: with a long number format, all of them are more than the file. */
interface Shown {
  /** Those that show something, with the text of the list that is theirs or, when none is, `OTHER` */
  readonly cells: GridData;
  /** The list of each column, with a cell for each text */
  readonly lists: ReadonlyMap<number, ReadonlyMap<string, CellData>>;
  /** Columns with a formula the file has no value for: nothing says whether it is in the list */
  readonly unknown: Set<number>;
}

const cellOf = (text: string): CellData => ({ rawValue: text, displayValue: text, type: 'text' });
/** What no list has */
const OTHER = cellOf('\u0000');

/** What a cell shows, as filters compare it; null when the file doesn't say. */
function shownText(sheet: SheetReading, key: string): string | null {
  const cell = sheet.out.cells[key] as WorkbookCell | undefined;
  // A formula shows what the file has as its value
  const raw = sheet.values.get(key) ?? cell?.rawValue ?? '';
  if (raw === '') return '';
  const constant = raw.startsWith('=') ? /^="((?:[^"]|"")*)"$/.exec(raw) : null;
  if (constant) return constant[1].replace(/""/g, () => '"');
  if (raw.startsWith('=')) return null;
  const number = Number(raw);
  const format = cell?.format?.numberFormat;
  return Number.isNaN(number) ? raw : format ? formatNumber(number, format) : numberToText(number);
}

/** `shownText()`, counted. */
async function countedText(sheet: SheetReading, key: string): Promise<string | null> {
  const { pace } = sheet.book;
  if (pace.step(WORK.cell + formatSteps(sheet.out.cells[key]?.format?.numberFormat))) await pace.pause();
  return shownText(sheet, key);
}

/** Compare a cell with the list of its column. One that isn't known goes by its row: seen, or taken for hidden by the filter. */
async function compare(sheet: SheetReading, { cells, lists, unknown }: Shown, key: string): Promise<void> {
  const text = await countedText(sheet, key);
  if (text === '') return;
  const { row, col } = parseKey(key);
  const list = lists.get(col);
  if (text === null) unknown.add(col);
  if (!cells.has(key)) sheet.budget.spend(COST.item);
  cells.set(key, (text !== null ? list?.get(text) : sheet.hiddenRows.has(row) ? null : list?.values().next().value) ?? OTHER);
}

/** What the filtered columns of each filter show, in one pass over the cells: no two filters share one. */
async function shownCells(sheet: SheetReading, filters: readonly FileFilter[]): Promise<Shown[]> {
  const index = new RangeIndex(filters.map((f) => f.range));
  const out = filters.map((f): Shown => ({ cells: new Map(), lists: new Map(f.columns.map((c) => [c.col, new Map((c.values ?? []).map((text) => [text, cellOf(text)]))])), unknown: new Set() }));
  if (filters.every((f) => f.columns.length === 0)) return out;
  const { pace } = sheet.book;
  const visit = async (key: string): Promise<void> => {
    if (pace.step(WORK.cell)) await pace.pause();
    const { row, col } = parseKey(key);
    const at = index.at(row, col);
    if (at >= 0 && row !== filters[at].range.start.row && out[at].lists.has(col)) await compare(sheet, out[at], key);
  };
  // Bound: each is counted by `visit()`
  for (const key in sheet.out.cells) await visit(key);
  // What a formula elsewhere puts in cells that aren't stored
  await pace.each(sheet.values.keys(), async (key) => {
    if (!Object.prototype.hasOwnProperty.call(sheet.out.cells, key)) await visit(key);
  });
  return out;
}

/**
 * Programs that don't calculate write 0 as the value of every formula
 * (XlsxWriter does). Where that contradicts the filter it is none: compare
 * again without it. False when there is no such column.
 */
async function doubtZeros(sheet: SheetReading, shown: Shown): Promise<boolean> {
  const { pace } = sheet.book;
  const { values } = sheet;
  const zeros = new Map<number, number>([...shown.lists].flatMap(([col, list]) => (list.size > 0 && !list.has('0') ? [[col, 0]] : [])));
  await pace.each(shown.cells.keys(), (key) => {
    const { col } = parseKey(key);
    const count = zeros.get(col);
    if (count === undefined || !values.has(key)) return;
    if (values.get(key) === '0') zeros.set(col, count + 1);
    else zeros.delete(col);
  });
  const doubted = new Set([...zeros].flatMap(([col, count]) => (count > 0 ? [col] : [])));
  if (doubted.size === 0) return false;
  await pace.each([...shown.cells.keys()], async (key) => {
    if (!doubted.has(parseKey(key).col) || !values.has(key)) return;
    values.set(key, '=');
    await compare(sheet, shown, key);
  });
  return true;
}

const hiddenBy = ({ cells }: Shown, rows: number, range: SelectionRange, columns: SheetFilter['columns']) =>
  filteredRows(cells, rows, range, new Map(columns.map((c) => [c.col, new Set(c.values)])));

/** The lists of texts that the rows still to be seen have; `shown` goes by them then. */
async function listsOf(sheet: SheetReading, { range, columns }: FileFilter, { cells, unknown }: Shown): Promise<SheetFilter['columns']> {
  const { hiddenRows } = sheet;
  // Of a column with formulas that have no value there is only what the file has as its list
  const lists = columns.filter((c) => c.values || !unknown.has(c.col));
  const visible = new Map(lists.map((c) => [c.col, { texts: new Map((unknown.has(c.col) ? c.values! : []).map((text) => [text, cellOf(text)])), filled: 0 }]));
  const { pace } = sheet.book;
  await pace.each(cells.keys(), async (key) => {
    const { row, col } = parseKey(key);
    const column = visible.get(col);
    if (!column || hiddenRows.has(row)) return;
    const text = await countedText(sheet, key);
    column.filled++;
    if (text !== null && !column.texts.has(text)) {
      pace.budget.spend(COST.item + 2 * text.length);
      column.texts.set(text, cellOf(text));
    }
    cells.set(key, (text === null ? column.texts.values().next().value : column.texts.get(text)) ?? OTHER);
  });
  // Now that the lists are whole: which of the hidden rows are not in them
  await pace.each(cells.keys(), async (key) => {
    const { row, col } = parseKey(key);
    const column = visible.get(col);
    if (column && hiddenRows.has(row)) cells.set(key, column.texts.get((await countedText(sheet, key)) ?? '\u0000') ?? OTHER);
  });
  let rows = 0;
  for (let row = range.start.row + 1; row <= Math.min(range.end.row, sheet.rows - 1); row++) {
    if (pace.step()) await pace.pause();
    if (!hiddenRows.has(row)) rows++;
  }
  return [...visible].map(([col, { texts, filled }]) => ({ col, values: [...texts.keys(), ...(filled < rows && !texts.has('') ? [''] : [])] }));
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
        const work = 2 * (Math.max(0, Math.min(range.end.row, sheet.rows - 1) - range.start.row) + shown[i].cells.size);
        if (pace.step(work)) await pace.pause();
        const byLists = () => {
          const hides = lists.length === columns.length ? hiddenBy(shown[i], sheet.rows, range, lists) : null;
          return hides && [...hides].every((row) => hiddenRows.has(row)) ? hides : null;
        };
        let hides = byLists();
        if (!hides && (await doubtZeros(sheet, shown[i]))) hides = byLists();
        if (!hides) {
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
