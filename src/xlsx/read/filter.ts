/**
 * Reads the filters of a sheet: its own, and one for each table. The grid
 * filters by lists of texts, files also by comparisons, dates, …, which
 * become the list of what they select.
 *
 * What holds in the end: the rows a filter shows are those its criteria
 * select by the values the grid shows. The values the file has for formulas
 * are no measure of that. Programs that don't calculate write none, an empty
 * one, or 0 for all of them, and others have computed something else. So
 * where a criterion goes by formulas the workbook is computed
 * (`applyFilters()`, once all of it is read), unless that takes more than
 * its share (`SHARE`). The values of the file count in three places only:
 * then, for functions only the host has, and to see why a row is hidden.
 *
 * For a file only says that a row is hidden. What the filters leave out is
 * theirs, any other row the file hides is hidden by hand, also inside a
 * filter's range: nothing the file hides is shown. But for a row that was
 * left out by the value the file has, when that is no longer its value.
 *
 * A criterion that selects none of the rows the file shows, by the file's
 * own values, is not what hid the others: it goes by the rows then, like
 * those that can't be read.
 */
import { type CellData, type CellValue, type GridData, type SelectionRange, type SheetTable, parseKey } from '../../types.js';
import { formatSteps, localArrayItemText } from '../../engine/display.js';
import { arrayScalars, filterCellMatches } from '../../engine/filter.js';
import type { HeadlessWorkbook } from '../../engine/headless.js';
import { type SheetFilter, sheetFilters, storeSheetFilters } from '../../engine/sheet-filters.js';
import { type Workbook, type WorkbookSheet, requiredVersion } from '../../engine/workbook.js';
import { sameRange } from '../../objects/collection.js';
import { RangeIndex } from '../../objects/range-index.js';
import { headerAndData } from '../../tables/table.js';
import { hasOwn } from '../../utils/json.js';
import { type LineRange, hasLine, linesOf, normalizeLines, removeLines } from '../../utils/line-ranges.js';
import { COST, WORK } from '../budget.js';
import { compute, overLimit } from '../computing.js';
import { XlsxError } from '../errors.js';
import { type Criterion, type FilteredValue, listTest, readCriterion } from './criteria.js';
import { DAYS_1904 } from './days.js';
import { type SheetPart, type SheetReading, parseRange } from './sheet.js';
import { type XmlNode, children, indexAttr } from './xml.js';

/** How much of the time and the work of reading a file may go into computing it for its filters: nobody else gets a turn in it */
const SHARE = 0.1;

interface FileFilter {
  range: SelectionRange;
  /** `criterion` is made once all cells are read: what a number means depends on them */
  columns: Array<{ col: number; node: XmlNode; criterion: Criterion | null }>;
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
    // Each entry is taken apart, and kept as a text and to compare with
    sheet.budget.work(5 * criteria.children.length);
    sheet.budget.spend(COST.item + 3 * criteria.children.length * COST.text);
    columns.push({ col, node: criteria, criterion: null });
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

/** What the filters of a sheet need of the file, once its cells are gone. */
interface Waiting {
  sheet: SheetReading;
  filters: FileFilter[];
}
const waiting = new WeakMap<SheetReading, Waiting>();

export const FILTER: SheetPart = {
  elements: ['autoFilter'],
  async read(node, sheet) {
    if (!found.get(sheet)?.some((f) => !f.table)) note(sheet, await readFilter(node, sheet));
  },

  /** Where the filters are. What they select waits for `applyFilters()`. */
  async finish(sheet) {
    const filters = kept(sheet);
    await sheet.book.pace.each(filters, async ({ range, columns }) => {
      await sheet.book.pace.each(columns, (column) => {
        const { start, end } = range;
        const days = sheet.days.anyIn([{ start: { row: start.row + 1, col: column.col }, end: { row: Math.max(end.row, start.row + 1), col: column.col } }]);
        const criterion = (column.criterion = readCriterion(column.node, days ? DAYS_1904 : 0));
        if (criterion?.is !== 'list' || criterion.days.length > 0) sheet.add('filter-criteria');
      });
    });
    storeSheetFilters(sheet.out, filters.map(({ range, table }) => ({ table: table?.id ?? null, range, columns: [] })));
    if (filters.some((f) => f.columns.length > 0)) waiting.set(sheet, { sheet, filters });
  },
};

/** Cells to filter by, computed here or as the file has them. */
interface View {
  cells: GridData;
  value(key: string): CellValue;
  text(key: string, cell: CellData): string;
  /** Formulas nothing is known of */
  unknown: ReadonlySet<string>;
}

/** The filtered columns of a sheet, with the values the file has for formulas, or without them. */
async function fileCells({ sheet, filters }: Waiting, stored: WorkbookSheet): Promise<{ cells: WorkbookSheet['cells']; unknown: Set<string>; formulas: boolean }> {
  const { pace } = sheet.book;
  const { values } = sheet;
  const cells: WorkbookSheet['cells'] = {};
  const unknown = new Set<string>();
  const index = new RangeIndex(filters.map((f) => f.range));
  const columns = filters.map((f) => new Set(f.columns.map((c) => c.col)));
  /** Columns whose formulas are all 0 in the file, as those of programs that don't calculate are */
  const zeros = new Map<number, boolean>();
  const formulas: string[] = [];
  const isFiltered = (key: string): boolean => {
    const { row, col } = parseKey(key);
    const at = index.at(row, col);
    return at >= 0 && row !== filters[at].range.start.row && columns[at].has(col);
  };
  for (const key in stored.cells) {
    if (pace.step(WORK.cell)) await pace.pause();
    if (!isFiltered(key)) continue;
    const cell = stored.cells[key];
    pace.budget.spend(COST.item);
    if (!cell.rawValue.startsWith('=') && !values.has(key)) cells[key] = cell;
    else {
      const { col } = parseKey(key);
      zeros.set(col, (zeros.get(col) ?? true) && values.get(key) === '0');
      formulas.push(key);
    }
  }
  // What a formula elsewhere puts in cells that aren't stored
  await pace.each(values.keys(), (key) => {
    if (hasOwn(stored.cells, key) || !isFiltered(key)) return;
    pace.budget.spend(COST.item);
    formulas.push(key);
  });
  await pace.each(formulas, (key) => {
    const { row, col } = parseKey(key);
    const value = values.get(key);
    if (value === undefined || zeros.get(col)) unknown.add(key);
    else if (row < stored.rows && col < stored.cols) cells[key] = { ...stored.cells[key], rawValue: value };
  });
  return { cells, unknown, formulas: formulas.length > 0 };
}

/** What a column of a filter selects, of the rows that have something in it. */
interface Selected {
  col: number;
  /** Rows whose cells show something, or nobody knows */
  filled: Set<number>;
  rows: Set<number>;
  /** Rows that are not selected but show a text that is in the list, too */
  alike: Set<number>;
  blank: boolean;
  /** For the grid's filter; null when there is no list that says it */
  values: string[] | null;
  /** The list is the file's; with `extended`, it was before texts were added to it */
  isOwn: boolean;
  extended: boolean;
  tooLong: boolean;
  /** Some cells nobody knows */
  unsure: boolean;
}

class Filtering {
  /** Rows the file hides, by hand or by a filter */
  private readonly _lines: readonly LineRange[];

  constructor(
    private readonly _sheet: SheetReading,
    private readonly _stored: WorkbookSheet
  ) {
    this._lines = _stored.hiddenRows ?? [];
  }

  private _isHidden(row: number): boolean {
    return hasLine(this._lines, row);
  }

  /** The cells in the filtered columns of each filter, by column and row, in one pass: no two filters share one. */
  private async _cells({ cells, unknown }: View, filters: readonly FileFilter[]): Promise<Array<Map<number, Map<number, string>>>> {
    const { pace } = this._sheet.book;
    const index = new RangeIndex(filters.map((f) => f.range));
    const out = filters.map((f) => new Map(f.columns.map((c) => [c.col, new Map<number, string>()])));
    const visit = (key: string) => {
      const { row, col } = parseKey(key);
      const at = index.at(row, col);
      const column = at >= 0 && row !== filters[at].range.start.row ? out[at].get(col) : undefined;
      if (!column) return;
      pace.budget.spend(2 * COST.item);
      column.set(row, key);
    };
    await pace.each(cells.keys(), visit, WORK.cell);
    await pace.each(unknown, visit, WORK.cell);
    // Lists are in the order of the rows
    const ordered: typeof out = [];
    await pace.each(out, async (columns) => {
      const rows: Array<[number, Map<number, string>]> = [];
      await pace.each(columns, async ([col, keys]) => {
        if (pace.step(5 * keys.size)) await pace.pause();
        rows.push([col, new Map([...keys].sort(([a], [b]) => a - b))]);
      });
      ordered.push(new Map(rows));
    });
    return ordered;
  }

  /** What one column selects. */
  private async _select(view: View, { range }: FileFilter, { col, criterion }: FileFilter['columns'][number], cells: ReadonlyMap<number, string>): Promise<Selected> {
    const { book, values: inFile } = this._sheet;
    const { pace, limits } = book;
    const list = criterion?.is === 'list' ? criterion : null;
    const out: Selected = { col, filled: new Set(), rows: new Set(), alike: new Set(), blank: false, values: null, isOwn: list !== null && list.days.length === 0, extended: false, tooLong: false, unsure: false };
    const texts = new Set(list?.values);
    const read = async (key: string): Promise<{ cell: CellData; shown: FilteredValue }> => {
      const cell = view.cells.get(key)!;
      if (pace.step(WORK.cell + formatSteps(cell.format?.numberFormat))) await pace.pause();
      const items = cell.array && arrayScalars(cell.array).map((item) => localArrayItemText(item, null));
      return { cell, shown: { value: view.value(key), text: view.text(key, cell), items } };
    };
    let test: ((shown: FilteredValue) => boolean) | null = null;
    if (list) test = listTest(list);
    else if (criterion?.is === 'test') test = criterion.test;
    else if (criterion?.is === 'of numbers') {
      const numbers: number[] = [];
      await pace.each(cells.values(), (key) => {
        const value = view.unknown.has(key) ? null : view.value(key);
        if (typeof value === 'number') numbers.push(value);
      });
      if (pace.step(10 * numbers.length)) await pace.pause();
      const among = criterion.test(numbers);
      test = ({ value }) => typeof value === 'number' && among(value);
    }
    const add = (text: string) => {
      if (texts.has(text)) return;
      pace.budget.spend(COST.item + 2 * text.length);
      texts.add(text);
    };
    const select = (row: number, { items, text }: FilteredValue) => {
      out.rows.add(row);
      (items ?? [text]).forEach(add);
    };
    /** Numbers a list doesn't have in the form they are shown in here, in rows the file shows */
    const others: Array<[row: number, text: string]> = [];
    const matched = new Set<string>();
    let left = false;
    await pace.each(cells, async ([row, key]) => {
      if (view.unknown.has(key)) {
        out.unsure = true;
        out.filled.add(row);
        if (!this._isHidden(row)) out.rows.add(row);
        return;
      }
      const { cell, shown } = await read(key);
      if (shown.text === '') return;
      out.filled.add(row);
      if (test ? test(shown) : !this._isHidden(row)) {
        select(row, shown);
        if (list && texts.has(shown.text)) matched.add(shown.text);
      } else {
        left = true;
        if (!list || typeof shown.value !== 'number' || !cell.format?.numberFormat || this._isHidden(row)) return;
        const before = inFile.get(key);
        if (!cell.rawValue.startsWith('=') || Number(before) === shown.value) others.push([row, shown.text]);
      }
    });
    // An entry nothing shows can be how the file's program writes such a number: the row it shows tells
    if (others.length > 0 && list!.values.some((v) => !matched.has(v)) && this._hidesIn(range)) {
      out.isOwn = false;
      out.extended = true;
      await pace.each(others, ([row, text]) => select(row, { value: null, text }));
    }
    out.blank = list ? list.blank : criterion ? criterion.is === 'test' && criterion.blank : await this._showsBlank(range, out.filled);
    if (out.blank) texts.add('');
    // Two numbers can look the same, and only one be selected
    if (left && !out.isOwn) {
      await pace.each(cells, async ([row, key]) => {
        if (out.rows.has(row) || !out.filled.has(row) || view.unknown.has(key)) return;
        const { cell, shown } = await read(key);
        if (filterCellMatches(cell, texts, shown.text)) out.alike.add(row);
      });
    }
    const values = [...texts];
    if (values.length > limits.cellsPerSheet || values.some((v) => v.length > limits.rawValueLength)) out.tooLong = true;
    // Of formulas nobody knows the values of, a list is all there is to say
    else if (!out.unsure || out.isOwn) out.values = values;
    return out;
  }

  private _hidesIn({ start, end }: SelectionRange): boolean {
    // Bound: the lines, once for a column
    return this._lines.some(([from, to]) => from <= end.row && to > start.row);
  }

  private async _showsBlank({ start, end }: SelectionRange, filled: ReadonlySet<number>): Promise<boolean> {
    const { pace } = this._sheet.book;
    for (let row = start.row + 1; row <= end.row; row++) {
      if (pace.step()) await pace.pause();
      if (!filled.has(row) && !this._isHidden(row)) return true;
    }
    return false;
  }

  /** Whether all columns of a filter select a row. */
  private _isSelected(columns: readonly Selected[], row: number): boolean {
    return columns.every((c) => (c.filled.has(row) ? c.rows.has(row) : c.blank));
  }

  private async _columns(view: View, filters: readonly FileFilter[]): Promise<Selected[][]> {
    const { pace } = this._sheet.book;
    const cells = await this._cells(view, filters);
    const out: Selected[][] = [];
    await pace.each(filters, async (filter, i) => {
      const columns: Selected[] = [];
      await pace.each(filter.columns, async (column) => void columns.push(await this._select(view, filter, column, cells[i].get(column.col)!)));
      out.push(columns);
    });
    return out;
  }

  private _rowsOf({ start, end }: SelectionRange): { from: number; to: number } {
    return { from: start.row + 1, to: Math.min(end.row, this._stored.rows - 1) };
  }

  /** Whether the rows a filter shows in the file are those it selects by the file's own values: then it hid the others by them. */
  private async _wentBy(columns: readonly Selected[], { unknown }: View, range: SelectionRange): Promise<boolean> {
    if (unknown.size > 0) return false;
    const { pace } = this._sheet.book;
    const { from, to } = this._rowsOf(range);
    for (let row = from; row <= to; row++) {
      if (pace.step(columns.length)) await pace.pause();
      if (!this._isHidden(row) && !this._isSelected(columns, row)) return false;
    }
    return true;
  }

  /** Whether a column selects a row that the file shows, or there is none that could be. */
  private async _hasShown({ filled, rows, blank }: Selected, range: SelectionRange): Promise<boolean> {
    const { pace } = this._sheet.book;
    const { from, to } = this._rowsOf(range);
    let shown = false;
    for (let row = from; row <= to; row++) {
      if (pace.step()) await pace.pause();
      if (this._isHidden(row)) continue;
      if (filled.has(row) ? rows.has(row) : blank) return true;
      shown = true;
    }
    return !shown;
  }

  /** The filters without the criteria that contradict the rows the file shows. */
  private async _readable(filters: readonly FileFilter[], selected: Selected[][], before: { view: View; selected: Selected[][] } | null): Promise<readonly FileFilter[]> {
    const { pace } = this._sheet.book;
    const wrong = new Set<FileFilter['columns'][number]>();
    await pace.each(filters, async ({ range, columns }, i) => {
      if (!this._hidesIn(range)) return;
      await pace.each(columns, async (column, k) => {
        if (!column.criterion || (await this._hasShown(selected[i][k], range))) return;
        if (before && (before.selected[i][k].unsure || (await this._hasShown(before.selected[i][k], range)))) return;
        wrong.add(column);
        if (selected[i][k].isOwn) this._sheet.add('filter-criteria');
      });
    });
    if (wrong.size === 0) return filters;
    return filters.map((f) => ({ ...f, columns: f.columns.map((c) => (wrong.has(c) ? { ...c, criterion: null } : c)) }));
  }

  /**
   * The sheet with its filters, and with the rows they don't leave out hidden by hand.
   *
   * @param view - What the cells show here
   * @param before - What they show in the file, when that may be something else
   */
  async sheet(given: readonly FileFilter[], view: View, before: View | null): Promise<WorkbookSheet> {
    const { _sheet: sheet, _stored: stored } = this;
    const { pace } = sheet.book;
    let filters = given;
    let selected = await this._columns(view, filters);
    let selectedBefore = before && (await this._columns(before, filters));
    const readable = await this._readable(filters, selected, before && { view: before, selected: selectedBefore! });
    if (readable !== filters) {
      filters = readable;
      selected = await this._columns(view, filters);
      selectedBefore = before && (await this._columns(before, filters));
    }
    /** Rows the file hides for a filter, and rows to hide although the lists have what they show */
    const explained = new Set<number>();
    const more = new Set<number>();
    const out: SheetFilter[] = sheetFilters(stored);
    await pace.each(filters, async ({ range }, i) => {
      // A list that can't be is left out, and what it hides is hidden by hand
      const columns = selected[i].filter((c) => c.values);
      const stay = out.find((f) => sameRange(f.range, range));
      if (stay) stay.columns = columns.map(({ col, values }) => ({ col, values: values! }));
      // Bound: the columns, gone through above
      for (const c of selected[i]) {
        if (c.extended) sheet.add('filter-criteria');
        if (c.tooLong) sheet.add('filters');
      }
      const missing: number[] = [];
      let shows = false;
      const old = selectedBefore && (await this._wentBy(selectedBefore[i], before!, range)) ? selectedBefore[i] : null;
      const { from, to } = this._rowsOf(range);
      for (let row = from; row <= to; row++) {
        // A file can have thousands of tables, each as long as the sheet
        if (pace.step(1 + columns.length)) await pace.pause();
        const isSelected = this._isSelected(columns, row);
        const isListed = isSelected || columns.every((c) => (c.filled.has(row) ? c.rows.has(row) || c.alike.has(row) : c.blank));
        if (this._isHidden(row)) {
          if (!isListed || (isSelected && old && !this._isSelected(old, row))) explained.add(row);
        } else if (!isSelected) {
          if (isListed) more.add(row);
          missing.push(row);
        } else shows = true;
      }
      // A file whose filters weren't applied yet shows all rows, which is no contradiction unless nothing is left
      if (!shows || this._hidesIn(range)) await pace.each(missing, (row) => sheet.add('filter-rows', { row, col: columns[0].col }));
    });
    const next: WorkbookSheet = { ...stored };
    storeSheetFilters(next, out);
    const lines = normalizeLines([...removeLines(this._lines, linesOf(explained)), ...linesOf([...more].sort((a, b) => a - b))]);
    if (lines.length > 0) next.hiddenRows = lines;
    else delete next.hiddenRows;
    return next;
  }
}

/** Cells as `HeadlessWorkbook` computed them. */
const viewOf = (book: HeadlessWorkbook, id: string, unknown: ReadonlySet<string> = new Set()): View => ({ ...book.shownCells(id), unknown });

/** The workbook computed with its formulas, or null when that is more than its share. */
async function computed(workbook: Workbook, functions: Iterable<string>, sheet: SheetReading): Promise<HeadlessWorkbook | null> {
  const { pace } = sheet.book;
  // Those of the host give a value of the file (`computedView()`)
  const own = Object.fromEntries([...functions].map((name) => [name, () => { throw new Error(UNKNOWN); }]));
  try {
    return await compute(workbook, { functions: own }, pace, SHARE);
  } catch (error) {
    if (overLimit(error, pace) || (error instanceof XlsxError && error.limit?.name === 'memory')) return null;
    throw error;
  }
}
const UNKNOWN = '#BUSY!';

/** Computed cells, and for what needs a function only the host has, the file's. */
async function computedView(book: HeadlessWorkbook, before: View, { sheet, filters }: Waiting): Promise<View> {
  const view = viewOf(book, sheet.out.id);
  const unknown = new Set<string>();
  const replaced = new Map<string, CellData>();
  const index = new RangeIndex(filters.map((f) => f.range));
  await sheet.book.pace.each(view.cells, ([key, cell]) => {
    const { row, col } = parseKey(key);
    if (cell.displayValue !== UNKNOWN || index.at(row, col) < 0) return;
    const known = before.cells.get(key);
    sheet.budget.spend(COST.item);
    if (known) replaced.set(key, known);
    else unknown.add(key);
  });
  if (replaced.size + unknown.size === 0) return view;
  const cells: GridData = new Map(view.cells);
  await sheet.book.pace.each(replaced, ([key, cell]) => void cells.set(key, cell));
  await sheet.book.pace.each(unknown, (key) => void cells.delete(key));
  return { cells, unknown, value: (key) => (replaced.has(key) ? before : view).value(key), text: (key, cell) => (replaced.has(key) ? before : view).text(key, cell) };
}

/**
 * Applies the filters of the file to the workbook that was read and checked.
 *
 * @param restored - Sheets that are what they were when they were written, their filters too
 */
export async function applyFilters(workbook: Workbook, sheets: readonly SheetReading[], restored: ReadonlySet<SheetReading>, functions: Iterable<string>): Promise<Workbook> {
  const of = sheets.flatMap((sheet, i) => {
    const filtered = waiting.get(sheet);
    return filtered && !restored.has(sheet) ? [{ ...filtered, stored: workbook.sheets[i], at: i }] : [];
  });
  if (of.length === 0) return workbook;
  const { pace } = sheets[0].book;
  const out = [...workbook.sheets];
  // The filters aren't applied yet: a formula that leaves out what they hide has all rows
  const plain = (sheet: WorkbookSheet, cells: WorkbookSheet['cells']): WorkbookSheet => ({ ...sheet, filter: undefined, tableFilters: undefined, hiddenRows: undefined, cells });
  await pace.budget.lend(async () => {
    const files = [] as Array<Awaited<ReturnType<typeof fileCells>>>;
    await pace.each(of, async (w) => void files.push(await fileCells(w, w.stored)));
    const needed = of.some(({ sheet }, i) => files[i].formulas || sheet.spills);
    const all = needed ? await computed({ ...workbook, sheets: workbook.sheets.map((s) => plain(s, s.cells)) }, functions, sheets[0]) : null;
    // As the file has it: without formulas, so without anything they need
    const file = await compute({ format: 'y11n-workbook', version: 1, sheets: of.map(({ stored: { id, name, rows, cols } }, i) => ({ id, name, rows, cols, cells: files[i].cells })) }, {}, pace);
    await pace.pause();
    await pace.each(of, async (w, i) => {
      const { sheet, filters, stored, at } = w;
      const before = viewOf(file, stored.id, files[i].unknown);
      const hasFormulas = files[i].formulas || sheet.spills;
      if (hasFormulas && !all) sheet.add('filter-values', { count: filters.reduce((n, f) => n + f.columns.length, 0) });
      const view = hasFormulas && all ? await computedView(all, before, w) : before;
      out[at] = await new Filtering(sheet, stored).sheet(filters, view, view === before ? null : before);
    });
  });
  return { ...workbook, sheets: out, version: requiredVersion(out) };
}
