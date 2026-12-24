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
 * A criterion that can't have hidden the rows the file hides, by the file's
 * own values, goes by the rows, like those that can't be read: one that
 * selects none of the rows shown, or a list that has numbers in another form
 * than here (`1.000,5`) and not the ones shown.
 */
import { type SelectionRange, type SheetTable, cellKey, parseKey } from '../../types.js';
import { localArrayItemText } from '../../engine/display.js';
import { arrayScalars, filterCellMatches } from '../../engine/filter.js';
import type { HeadlessWorkbook, ShownCells } from '../../engine/headless.js';
import { type SheetFilter, sheetFilters, storeSheetFilters } from '../../engine/sheet-filters.js';
import { type Workbook, type WorkbookSheet, requiredVersion } from '../../engine/workbook.js';
import { sameRange } from '../../objects/collection.js';
import { RangeIndex } from '../../objects/range-index.js';
import { headerAndData } from '../../tables/table.js';
import { type LineRange, hasLine, linesOf, normalizeLines, removeLines } from '../../utils/line-ranges.js';
import { COST, WORK } from '../budget.js';
import { compute } from '../computing.js';
import { XlsxError } from '../errors.js';
import type { Pace } from '../pace.js';
import { type Criterion, readCriterion } from './criteria.js';
import { DAYS_1904 } from './days.js';
import { type SheetPart, type SheetReading, parseRange } from './sheet.js';
import { type XmlNode, children, indexAttr, onceFor } from './xml.js';

/** How much of the time and the work of reading a file may go into computing it for its filters: nobody else gets a turn in it */
const SHARE = 0.1;

interface Column {
  col: number;
  node: XmlNode;
  /** Made once all cells are read: what a number means depends on them. Null: the rows the file shows tell */
  criterion: Criterion | null;
}
interface FileFilter {
  range: SelectionRange;
  columns: Map<number, Column>;
  table?: SheetTable;
}

/** An `<autoFilter>`, of a worksheet or a table. */
async function readFilter(node: XmlNode, sheet: SheetReading, table?: SheetTable): Promise<void> {
  const given = parseRange(node.attrs.ref);
  const range = table ? headerAndData(table) : given;
  if (!range) return;
  const columns: FileFilter['columns'] = new Map();
  await sheet.book.pace.each(children(node, 'filterColumn'), (column) => {
    const col = (given ?? range).start.col + (indexAttr(column.attrs.colId) ?? 0);
    const criteria = column.children.find((c) => c.name !== 'extLst');
    if (!criteria || col < range.start.col || col > range.end.col || columns.has(col)) return;
    // Each entry is taken apart, and kept as a text and to compare with
    sheet.budget.work(5 * criteria.children.length);
    sheet.budget.spend(COST.item + 3 * criteria.children.length * COST.text);
    columns.set(col, { col, node: criteria, criterion: null });
  });
  sheet.claim(range);
  foundFor(sheet).filters.push({ range, columns, table });
}
/** The filters of each sheet; from `FILTER.finish` on those that can be */
const foundFor = onceFor((_: SheetReading) => ({ filters: [] as FileFilter[] }));

/** Called for every table. */
export async function noteTableFilter(sheet: SheetReading, node: XmlNode | undefined, table: SheetTable): Promise<void> {
  if (node) await readFilter(node, sheet, table);
}

/** The filters that can be: on the sheet, and with no cell in two of them. */
function kept(sheet: SheetReading): FileFilter[] {
  // Once over them: one of the sheet, and one for each table
  const inside = foundFor(sheet).filters.flatMap((filter) => {
    const range = sheet.clip(filter.range);
    if (range && [...filter.columns.keys()].every((col) => col <= range.end.col)) return [{ ...filter, range }];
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
    if (!foundFor(sheet).filters.some((f) => !f.table)) await readFilter(node, sheet);
  },

  /** Where the filters are. What they select waits for `applyFilters()`. */
  async finish(sheet) {
    const filters = (foundFor(sheet).filters = kept(sheet));
    await sheet.book.pace.each(filters, async ({ range: { start, end }, columns }) => {
      await sheet.book.pace.each(columns.values(), (column) => {
        const { col } = column;
        const days = sheet.days.anyIn([{ start: { row: start.row + 1, col }, end: { row: Math.max(end.row, start.row + 1), col } }]);
        column.criterion = readCriterion(column.node, days ? DAYS_1904 : 0);
        if (!column.criterion?.isList) sheet.add('filter-criteria');
      });
    });
    storeSheetFilters(sheet.out, filters.map(({ range, table }) => ({ table: table?.id ?? null, range, columns: [] })));
  },
};

/** Cells to filter by, computed here or as the file has them: each column's by their rows, and what they show, if anybody knows. */
interface View {
  cells: ReadonlyMap<Column, Map<number, string>>;
  get: ShownCells['get'];
}

/** The cells in filtered columns, below the headings, in one pass: no two filters share one. */
async function cellsOf(filters: readonly FileFilter[], pace: Pace, ...keys: Array<Iterable<string>>): Promise<View['cells']> {
  const index = new RangeIndex(filters.map((f) => f.range));
  const out = new Map<Column, Map<number, string>>();
  await pace.each(keys, (some) =>
    pace.each(some, (key) => {
      const { row, col } = parseKey(key);
      const filter = filters[index.at(row, col)] as FileFilter | undefined;
      const column = filter?.columns.get(col);
      if (!column || row === filter!.range.start.row) return;
      pace.budget.spend(2 * COST.item);
      if (!out.has(column)) out.set(column, new Map());
      out.get(column)!.set(row, key);
    }, WORK.cell)
  );
  return out;
}

/** The filtered columns of a sheet as the file has them: formulas are the values it has for them, or nothing where there are none. */
async function fileView({ values, book: { pace } }: SheetReading, { id, name, rows, cols, cells: stored }: WorkbookSheet, filters: readonly FileFilter[]): Promise<View & { hasFormulas: boolean }> {
  const known: WorkbookSheet['cells'] = {};
  let hasFormulas = false;
  // What a formula puts in cells that aren't stored has a value only
  const cells = await cellsOf(filters, pace, Object.keys(stored), values.keys());
  await pace.each(cells.values(), async (column) => {
    const formulas: string[] = [];
    /** As programs that don't calculate write them: nothing is known of them */
    let areZeros = true;
    await pace.each(column, ([row, key]) => {
      const value = values.get(key);
      const raw = value ?? stored[key].rawValue;
      if (raw === '') column.delete(row);
      else if (value === undefined && !raw.startsWith('=')) known[key] = stored[key];
      else {
        formulas.push(key);
        areZeros &&= value === '0';
        hasFormulas = true;
      }
    });
    if (areZeros) return;
    await pace.each(formulas, (key) => {
      const rawValue = values.get(key);
      if (rawValue !== undefined) known[key] = { ...stored[key], rawValue };
    });
  });
  const { get } = (await compute({ format: 'y11n-workbook', version: 1, sheets: [{ id, name, rows, cols, cells: known }] }, {}, pace)).shownCells(id);
  return { cells, get, hasFormulas };
}

/** What the functions of the host give, whose values are those of the file */
const UNKNOWN = '#BUSY!';

/** The workbook computed with its formulas, or null when that is more than its share. */
async function computed(workbook: Workbook, functions: Iterable<string>, pace: Pace): Promise<HeadlessWorkbook | null> {
  const own = Object.fromEntries([...functions].map((name) => [name, () => { throw new Error(UNKNOWN); }]));
  // The filters aren't applied yet: a formula that leaves out what they hide has all rows
  const sheets = workbook.sheets.map((sheet) => ({ ...sheet, filter: undefined, tableFilters: undefined, hiddenRows: undefined }));
  const { budget } = pace;
  const { left } = budget;
  try {
    return await compute({ ...workbook, sheets }, { functions: own }, pace, SHARE);
  } catch (error) {
    // Nothing of it is kept
    budget.release(left - budget.left);
    if (error instanceof XlsxError) return null;
    throw error;
  }
}

/** What a column of a filter selects. */
interface Selected {
  col: number;
  /** Rows whose cells show something, or nobody knows */
  filled: Set<number>;
  rows: Set<number>;
  blank: boolean;
  /** For the grid's filter; undefined when there is no list that says it */
  texts?: Set<string>;
  /** It can be what the file has shown the rows by */
  isLikely: boolean;
}

const isSelected = (columns: readonly Selected[], row: number): boolean => columns.every((c) => (c.filled.has(row) ? c.rows.has(row) : c.blank));

/**
 * A sheet with its filters, and with the rows they don't leave out hidden by hand.
 *
 * @param view - What the cells show here
 * @param before - What they show in the file, when that may be something else
 */
async function filtered(sheet: SheetReading, stored: WorkbookSheet, filters: readonly FileFilter[], view: View, before: View | null): Promise<WorkbookSheet> {
  const { pace, limits } = sheet.book;
  const lines: readonly LineRange[] = stored.hiddenRows ?? [];
  const isHidden = (row: number): boolean => hasLine(lines, row);

  /** What a column selects. `trusting`: also what nobody knows, instead of what the file shows of it */
  const select = async (from: View, { start, end }: SelectionRange, column: Column, trusting = false): Promise<Selected> => {
    const { col, criterion } = column;
    const cells = [...(from.cells.get(column) ?? [])];
    const out: Selected = { col, filled: new Set(), rows: new Set(), blank: false, isLikely: false };
    // Lists are in the order of the rows
    if (pace.step(5 * cells.length)) await pace.pause();
    cells.sort(([a], [b]) => a - b);
    const numbers: number[] = [];
    if (criterion?.ofNumbers) {
      await pace.each(cells, ([, key]) => {
        const value = from.get(key)?.value;
        if (typeof value === 'number') numbers.push(value);
      });
      if (pace.step(10 * numbers.length)) await pace.pause();
    }
    const test = criterion?.test(numbers);
    const texts = new Set(criterion?.values);
    /** Entries of the list that nothing shows */
    const unmatched = new Set(texts);
    let isUnsure = false;
    /** Rows the file shows and this doesn't, and those with a formatted number */
    let isLeft = false;
    let isNumberLeft = false;
    await pace.each(cells, async ([row, key]) => {
      const shown = from.get(key);
      if (shown && pace.step(WORK.cell + shown.steps)) await pace.pause();
      const text = shown?.text();
      if (text === '') return;
      out.filled.add(row);
      const isShown = !isHidden(row);
      if (!shown || text === undefined) {
        isUnsure = true;
        if (isShown || trusting) out.rows.add(row);
      } else {
        const { value, cell } = shown;
        const items = cell.array && arrayScalars(cell.array).map((item) => localArrayItemText(item, null));
        if (test ? test({ value, text, items }) : isShown) {
          out.rows.add(row);
          unmatched.delete(text);
          (items ?? [text]).forEach((item) => {
            if (!texts.has(item)) pace.budget.spend(COST.item + 2 * item.length);
            texts.add(item);
          });
        } else if (isShown) {
          isLeft = true;
          isNumberLeft ||= typeof value === 'number' && !!cell.format?.numberFormat;
        }
      }
      if (isShown && out.rows.has(row)) out.isLikely = true;
    });
    let showsBlank = false;
    if (!criterion || !out.isLikely) {
      for (let row = start.row + 1; row <= end.row && !showsBlank; row++) {
        if (pace.step()) await pace.pause();
        showsBlank = !out.filled.has(row) && !isHidden(row);
      }
    }
    out.blank = criterion ? criterion.blank : showsBlank;
    out.isLikely = (out.isLikely || (showsBlank ? out.blank : !isLeft)) && !(isNumberLeft && unmatched.size > 0);
    if (out.blank) texts.add('');
    // Of formulas nobody knows the values of, a list is all there is to say
    if (!isUnsure || criterion?.isList) out.texts = texts;
    return out;
  };
  /** Rows the file hides for a filter, of which several can be beside each other, and rows to hide although the lists have what they show */
  const explained = new Set<number>();
  const more = new Set<number>();
  const out: SheetFilter[] = sheetFilters(stored);
  await pace.each(filters, async ({ range, columns: given }) => {
    const { start, end } = range;
    // Bound: the lines, once for a filter
    const hides = lines.some(([from, to]) => from <= end.row && to > start.row);
    const stay = out.find((f) => sameRange(f.range, range));
    if (stay) stay.columns = [];
    const inFile: Selected[] = [];
    const columns: Selected[] = [];
    await pace.each(given.values(), async (column) => {
      const old = () => select(before ?? view, range, column, before !== null);
      let selected = await old();
      if (hides && !selected.isLikely) {
        if (column.criterion?.isList) sheet.add('filter-criteria');
        column.criterion = null;
        selected = await old();
      }
      const asInFile = selected;
      if (before) selected = await select(view, range, column);
      if (!selected.texts) return;
      const values = [...selected.texts];
      // A list that can't be is left out, and what it hides is hidden by hand
      if (values.length > limits.cellsPerSheet || values.some((v) => v.length > limits.rawValueLength)) sheet.add('filters');
      else {
        columns.push(selected);
        inFile.push(asInFile);
        stay?.columns.push({ col: column.col, values });
      }
    });
    const missing: number[] = [];
    let shows = false;
    for (let row = start.row + 1; row <= Math.min(end.row, stored.rows - 1); row++) {
      // A file can have thousands of tables, each as long as the sheet
      if (pace.step(1 + columns.length)) await pace.pause();
      const selects = isSelected(columns, row);
      // Two numbers can look the same, and only one be selected: then the list has both
      const isListed = selects || columns.every((c) => {
        const shown = view.get(cellKey(row, c.col));
        if (!shown || !c.filled.has(row)) return isSelected([c], row);
        pace.step(shown.steps);
        return filterCellMatches(shown.cell, c.texts!, shown.text());
      });
      if (isHidden(row)) {
        if (!isListed || (selects && !isSelected(inFile, row))) explained.add(row);
      } else if (selects) shows = true;
      else {
        if (isListed) more.add(row);
        missing.push(row);
      }
    }
    // A file whose filters weren't applied yet shows all rows, which is no contradiction unless nothing is left
    if (!shows || hides) await pace.each(missing, (row) => sheet.add('filter-rows', { row, col: columns[0].col }));
  });
  const next: WorkbookSheet = { ...stored };
  storeSheetFilters(next, out);
  const left = normalizeLines([...removeLines(lines, linesOf(explained)), ...linesOf(more)]);
  if (left.length > 0) next.hiddenRows = left;
  else delete next.hiddenRows;
  return next;
}

/**
 * Applies the filters of the file to the workbook that was read and checked.
 *
 * @param restored - Sheets that are what they were when they were written, their filters too
 */
export async function applyFilters(workbook: Workbook, sheets: readonly SheetReading[], restored: ReadonlySet<SheetReading>, functions: Iterable<string>, pace: Pace): Promise<Workbook> {
  const out = [...workbook.sheets];
  let all: HeadlessWorkbook | null | undefined;
  await pace.budget.lend(() =>
    pace.each(sheets, async (sheet, i) => {
      const { filters } = foundFor(sheet);
      const count = filters.reduce((n, f) => n + f.columns.size, 0);
      if (count === 0 || restored.has(sheet)) return;
      const file = await fileView(sheet, out[i], filters);
      let book: HeadlessWorkbook | null = null;
      if (file.hasFormulas || sheet.spills) {
        all = book = all === undefined ? await computed(workbook, functions, pace) : all;
        if (!book) sheet.add('filter-values', { count });
      }
      await pace.pause();
      const here = book?.shownCells(out[i].id);
      const view: View = here ? {
        cells: await cellsOf(filters, pace, here.keys),
        get: (key) => {
          const shown = here.get(key);
          return shown?.cell.displayValue === UNKNOWN ? file.get(key) : shown;
        },
      } : file;
      out[i] = await filtered(sheet, out[i], filters, view, here ? file : null);
    })
  );
  return { ...workbook, sheets: out, version: requiredVersion(out) };
}
