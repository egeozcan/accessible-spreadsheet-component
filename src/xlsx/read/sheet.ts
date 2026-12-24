/** What the parts of a file are read into: the workbook as a whole, and one sheet of it. */
import type { WorkbookLimits, WorkbookSheet } from '../../engine/workbook.js';
import { type SelectionRange, type WorkbookCell, colToLetter } from '../../types.js';
import { MAX_COLS, MAX_ROWS, MAX_STORED_FORMULA_LENGTH } from '../../engine/parser.js';
import { literalFor } from '../../utils/literal.js';
import type { Report, ReportPlace, XlsxReportCode } from '../report.js';
import type { Pace } from '../pace.js';
import type { SheetMemo } from '../memo.js';
import { tooLarge } from '../errors.js';
import { type Budget, COST, WORK } from '../budget.js';
import { type PackageReader, type Relation, relationById } from './package.js';
import type { CellStyle, StyleReader } from './styles.js';
import type { Literal, SharedText } from './strings.js';
import { DayCells, hasDayNumber } from './days.js';
import type { ReadFormula } from './formulas.js';
import type { BookNames } from './names.js';
import type { PivotPlaces } from './pivot-tables.js';
import type { XmlAttributes, XmlNode } from './xml.js';

export interface BookReading {
  readonly pkg: PackageReader;
  readonly report: Report;
  readonly pace: Pace;
  readonly limits: WorkbookLimits;
  readonly styles: StyleReader;
  readonly strings: readonly SharedText[];
  /** Read after the tables of all sheets, before any cell */
  names: BookNames;
  /** Days are counted from 1904 */
  readonly date1904: boolean;
  /** Values of `cm` that mark dynamic array formulas */
  readonly dynamic: ReadonlySet<number>;
  /** What to put where a formula uses functions there are none of */
  readonly unknownFunctions: 'keep' | 'values';
  /** Who wrote a note that has no author, in the reader's language */
  readonly noAuthor: string;
  /** What the workbook itself is related to: caches of slicers, the people who wrote comments */
  readonly relations: readonly Relation[];
  /** Names of the tables read so far, folded */
  readonly tableNames: Set<string>;
  /** Names of those that are in the file but not here, folded */
  readonly goneTables: Set<string>;
  /** Ids of the tables by their numbers in the file, if it is one of ours */
  readonly tableIds: readonly unknown[];
  /** The pivot tables of the file, which are values here */
  readonly pivotTables: PivotPlaces;
  /** Pivot tables that were given a name so far */
  pivots: number;
  /** Cells read so far, in all sheets */
  cells: number;
}

/** What deals with some of what a worksheet has. Every feature is one of these (`parts.ts`). */
export interface SheetPart {
  /** Children of `<worksheet>` it reads */
  readonly elements?: readonly string[];
  /** Extensions it reads, by their address */
  readonly extensions?: readonly string[];
  /** Kinds of related parts it reads itself */
  readonly relations?: readonly string[];
  /** Before the worksheet itself is read */
  prepare?(sheet: SheetReading): void | Promise<void>;
  /** One of `elements` or, with its address, `extensions` */
  read?(node: XmlNode, sheet: SheetReading, extension?: string): void | Promise<void>;
  /** The attributes of a row, before its cells */
  readRow?(row: number, attrs: XmlAttributes, sheet: SheetReading): void;
  /** When all of the worksheet is read */
  finish?(sheet: SheetReading): void | Promise<void>;
}

const NOT_READ = { external: 'external-links', pivot: 'pivot-formulas', unsupported: 'unsupported-formulas' } as const;
const DEFAULT_ROWS = 100;
const DEFAULT_COLS = 26;

export class SheetReading {
  /** What is read so far. `rows` and `cols` are set at the end. */
  readonly out: WorkbookSheet;
  /** Rows hidden in the file, by hand or by a filter: it doesn't say which */
  readonly hiddenRows = new Set<number>();
  /** Whether to remember the values the file has for formulas: filters may need them (`filter.ts`), the sheet's own and those of tables */
  keepsValues = false;
  /** A formula fills more cells than its own */
  spills = false;
  readonly values = new Map<string, string>();
  /** In a file that counts days from 1904 */
  readonly days: DayCells;
  /** The tables here, as cells ask for them */
  tableAt: (row: number, col: number) => string | undefined = () => undefined;
  /** The text of parts related to this one, in the order they were read, for the hash of `keepDetails` */
  readonly related: string[] = [];
  rows = 0;
  cols = 0;
  private readonly _blanks: string[] = [];
  private _stored = 0;

  constructor(
    readonly book: BookReading,
    /** What the file calls it */
    readonly fileName: string,
    readonly path: string,
    readonly relations: readonly Relation[],
    readonly memo: SheetMemo | undefined,
    id: string,
    name: string
  ) {
    this.out = { id, name, rows: 0, cols: 0, cells: {} };
    this.days = new DayCells(this.budget);
  }

  get name(): string {
    return this.out.name;
  }

  /** For what is kept of it, unless a limit says how much that can be. */
  get budget(): Budget {
    return this.book.pace.budget;
  }

  add(code: XlsxReportCode, place?: ReportPlace): void {
    this.book.report.add(code, this.name, place);
  }

  /** Report something about a range by its first column. */
  addRange(code: XlsxReportCode, range: SelectionRange | null): void {
    if (!range) return this.add(code);
    this.add(code, { row: range.start.row, col: range.start.col });
  }

  relation(id: string | undefined): Relation | undefined {
    return relationById(this.relations, id);
  }

  /** The sheet has to be this large at least. */
  uses(row: number, col: number): void {
    if (row >= this.rows) this.rows = row + 1;
    if (col >= this.cols) this.cols = col + 1;
  }

  /** Room for a range, unless it is whole columns or rows: those are cut to the size there is (`clip`). */
  claim({ start, end }: SelectionRange): void {
    const { rows, cols } = this.book.limits;
    this.uses(end.row < Math.min(rows, MAX_ROWS) - 1 ? end.row : Math.min(start.row, rows - 1), end.col < Math.min(cols, MAX_COLS) - 1 ? end.col : Math.min(start.col, cols - 1));
  }

  /** The part of a range that is on the sheet, once its size is known (`finish`); null when none is. */
  clip({ start, end }: SelectionRange): SelectionRange | null {
    const { rows, cols } = this.size();
    if (start.row >= rows || start.col >= cols) return null;
    return { start, end: { row: Math.min(end.row, rows - 1), col: Math.min(end.col, cols - 1) } };
  }

  /** The ranges of a list of references separated by spaces (`sqref`), with room for them. */
  async ranges(sqref: string | undefined): Promise<SelectionRange[]> {
    const { pace } = this.book;
    const out: SelectionRange[] = [];
    await pace.each(
      (sqref ?? '').matchAll(/\S+/g),
      ([ref]) => {
        const range = ref.length > 50 ? null : parseRange(ref);
        if (!range) return;
        pace.budget.spend(COST.range);
        this.claim(range);
        out.push(range);
      },
      5
    );
    return out;
  }

  /** The parts of ranges that are on the sheet. */
  async clipAll(ranges: readonly SelectionRange[]): Promise<SelectionRange[]> {
    const out: SelectionRange[] = [];
    await this.book.pace.each(ranges, (range) => {
      const inside = this.clip(range);
      if (inside) out.push(inside);
    });
    return out;
  }

  /** Store a cell; when there are too many, those that only have a format make room. */
  store(row: number, col: number, rawValue: string, style: CellStyle): void {
    const { format } = style;
    const blank = rawValue === '';
    if (blank && !format && !style.unlocked) return;
    const { limits } = this.book;
    // Bound: two
    for (const [name, at] of [['rows', row], ['cols', col]] as const) if (at >= limits[name]) throw tooLarge(`cell ${colToLetter(col)}${row + 1} of "${this.name}"`, { name, most: limits[name] });
    if (this._stored >= limits.cellsPerSheet || this.book.cells >= limits.cells) {
      if (blank) return this.add('blank-cells', { row, col });
      const least = this._blanks.pop();
      if (least === undefined) {
        const name = this._stored >= limits.cellsPerSheet ? 'cellsPerSheet' : 'cells';
        throw tooLarge(`more than ${limits[name]} cells at ${colToLetter(col)}${row + 1} of "${this.name}"`, { name, most: limits[name] });
      }
      delete this.out.cells[least];
      const [r, c] = least.split(':').map(Number);
      this.add('blank-cells', { row: r, col: c });
      this._stored--;
      this.book.cells--;
    }
    const key = `${row}:${col}`;
    // The same one can be there over and over
    if (!(key in this.out.cells)) this.budget.spend(COST.cell);
    const cell: WorkbookCell = { rawValue };
    if (format) cell.format = format;
    if (style.unlocked) cell.unlocked = true;
    this.out.cells[key] = cell;
    if (blank) this._blanks.push(key);
    this._stored++;
    this.book.cells++;
    this.uses(row, col);
  }

  /** Text as a cell stores it, cut when it is too long. `more`: characters it has that were not read. */
  literal(text: string | SharedText, place: ReportPlace, more = 0): string {
    const { raw, cut } = typeof text === 'string' ? this._literalOf(text) : (text.literal ??= this._literalOf(text.text));
    const characters = cut + (typeof text === 'string' ? more : text.more);
    if (characters > 0) this.add('long-text', { ...place, characters });
    return raw;
  }

  /**
   * Text that reads as something else (`=A1`, `007`) is stored as a formula
   * (`="=A1"`), where one with many quotes can get too long.
   */
  private _literalOf(text: string): Literal {
    const { rawValueLength, formulaLength } = this.book.limits;
    const raw = literalFor(text, 'text');
    const max = raw === text ? rawValueLength : Math.min(formulaLength, MAX_STORED_FORMULA_LENGTH);
    if (raw.length <= max) return { raw, cut: 0 };
    let end = 0;
    // Bound: the length of a formula. `=""` around it, and each quote in it twice
    if (raw === text) end = max;
    else for (let left = max - 3; end < text.length && (left -= text[end] === '"' ? 2 : 1) >= 0; ) end++;
    // Two halves of one character stay together
    if (/[\ud800-\udbff]/.test(text[end - 1] ?? '')) end--;
    return { raw: literalFor(text.slice(0, end), 'text'), cut: text.length - end };
  }

  /** A formula of the file as the grid has it, or null when its value has to do. */
  formula(text: string, as: 'plain' | 'array' | 'cell', row: number, col: number): string | null {
    return this.accept(this.read(text, as, row, col), { row, col });
  }

  read(text: string, as: 'plain' | 'array' | 'cell', row: number, col: number): ReadFormula {
    return this.book.names.read(text, { sheet: this.fileName, as, table: this.tableAt(row, col) });
  }

  /** What was read, for a cell that has it: null when it can't be used. What is wrong with it is reported. */
  accept(read: ReadFormula, place: ReportPlace): string | null {
    const { unknownFunctions, date1904 } = this.book;
    if (read.formula === null) {
      this.add(NOT_READ[read.reason], place);
      return null;
    }
    if (read.unknown.length > 0) {
      this.budget.work(read.unknown.length);
      read.unknown.forEach((name, i) => this.add('unknown-functions', { ...place, name, count: i === 0 ? 1 : 0 }));
      if (unknownFunctions === 'values') return null;
    }
    if (read.formula.length > this.book.limits.formulaLength) {
      this.add('unsupported-formulas', place);
      return null;
    }
    if (date1904 && hasDayNumber(read.formula)) this.add('date-formulas', place);
    return read.formula;
  }

  /** Keep the text of a related part, where there is a hash to compare it with. */
  relatedText(...xml: string[]): void {
    if (this.memo?.kept) this.related.push(...xml);
  }

  /** Count a formula made from one of another cell. */
  spend(formula: string): string {
    this.budget.work(formula.length * WORK.move);
    this.budget.spend(formula.length);
    return formula;
  }

  /** Count what it takes to move the formulas of a rule to another cell, before it is done. */
  move(...operands: unknown[]): void {
    const length = operands.reduce<number>((sum, operand) => sum + (typeof operand === 'string' ? operand.length : 0), 0);
    this.budget.work(length * WORK.move);
    this.budget.spend(length * COST.copied);
  }

  /** The size the grid gets: room for what is there. */
  size(): { rows: number; cols: number } {
    const { limits } = this.book;
    return { rows: Math.min(Math.max(this.rows, DEFAULT_ROWS), limits.rows), cols: Math.min(Math.max(this.cols, DEFAULT_COLS), limits.cols) };
  }
}

/** Add to what a part found on a sheet: an element can be there over and over. */
export function collect<T>(found: WeakMap<SheetReading, T[]>, sheet: SheetReading, items: readonly T[]): void {
  const list = found.get(sheet) ?? [];
  found.set(sheet, list);
  // Bound: once over what was counted when it was read
  for (const item of items) list.push(item);
}

const CELL = /^\$?([A-Za-z]{1,3})\$?([1-9][0-9]{0,6})$/;

/** `B2` as row and column from 0, or null. */
export function parseCell(ref: string | undefined): { row: number; col: number } | null {
  const m = ref === undefined ? null : CELL.exec(ref);
  if (!m) return null;
  let col = 0;
  // Bound: three letters
  for (let i = 0; i < m[1].length; i++) col = col * 26 + (m[1].charCodeAt(i) & 31);
  const row = Number(m[2]) - 1;
  return row < MAX_ROWS && col <= MAX_COLS ? { row, col: col - 1 } : null;
}

/** `B2:C9` or `B2` as a range, whole columns and rows included, or null. */
export function parseRange(ref: string | undefined): SelectionRange | null {
  const [from, to = from] = (ref ?? '').split(':');
  const start = parseCell(from);
  const end = parseCell(to);
  if (start && end) {
    return {
      start: { row: Math.min(start.row, end.row), col: Math.min(start.col, end.col) },
      end: { row: Math.max(start.row, end.row), col: Math.max(start.col, end.col) },
    };
  }
  const columns = [parseCell(`${from}1`), parseCell(`${to}1`)];
  if (/^\$?[A-Za-z]+$/.test(from) && columns[0] && columns[1]) return { start: { row: 0, col: columns[0].col }, end: { row: MAX_ROWS - 1, col: columns[1].col } };
  const rows = [parseCell(`A${from}`), parseCell(`A${to}`)];
  if (/^\$?[0-9]+$/.test(from) && rows[0] && rows[1]) return { start: { row: rows[0].row, col: 0 }, end: { row: rows[1].row, col: MAX_COLS - 1 } };
  return null;
}
