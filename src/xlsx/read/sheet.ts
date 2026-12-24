/** What the parts of a file are read into: the workbook as a whole, and one sheet of it. */
import type { WorkbookLimits, WorkbookSheet } from '../../engine/workbook.js';
import { type CellFormat, type SelectionRange, type WorkbookCell, colToLetter } from '../../types.js';
import { MAX_COLS, MAX_FORMULA_LENGTH, MAX_ROWS } from '../../engine/parser.js';
import { literalFor } from '../../utils/literal.js';
import type { Report, ReportPlace, XlsxReportCode } from '../report.js';
import type { Pace } from '../pace.js';
import type { SheetMemo } from '../memo.js';
import { tooLarge } from '../errors.js';
import { type PackageReader, type Relation, relationById } from './package.js';
import type { CellStyle, StyleReader } from './styles.js';
import type { SharedText } from './strings.js';
import type { BookNames } from './names.js';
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
  /** What the workbook itself is related to: caches of slicers, the people who wrote comments */
  readonly relations: readonly Relation[];
  /** Names of the tables read so far, folded */
  readonly tableNames: Set<string>;
  /** Names of those that are in the file but not here, folded */
  readonly goneTables: Set<string>;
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

const DEFAULT_ROWS = 100;
const DEFAULT_COLS = 26;

export class SheetReading {
  /** What is read so far. `rows` and `cols` are set at the end. */
  readonly out: WorkbookSheet;
  /** Rows hidden in the file, by hand or by a filter: it doesn't say which */
  readonly hiddenRows = new Set<number>();
  /** Those of them a filter hides */
  readonly filteredRows = new Set<number>();
  /** Whether to remember the values the file has for formulas: filters go by them */
  keepsValues = false;
  readonly values = new Map<string, string>();
  /** The tables here, as cells ask for them */
  tableAt: (row: number, col: number) => string | undefined = () => undefined;
  /** The text of parts related to this one, in the order they were read, for `SheetMemo.hash` */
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
  }

  get name(): string {
    return this.out.name;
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

  /** Store a cell; when there are too many, those that only have a format make room. */
  store(row: number, col: number, rawValue: string, style: CellStyle, format: CellFormat | null = style.format ?? null): void {
    const blank = rawValue === '';
    if (blank && !format && !style.unlocked) return;
    const { limits } = this.book;
    if (row >= limits.rows || col >= limits.cols) throw tooLarge(`cell ${colToLetter(col)}${row + 1} of "${this.name}"`);
    if (this._stored >= limits.cellsPerSheet || this.book.cells >= limits.cells) {
      if (blank) return this.add('blank-cells', { row, col });
      const least = this._blanks.pop();
      if (least === undefined) throw tooLarge(`more than ${Math.min(limits.cellsPerSheet, limits.cells)} cells`);
      delete this.out.cells[least];
      const [r, c] = least.split(':').map(Number);
      this.add('blank-cells', { row: r, col: c });
      this._stored--;
      this.book.cells--;
    }
    const cell: WorkbookCell = { rawValue };
    if (format) cell.format = format;
    if (style.unlocked) cell.unlocked = true;
    const key = `${row}:${col}`;
    this.out.cells[key] = cell;
    if (blank) this._blanks.push(key);
    this._stored++;
    this.book.cells++;
    this.uses(row, col);
  }

  /** Text as a cell stores it, cut when it is too long. */
  literal(text: string, place: ReportPlace): string {
    const { rawValueLength } = this.book.limits;
    const raw = literalFor(text, 'text');
    const max = raw === text ? rawValueLength : Math.min(rawValueLength, MAX_FORMULA_LENGTH);
    if (raw.length <= max) return raw;
    this.add('long-text', place);
    let cut = text.slice(0, max);
    for (let over = raw.length - max; literalFor(cut, 'text').length > max; over = literalFor(cut, 'text').length - max) cut = cut.slice(0, Math.max(0, cut.length - Math.max(over, 1)));
    return literalFor(cut, 'text');
  }

  /**
   * A formula of the file as the grid has it, or null when its value has to
   * do. What is wrong with it is reported.
   */
  formula(text: string, as: 'plain' | 'array' | 'cell', place: ReportPlace = {}): string | null {
    const { names, unknownFunctions } = this.book;
    const table = place.row === undefined ? undefined : this.tableAt(place.row, place.col!);
    const read = names.read(text, { sheet: this.fileName, as, table });
    if (read.formula === null) {
      this.add(read.reason === 'external' ? 'external-links' : 'unsupported-formulas', place);
      return null;
    }
    if (read.unknown.length > 0) {
      read.unknown.forEach((name, i) => this.add('unknown-functions', { ...place, name, count: i === 0 ? 1 : 0 }));
      if (unknownFunctions === 'values') return null;
    }
    if (read.formula.length > this.book.limits.formulaLength) {
      this.add('unsupported-formulas', place);
      return null;
    }
    return read.formula;
  }

  /** The size the grid gets: what it had when it was written, or room for what is there. */
  size(): { rows: number; cols: number } {
    const { memo, book } = this;
    const fit = (known: unknown, used: number, least: number, max: number) => {
      const size = Number.isInteger(known) ? (known as number) : Math.max(used, least);
      return Math.min(Math.max(size, used, 1), max);
    };
    return { rows: fit(memo?.rows, this.rows, DEFAULT_ROWS, book.limits.rows), cols: fit(memo?.cols, this.cols, DEFAULT_COLS, book.limits.cols) };
  }
}

/** Add to what a part found on a sheet: an element can be there over and over. */
export function collect<T>(found: WeakMap<SheetReading, T[]>, sheet: SheetReading, items: readonly T[]): void {
  const list = found.get(sheet) ?? [];
  found.set(sheet, list);
  for (const item of items) list.push(item);
}

const CELL = /^\$?([A-Za-z]{1,3})\$?([1-9][0-9]{0,6})$/;

/** `B2` as row and column from 0, or null. */
export function parseCell(ref: string | undefined): { row: number; col: number } | null {
  const m = ref === undefined ? null : CELL.exec(ref);
  if (!m) return null;
  let col = 0;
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

/** The ranges of a list of references separated by spaces (`sqref`). */
export function parseRanges(sqref: string | undefined): SelectionRange[] {
  return (sqref ?? '').split(/\s+/).flatMap((ref) => parseRange(ref) ?? []);
}
