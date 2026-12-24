/** The cells of a worksheet, `<sheetData>`, both ways. */
import type { RenderedCell } from '../engine/headless.js';
import { type CellFormat, type SelectionRange, type SheetPivot, type WorkbookCell, colToLetter, dateToSerial } from '../types.js';
import { jsonEqual } from '../utils/json.js';
import { literalFor } from '../utils/literal.js';
import { shiftFormulaReferences } from '../utils/references.js';
import { damaged, tooLarge } from './errors.js';
import { type WriteNames, dataTableOf, writeFormula } from './formulas.js';
import type { Pace } from './pace.js';
import { type SheetPart, type SheetReading, parseCell, parseRange } from './reading.js';
import type { Report, ReportPlace, XlsxReportCode } from './report.js';
import { readText } from './strings.js';
import type { StringWriter } from './strings.js';
import type { CellStyle, Issue, StyleWriter } from './styles.js';
import { isRenamedHeader } from './tables.js';
import { type AttributeValues, type XmlAttributes, type XmlReader, attributes, decodeXString, encodeXString, escapeText, indexAttr } from './xml.js';

// ─── Reading ────────────────────────────────────────────

/** The errors every version of Excel has, which the grid has too. */
const ERRORS = new Set(['#DIV/0!', '#N/A', '#NAME?', '#NUM!', '#REF!', '#VALUE!']);
/** Days from 1899-12-30, where we count from, to 1904-01-01, where some files do */
const DAYS_1904 = 1462;
/** Columns array formulas may cover in one sheet, all together: no real one comes near */
const MAX_COVERED = 5_000_000;

interface FormulaElement {
  attrs: XmlAttributes;
  text: string;
}

/** What a cell element has in it. */
interface CellElement {
  attrs: XmlAttributes;
  formula: FormulaElement | null;
  value: string | null;
  /** The text of an `<is>` */
  inline: string | null;
}

class CellReader {
  /** The first cell of each shared formula, by its index */
  private readonly _shared = new Map<string, { row: number; col: number; formula: string | null }>();
  /** By column: down to which row a formula above puts its values, and which one */
  private readonly _covered = new Map<number, { to: number; pivot?: SheetPivot }>();
  private _coveredColumns = 0;
  /** What-if tables, until every cell that may be in front of them is read */
  private readonly _dataTables: Array<{ row: number; col: number; inputs: string; rows: number; cols: number }> = [];
  /** Cells whose values come from a formula elsewhere */
  private readonly _spilled = new Set<string>();

  constructor(
    private readonly _sheet: SheetReading,
    private readonly _parts: readonly SheetPart[]
  ) {}

  async read(reader: XmlReader): Promise<void> {
    const sheet = this._sheet;
    const { pace } = sheet.book;
    const depth = reader.depth;
    let row = -1;
    for (;;) {
      const event = reader.next();
      if (event === 'close' && reader.depth < depth) return this._finishDataTables();
      if (event !== 'open') continue;
      if (reader.name !== 'row') {
        reader.skip();
        continue;
      }
      const given = reader.attrs.r;
      row = given === undefined ? row + 1 : Number(given) - 1;
      if (!parseCell(`A${row + 1}`)) throw damaged(`"${sheet.name}" has a row ${given}`);
      for (const part of this._parts) part.readRow?.(row, reader.attrs, sheet);
      this._readRow(reader, row);
      if (pace.due) await pace.progress(reader.at / reader.source.length);
    }
  }

  private _readRow(reader: XmlReader, row: number): void {
    const depth = reader.depth;
    let col = -1;
    for (;;) {
      const event = reader.next();
      if (event === 'close' && reader.depth < depth) return;
      if (event !== 'open') continue;
      if (reader.name !== 'c') {
        reader.skip();
        continue;
      }
      const { r } = reader.attrs;
      const at = r === undefined ? { row, col: col + 1 } : parseCell(r);
      if (!at || at.row !== row || at.col > 16_383) throw damaged(`"${this._sheet.name}" has a cell ${r ?? ''} in row ${row + 1}`);
      col = at.col;
      this._cell(row, col, this._element(reader, row, col));
    }
  }

  private _element(reader: XmlReader, row: number, col: number): CellElement {
    const depth = reader.depth;
    const cell: CellElement = { attrs: reader.attrs, formula: null, value: null, inline: null };
    let into: 'f' | 'v' | null = null;
    for (;;) {
      const event = reader.next();
      if (event === 'open') {
        into = null;
        if (reader.name === 'f') {
          into = 'f';
          cell.formula = { attrs: reader.attrs, text: '' };
        } else if (reader.name === 'v') {
          into = 'v';
          cell.value = '';
        } else if (reader.name === 'is') {
          const { text, rich } = readText(reader);
          cell.inline = text;
          if (rich) this._sheet.add('rich-text', { row, col });
        } else reader.skip();
      } else if (event === 'text') {
        if (into === 'f') cell.formula!.text += reader.text;
        else if (into === 'v') cell.value += reader.text;
      } else {
        into = null;
        if (reader.depth < depth) return cell;
      }
    }
  }

  private _cell(row: number, col: number, cell: CellElement): void {
    const sheet = this._sheet;
    const place = { row, col };
    const { attrs, formula } = cell;
    const style = sheet.book.styles.cell(indexAttr(attrs.s));
    for (const issue of style.issues) sheet.add(issue.code, { ...place, name: issue.name });
    if (attrs.vm !== undefined && attrs.t !== 'e') sheet.add('rich-values', place);
    const covered = this._covered.get(col);
    if (covered && row <= covered.to && !(formula && formula.attrs.t !== 'shared' && formula.text)) {
      // A value the formula above puts here; how it looks is the cell's own, unless the pivot table says so
      if (cell.value !== null) this._spilled.add(`${row}:${col}`);
      if (sheet.keepsValues) sheet.values.set(`${row}:${col}`, this._value(cell, style, place));
      return sheet.store(row, col, '', style, withoutPivotFormat(style.format, covered.pivot));
    }
    let raw = formula ? this._formula(row, col, formula, sheet.book.dynamic.has(indexAttr(attrs.cm) ?? -1)) : null;
    if (raw === null) raw = this._value(cell, style, place);
    else {
      if (style.hidden) sheet.add('hidden-formulas', place);
      if (sheet.keepsValues) sheet.values.set(`${row}:${col}`, this._value(cell, style, place));
    }
    sheet.store(row, col, raw, style, withoutPivotFormat(style.format, formula ? this._pivotAt(row, col) : undefined));
  }

  private _pivotAt(row: number, col: number): SheetPivot | undefined {
    const pivots = this._sheet.memo?.pivots;
    return Array.isArray(pivots) ? pivots.find((p) => p?.cell?.row === row && p.cell.col === col) : undefined;
  }

  /** The raw value of a cell with a formula, or null when its value is all there is to it. */
  private _formula(row: number, col: number, { attrs, text }: FormulaElement, dynamic: boolean): string | null {
    const sheet = this._sheet;
    const place = { row, col };
    if (attrs.t === 'shared' && attrs.si !== undefined) {
      const first = this._shared.get(attrs.si);
      if (text === '' && first) return first.formula && shiftFormulaReferences(first.formula, row - first.row, col - first.col);
      if (text === '') return null;
      const formula = sheet.formula(decodeXString(text), 'plain', place);
      this._shared.set(attrs.si, { row, col, formula });
      return formula;
    }
    if (attrs.t === 'dataTable') return this._dataTable(row, col, attrs);
    if (text === '') return null;
    if (attrs.t !== 'array') return sheet.formula(decodeXString(text), 'plain', place);
    const range = parseRange(attrs.ref) ?? { start: place, end: place };
    const single = range.start.row === range.end.row && range.start.col === range.end.col;
    const formula = sheet.formula(decodeXString(text), single && !dynamic ? 'cell' : 'array', place);
    if (formula === null) return null;
    if (!single) this._cover(row, col, range);
    if (!single && !dynamic) sheet.add('array-formulas', place);
    return formula;
  }

  /** What-if tables are formulas of their own kind in files, and `=TABLE()` here. */
  private _dataTable(row: number, col: number, attrs: XmlAttributes): string | null {
    const sheet = this._sheet;
    const range = parseRange(attrs.ref);
    const twoInputs = attrs.dt2D === '1' || attrs.dt2D === 'true';
    const byRow = attrs.dtr === '1' || attrs.dtr === 'true';
    const inputs = twoInputs ? `${attrs.r1},${attrs.r2}` : byRow ? `${attrs.r1},` : `,${attrs.r1}`;
    // An input that was deleted (`del1`) has no cell; the values are all there is then
    const deleted = attrs.del1 === '1' || attrs.del1 === 'true' || (twoInputs && (attrs.del2 === '1' || attrs.del2 === 'true'));
    if (range && !deleted && range.start.row === row && range.start.col === col && parseCell(attrs.r1) && (!twoInputs || parseCell(attrs.r2))) {
      this._cover(row, col, range);
      this._dataTables.push({ row, col, inputs, rows: range.end.row - row + 1, cols: range.end.col - col + 1 });
      return `=TABLE(${inputs})`;
    }
    sheet.add('data-tables', { row, col });
    return null;
  }

  /** `TABLE()` goes as far as the cells before it are filled: where that isn't what the file says, its size is given. */
  private _finishDataTables(): void {
    const { cells } = this._sheet.out;
    const filled = (row: number, col: number) => this._spilled.has(`${row}:${col}`) || (cells[`${row}:${col}`]?.rawValue ?? '') !== '';
    /** Whether exactly `count` cells are filled; more need not be looked at */
    const runs = (count: number, at: (i: number) => boolean) => {
      for (let i = 0; i < count; i++) if (!at(i)) return false;
      return !at(count);
    };
    for (const { row, col, inputs, rows, cols } of this._dataTables) {
      const cell = cells[`${row}:${col}`];
      if (!cell || (runs(rows, (i) => filled(row + i, col - 1)) && runs(cols, (i) => filled(row - 1, col + i)))) continue;
      cell.rawValue = `=TABLE(${inputs},${rows},${cols})`;
    }
  }

  private _cover(row: number, col: number, range: SelectionRange): void {
    this._coveredColumns += range.end.col - col + 1;
    if (this._coveredColumns > MAX_COVERED) throw tooLarge('array formulas over too many cells');
    const pivot = this._pivotAt(row, col);
    // The rest of its own row is read next, and has no value of its own either
    for (let c = col; c <= range.end.col; c++) this._covered.set(c, { to: range.end.row, pivot });
  }

  private _value({ attrs, value, inline }: CellElement, style: CellStyle, place: ReportPlace): string {
    const sheet = this._sheet;
    const type = attrs.t ?? 'n';
    if (type === 'inlineStr') return sheet.literal(inline ?? decodeXString(value ?? ''), place);
    if (value === null) return '';
    switch (type) {
      case 's': {
        const shared = sheet.book.strings[indexAttr(value.trim()) ?? -1];
        if (!shared) throw damaged(`"${sheet.name}" refers to a text that isn't there`);
        if (shared.rich) sheet.add('rich-text', place);
        return sheet.literal(shared.text, place);
      }
      case 'str':
        return sheet.literal(decodeXString(value), place);
      case 'b':
        return value.trim() === '1' || value.trim() === 'true' ? 'TRUE' : 'FALSE';
      case 'e': {
        const code = value.trim().toUpperCase();
        if (attrs.vm !== undefined) sheet.add('rich-values', place);
        else if (!ERRORS.has(code)) sheet.add('error-values', place);
        return ERRORS.has(code) ? code : '#VALUE!';
      }
      case 'd': {
        const m = /^(\d{4})-(\d{2})-(\d{2})(?:T(\d{2}):(\d{2})(?::(\d{2}))?)?/.exec(value.trim());
        return m ? String(dateToSerial(+m[1], +m[2] - 1, +m[3], +(m[4] ?? 0), +(m[5] ?? 0), +(m[6] ?? 0))) : sheet.literal(value, place);
      }
      default: {
        const number = Number(value);
        if (value.trim() === '') return '';
        if (!Number.isFinite(number)) throw damaged(`"${sheet.name}" has a number that isn't one`);
        if (!sheet.book.date1904 || !style.date) return String(number);
        sheet.book.report.add('dates-1904');
        return String(number + DAYS_1904);
      }
    }
  }
}

/** A cell's own format: none when it is only the number format its pivot table gives it. */
function withoutPivotFormat(format: CellFormat | undefined, pivot: SheetPivot | undefined): CellFormat | null {
  if (!format || !pivot) return format ?? null;
  const given = [pivot.valueFormats, pivot.labelFormats].flatMap((list) => (Array.isArray(list) ? list : []));
  return given.some((numberFormat) => numberFormat && jsonEqual(format, { numberFormat })) ? null : format;
}

export function readCells(reader: XmlReader, sheet: SheetReading, parts: readonly SheetPart[]): Promise<void> {
  return new CellReader(sheet, parts).read(reader);
}

// ─── Writing ────────────────────────────────────────────

function areaAt(row: number, col: number, rows: number, cols: number): string {
  const start = `${colToLetter(col)}${row + 1}`;
  return rows * cols === 1 ? start : `${start}:${colToLetter(col + cols - 1)}${row + rows}`;
}

export interface CellsToWrite {
  /** Every cell that shows something or is stored, row by row */
  rendered: readonly RenderedCell[];
  stored: Readonly<Record<string, WorkbookCell>>;
  /** The texts that header cells of tables have to have */
  headers: ReadonlyMap<string, string>;
  /** The number format of a cell, a pivot table's included */
  numberFormat(key: string): NonNullable<WorkbookCell['format']>['numberFormat'];
  tableAt(row: number, col: number): string | undefined;
  /** Attributes of rows, for rows without cells too */
  rows: ReadonlyMap<number, AttributeValues>;
}

export interface CellTarget {
  names: WriteNames;
  strings: StringWriter;
  styles: StyleWriter;
  report: Report;
  pace: Pace;
  sheet: string;
}

export interface WrittenCells {
  xml: string;
  /** Whether there are dynamic array formulas, which need `metadata.xml` */
  dynamic: boolean;
}

export async function writeCells(cells: CellsToWrite, target: CellTarget): Promise<WrittenCells> {
  const { names, strings, styles, report, pace, sheet } = target;
  const add = (code: XlsxReportCode, place: ReportPlace) => report.add(code, sheet, place);
  let dynamic = false;

  const content = (cell: RenderedCell, row: number, col: number): { attrs: AttributeValues; xml: string } => {
    const place = { row, col };
    const { value, raw } = cell;
    const header = cells.headers.get(cell.key);
    if (header !== undefined) {
      if (isRenamedHeader(cell, header)) add('table-headers', place);
      return text(header);
    }
    if (raw === '' && cell.spilledFrom === undefined) return { attrs: {}, xml: '' };
    // Text that only looks like a formula, a number, …: `="00123"`
    const constant = typeof value === 'string' && (!raw.startsWith('=') || raw === literalFor(value, 'text'));
    let formula = '';
    const attrs: AttributeValues = {};
    const table = raw.startsWith('=') ? dataTableOf(raw) : null;
    if (table) {
      if (!cell.spill && cell.error) add('data-tables', place);
      else {
        const { rows, cols } = cell.spill ?? { rows: 1, cols: 1 };
        const { row: byRow, col: byCol } = table;
        const both = byRow !== undefined && byCol !== undefined;
        formula = `<f${attributes({ t: 'dataTable', ref: areaAt(row, col, rows, cols), dt2D: both, dtr: byRow !== undefined, r1: byRow ?? byCol, r2: both ? byCol : undefined })}/>`;
      }
    } else if (raw.startsWith('=') && !constant) {
      const list = isObject(value) && 'values' in value && !cell.spill && raw.startsWith('={');
      const written = list ? null : writeFormula(raw, names, cells.tableAt(row, col), cell.spill !== undefined);
      if (written === null) add('cell-lists', place);
      else if (written.text === null) {
        const functions = written.reason === 'functions';
        add(functions ? 'own-functions' : 'unsupported-formulas', { ...place, name: functions ? written.functions.join(', ') : undefined });
        // A formula the grid can't calculate either is what was typed
        if (!functions && cell.error === '#ERROR!') return text(raw);
      } else if (written.array) {
        dynamic = true;
        attrs.cm = 1;
        const { rows, cols } = cell.spill ?? { rows: 1, cols: 1 };
        formula = `<f${attributes({ t: 'array', ref: areaAt(row, col, rows, cols) })}>${escapeText(encodeXString(written.text))}</f>`;
      } else formula = `<f>${escapeText(encodeXString(written.text))}</f>`;
    }
    const v = (t: string | undefined, shown: string) => ({ attrs: { ...attrs, t }, xml: `${formula}<v>${shown}</v>` });
    if (typeof value === 'number') return v(undefined, String(value));
    if (typeof value === 'boolean') return v('b', value ? '1' : '0');
    if (value === null) return { attrs, xml: formula };
    if (isObject(value) && 'error' in value && !raw.startsWith('=') && !ERRORS.has(value.error)) add('error-values', place);
    if (isObject(value) && 'error' in value) return v('e', ERRORS.has(value.error) ? escapeText(value.error) : '#VALUE!');
    const shown = typeof value === 'string' ? value : cell.display;
    return formula === '' ? text(shown) : v('str', escapeText(encodeXString(shown)));
  };
  const text = (shown: string) => ({ attrs: { t: 's' }, xml: `<v>${strings.add(shown)}</v>` });

  const styleOf = (cell: RenderedCell, row: number, col: number): number => {
    const stored = Object.prototype.hasOwnProperty.call(cells.stored, cell.key) ? cells.stored[cell.key] : undefined;
    if (stored?.readOnly) add('read-only-cells', { row, col });
    let format = stored?.format;
    if (cell.spill || cell.spilledFrom !== undefined) {
      const numberFormat = cells.numberFormat(cell.key);
      if (numberFormat && !format?.numberFormat) format = { ...format, numberFormat };
    }
    if (!format && !stored?.unlocked) return 0;
    const { index, issues } = styles.cell(format, stored?.unlocked);
    reportIssues(issues, (issue) => add(issue.code, { row, col, name: issue.name }));
    return index;
  };

  const out: string[] = [];
  const { rendered } = cells;
  const extra = [...cells.rows.keys()].sort((a, b) => a - b);
  let i = 0;
  let nextExtra = 0;
  while (i < rendered.length || nextExtra < extra.length) {
    const cellRow = i < rendered.length ? rowOf(rendered[i].key) : Infinity;
    const row = Math.min(cellRow, extra[nextExtra] ?? Infinity);
    if (row === extra[nextExtra]) nextExtra++;
    let xml = '';
    for (; i < rendered.length && rowOf(rendered[i].key) === row; i++) {
      const cell = rendered[i];
      const col = Number(cell.key.slice(cell.key.indexOf(':') + 1));
      const s = styleOf(cell, row, col);
      const { attrs, xml: inner } = content(cell, row, col);
      if (s === 0 && inner === '') continue;
      const open = `<c${attributes({ r: `${colToLetter(col)}${row + 1}`, s: s || undefined, ...attrs })}`;
      xml += inner === '' ? `${open}/>` : `${open}>${inner}</c>`;
    }
    const attrs = cells.rows.get(row);
    if (xml !== '' || attrs) out.push(`<row${attributes({ r: row + 1, ...attrs })}${xml === '' ? '/>' : `>${xml}</row>`}`);
    if (pace.due) await pace.pause();
  }
  return { xml: out.join(''), dynamic };
}

const rowOf = (key: string) => Number(key.slice(0, key.indexOf(':')));
const isObject = (value: unknown): value is object => typeof value === 'object' && value !== null;

export function reportIssues(issues: readonly Issue[], add: (issue: Issue) => void): void {
  for (const issue of issues) add(issue);
}
