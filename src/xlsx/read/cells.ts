/** Reads the cells of a worksheet, `<sheetData>`. */
import { type CellFormat, type SelectionRange, dateToSerial } from '../../types.js';
import { formulaShifter } from '../../utils/references.js';
import { jsonEqual } from '../../utils/json.js';
import { damaged, tooLarge } from '../errors.js';
import type { ReportPlace } from '../report.js';
import { ERRORS } from '../cells.js';
import type { PivotMemo } from '../memo.js';
import { type XmlAttributes, type XmlReader, decodeXString, indexAttr } from './xml.js';
import { type SheetPart, type SheetReading, parseCell, parseRange } from './sheet.js';
import { type SharedText, readText } from './strings.js';
import type { CellStyle } from './styles.js';
import type { ReadFormula } from './formulas.js';
import { DAYS_1904, isDayCriterion } from './days.js';
import { COST } from './budget.js';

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
  private readonly _shared = new Map<string, { row: number; col: number; read: ReadFormula; shift: ReturnType<typeof formulaShifter> | null }>();
  /** By column: down to which row a formula above puts its values, and which one */
  private readonly _covered = new Map<number, { to: number; pivot?: PivotMemo }>();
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
        await reader.leave(pace);
        continue;
      }
      const given = reader.attrs.r;
      row = given === undefined ? row + 1 : Number(given) - 1;
      if (!parseCell(`A${row + 1}`)) throw damaged(`"${sheet.name}" has a row ${given}`);
      for (const part of this._parts) part.readRow?.(row, reader.attrs, sheet);
      await this._readRow(reader, row);
      if (pace.due) await pace.progress(reader.at / reader.source.length);
    }
  }

  private async _readRow(reader: XmlReader, row: number): Promise<void> {
    const { pace } = this._sheet.book;
    const depth = reader.depth;
    let col = -1;
    for (let i = 1; ; i++) {
      // A row has as many cells as it likes: the same one over and over
      if (i % 1000 === 0 && pace.due) await pace.pause();
      const event = reader.next();
      if (event === 'close' && reader.depth < depth) return;
      if (event !== 'open') continue;
      if (reader.name !== 'c') {
        await reader.leave(pace);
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
        if (into === 'f') cell.formula!.text = reader.append(cell.formula!.text);
        else if (into === 'v') cell.value = reader.append(cell.value!);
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
    if (style.days) this._noteDay(cell, style.days, place);
    const covered = this._covered.get(col);
    if (covered && row <= covered.to && !(formula && formula.attrs.t !== 'shared' && formula.text)) {
      // A value the formula above puts here; how it looks is the cell's own, unless the pivot table says so
      if (cell.value !== null) {
        sheet.budget.spend(COST.item);
        this._spilled.add(`${row}:${col}`);
      }
      this._keepValue(cell, style, place);
      return sheet.store(row, col, '', style, withoutPivotFormat(style.format, covered.pivot));
    }
    let raw = formula ? this._formula(row, col, formula, sheet.book.dynamic.has(indexAttr(attrs.cm) ?? -1)) : null;
    if (raw === null) raw = this._value(cell, style, place);
    else {
      if (style.hidden) sheet.add('hidden-formulas', place);
      this._keepValue(cell, style, place);
      // Excel gives this where a range has no cell in the formula's row or column, and the engine its first value
      if (attrs.t === 'e' && cell.value === '#VALUE!' && /(?:^|[^[])@/.test(raw)) sheet.add('range-values', place);
    }
    sheet.store(row, col, raw, style, withoutPivotFormat(style.format, formula ? this._pivotAt(row, col) : undefined));
  }

  /** What the file has as the value of a formula, for filters. */
  private _keepValue(cell: CellElement, style: CellStyle, place: { row: number; col: number }): void {
    const sheet = this._sheet;
    if (!sheet.keepsValues) return;
    sheet.budget.spend(COST.item);
    sheet.values.set(`${place.row}:${place.col}`, this._value(cell, style, place, false));
  }

  private _noteDay({ attrs, value }: CellElement, days: NonNullable<CellStyle['days']>, place: { row: number; col: number }): void {
    const sheet = this._sheet;
    if (sheet.book.date1904) return sheet.days.add(place.row, place.col);
    if (!value || (attrs.t ?? 'n') !== 'n') return;
    // Excel has a 29 February 1900, and so its days before it are one less
    const number = Number(value);
    if (number < 61 && days(number)) sheet.add('dates-1900', place);
  }

  private _pivotAt(row: number, col: number): PivotMemo | undefined {
    return this._sheet.pivots.size > 0 ? this._sheet.pivots.get(`${row}:${col}`) : undefined;
  }

  /** The raw value of a cell with a formula, or null when its value is all there is to it. */
  private _formula(row: number, col: number, { attrs, text }: FormulaElement, dynamic: boolean): string | null {
    const sheet = this._sheet;
    const place = { row, col };
    if (attrs.t === 'shared' && attrs.si !== undefined) {
      const first = this._shared.get(attrs.si);
      if (text === '' && first) return sheet.accept(first.read, place) && sheet.spend((first.shift ??= formulaShifter(first.read.formula!))(row - first.row, col - first.col));
      if (text === '') {
        sheet.add('unsupported-formulas', place);
        return null;
      }
      const read = sheet.read(decodeXString(text), 'plain', row, col);
      sheet.budget.spend(COST.item * 3 + text.length);
      this._shared.set(attrs.si, { row, col, read, shift: null });
      return sheet.accept(read, place);
    }
    if (attrs.t === 'dataTable') return this._dataTable(row, col, attrs);
    if (text === '') return null;
    if (attrs.t !== 'array') return sheet.formula(decodeXString(text), 'plain', row, col);
    const range = parseRange(attrs.ref) ?? { start: place, end: place };
    const single = range.start.row === range.end.row && range.start.col === range.end.col;
    const formula = sheet.formula(decodeXString(text), single && !dynamic ? 'cell' : 'array', row, col);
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

  /** @param stored - Whether it is what the cell gets, not only what its formula gave */
  private _value({ attrs, value, inline }: CellElement, style: CellStyle, place: ReportPlace, stored = true): string {
    const sheet = this._sheet;
    const type = attrs.t ?? 'n';
    const literal = (text: string | SharedText) => {
      // What `DSUM` and filters take for a criterion
      if (stored && sheet.book.date1904 && isDayCriterion(typeof text === 'string' ? text : text.text)) sheet.add('date-formulas', place);
      return sheet.literal(text, place);
    };
    if (type === 'inlineStr') return literal(inline ?? decodeXString(value ?? ''));
    if (value === null) return '';
    switch (type) {
      case 's': {
        const shared = sheet.book.strings[indexAttr(value.trim()) ?? -1];
        if (!shared) throw damaged(`"${sheet.name}" refers to a text that isn't there`);
        if (shared.rich) sheet.add('rich-text', place);
        return literal(shared);
      }
      case 'str':
        return literal(decodeXString(value));
      case 'b':
        return value.trim() === '1' || value.trim() === 'true' ? 'TRUE' : 'FALSE';
      case 'e': {
        const code = value.trim().toUpperCase();
        if (attrs.vm !== undefined) sheet.add('rich-values', place);
        else if (!ERRORS.has(code)) sheet.add('error-values', place);
        return ERRORS.has(code) ? code : '#VALUE!';
      }
      case 'd': {
        // A day, a time, or both
        const m = /^(?:(\d{4})-(\d{2})-(\d{2}))?(?:(?:^|T)(\d{2}):(\d{2})(?::(\d{2}(?:\.\d+)?))?)?/.exec(value.trim());
        if (!m?.[0]) return sheet.literal(value, place);
        const day = m[1] ? dateToSerial(+m[1], +m[2] - 1, +m[3]) : 0;
        const seconds = +(m[4] ?? 0) * 3600 + +(m[5] ?? 0) * 60 + +(m[6] ?? 0);
        return String(day + seconds / 86_400);
      }
      default: {
        const number = Number(value);
        if (value.trim() === '') return '';
        if (!Number.isFinite(number)) throw damaged(`"${sheet.name}" has a number that isn't one`);
        if (!sheet.book.date1904 || !style.days?.(number)) return String(number);
        if (stored) sheet.book.report.add('dates-1904');
        return String(number + DAYS_1904);
      }
    }
  }
}

/** A cell's own format: none when it is only the number format its pivot table gives it. */
function withoutPivotFormat(format: CellFormat | undefined, pivot: PivotMemo | undefined): CellFormat | null {
  if (!format || !pivot) return format ?? null;
  const given = [pivot.valueFormats, pivot.labelFormats].flatMap((list) => (Array.isArray(list) ? list : []));
  return given.some((numberFormat) => numberFormat && jsonEqual(format, { numberFormat })) ? null : format;
}

export function readCells(reader: XmlReader, sheet: SheetReading, parts: readonly SheetPart[]): Promise<void> {
  return new CellReader(sheet, parts).read(reader);
}
