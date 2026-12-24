/** Writes the cells of a worksheet, `<sheetData>`. */
import { type WorkbookCell, colToLetter } from '../../types.js';
import type { RenderedCell } from '../../engine/headless.js';
import { literalFor } from '../../utils/literal.js';
import { type AttributeValues, attributes, escapeText } from '../xml.js';
import { WORK } from '../budget.js';
import type { ReportPlace, XlsxReportCode } from '../report.js';
import type { Pace } from '../pace.js';
import { ERRORS } from '../cells.js';
import { daysOf } from '../number-formats.js';
import { dataTableOf, writeFormula } from './formulas.js';
import type { SheetWriting } from './sheet.js';
import { headerIssue } from './tables.js';
import { encodeXString } from './xml.js';

function areaAt(row: number, col: number, rows: number, cols: number): string {
  const start = `${colToLetter(col)}${row + 1}`;
  return rows * cols === 1 ? start : `${start}:${colToLetter(col + cols - 1)}${row + rows}`;
}

/** More than the columns of any sheet: a place is `row * WIDTH + col` */
const WIDTH = 2 ** 20;
/** Bytes of a place, with the copy that is sorted */
const PLACE = 24;

const rowOf = (key: string) => Number(key.slice(0, key.indexOf(':')));
const colOf = (key: string) => Number(key.slice(key.indexOf(':') + 1));

/**
 * The places of cells in the order of the file, each once: those with these
 * keys, and those that show what formulas among them spill.
 */
export async function placesOf(keys: Iterable<string>, spillAt: (key: string) => RenderedCell['spill'], target: SheetWriting): Promise<Float64Array> {
  const { pace } = target.book;
  const places: number[] = [];
  await pace.each(keys, async (key) => {
    const row = rowOf(key);
    const col = colOf(key);
    const { rows, cols } = spillAt(key) ?? { rows: 1, cols: 1 };
    target.spend(rows * cols * PLACE);
    for (let r = 0; r < rows; r++) {
      if (pace.step(cols)) await pace.pause();
      // Bound: counted with the row
      for (let c = 0; c < cols; c++) places.push((row + r) * WIDTH + col + c);
    }
  });
  await pace.pause();
  const sorted = Float64Array.from(places).sort();
  let count = 0;
  await pace.each(sorted, (place, i) => {
    if (i === 0 || place !== sorted[count - 1]) sorted[count++] = place;
  });
  return sorted.subarray(0, count);
}

/** The range that has all of the places. */
export async function usedRange(places: Float64Array, pace: Pace): Promise<string> {
  if (places.length === 0) return 'A1';
  let [left, right] = [Infinity, 0];
  await pace.each(places, (place) => {
    const col = place % WIDTH;
    if (col < left) left = col;
    if (col > right) right = col;
  });
  const top = Math.floor(places[0] / WIDTH);
  return areaAt(top, left, Math.floor(places[places.length - 1] / WIDTH) - top + 1, right - left + 1);
}

export interface CellsToWrite {
  /** From `placesOf()` */
  places: Float64Array;
  /** What a cell shows; null for one that shows nothing */
  rendered(key: string): RenderedCell | null;
  stored: Readonly<Record<string, WorkbookCell>>;
  /** The texts that header cells of tables have to have */
  headers: ReadonlyMap<string, { text: string }>;
  /** The number format of a cell, a pivot table's included */
  numberFormat(key: string): NonNullable<WorkbookCell['format']>['numberFormat'];
  tableAt(row: number, col: number): string | undefined;
}

/** The rows with their cells, made as they are asked for: all of them together may be larger than everything else. */
export async function* writeCells(cells: CellsToWrite, target: SheetWriting): AsyncGenerator<string> {
  const { book, rows } = target;
  const { names, strings, styles, pace } = book;
  const add = (code: XlsxReportCode, place: ReportPlace) => target.add(code, place);

  const content = (key: string, cell: RenderedCell | null, row: number, col: number): { attrs: AttributeValues; xml: string } => {
    const place = { row, col };
    const header = cells.headers.get(key);
    if (header !== undefined) {
      const issue = headerIssue(cell, header.text);
      if (issue) add(issue, place);
      return text(header.text);
    }
    if (!cell || (cell.raw === '' && cell.spilledFrom === undefined)) return { attrs: {}, xml: '' };
    const { value, raw } = cell;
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
        book.dynamic = true;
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

  const styleOf = (key: string, cell: RenderedCell | null, row: number, col: number): number => {
    const stored = Object.prototype.hasOwnProperty.call(cells.stored, key) ? cells.stored[key] : undefined;
    if (stored?.readOnly) add('read-only-cells', { row, col });
    let format = stored?.format;
    if (cell?.spill || cell?.spilledFrom !== undefined) {
      const numberFormat = cells.numberFormat(key);
      if (numberFormat && !format?.numberFormat) {
        format = { ...format, numberFormat };
        target.pivotCell(row, col);
      }
    }
    if (!format && !stored?.unlocked) return 0;
    // Excel has a 29 February 1900, and so its days before it are one less
    if (typeof cell?.value === 'number' && cell.value < 61 && cell.value >= 0 && format?.numberFormat && daysOf(format.numberFormat)?.(cell.value)) add('dates-1900', { row, col });
    const { index, issues } = styles.cell(format, stored?.unlocked);
    // Bound: one for each side of a format
    for (const issue of issues) add(issue.code, { row, col, name: issue.name });
    return index;
  };

  const { places } = cells;
  const extra = Float64Array.from(rows.keys()).sort();
  let i = 0;
  let nextExtra = 0;
  while (i < places.length || nextExtra < extra.length) {
    const cellRow = i < places.length ? Math.floor(places[i] / WIDTH) : Infinity;
    const row = Math.min(cellRow, extra[nextExtra] ?? Infinity);
    if (row === extra[nextExtra]) nextExtra++;
    const open = `<row${attributes({ r: row + 1, ...rows.get(row) })}`;
    let empty = true;
    for (; i < places.length && places[i] < (row + 1) * WIDTH; i++) {
      const col = places[i] % WIDTH;
      const key = `${row}:${col}`;
      const cell = cells.rendered(key);
      const s = styleOf(key, cell, row, col);
      const { attrs, xml } = content(key, cell, row, col);
      if (pace.step(WORK.cell + WORK.formula * (cell?.raw.length ?? 0) + (xml.length >> 4))) await pace.progress((i + nextExtra) / (places.length + extra.length));
      if (s === 0 && xml === '') continue;
      const start = `<c${attributes({ r: `${colToLetter(col)}${row + 1}`, s: s || undefined, ...attrs })}`;
      yield `${empty ? `${open}>` : ''}${xml === '' ? `${start}/>` : `${start}>${xml}</c>`}`;
      empty = false;
    }
    if (!empty) yield '</row>';
    else if (rows.has(row)) yield `${open}/>`;
    await pace.progress((i + nextExtra) / (places.length + extra.length));
  }
}

const isObject = (value: unknown): value is object => typeof value === 'object' && value !== null;
