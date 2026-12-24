/** Writes the cells of a worksheet, `<sheetData>`. */
import { type WorkbookCell, colToLetter } from '../../types.js';
import type { RenderedCell } from '../../engine/headless.js';
import { literalFor } from '../../utils/literal.js';
import { type AttributeValues, attributes, escapeText } from '../xml.js';
import type { Report, ReportPlace, XlsxReportCode } from '../report.js';
import type { Pace } from '../pace.js';
import { ERRORS } from '../cells.js';
import type { Issue } from '../styles.js';
import { daysOf } from '../number-formats.js';
import { type WriteNames, dataTableOf, writeFormula } from './formulas.js';
import type { StringWriter } from './strings.js';
import type { StyleWriter } from './styles.js';
import { headerIssue } from './tables.js';
import { encodeXString } from './xml.js';

function areaAt(row: number, col: number, rows: number, cols: number): string {
  const start = `${colToLetter(col)}${row + 1}`;
  return rows * cols === 1 ? start : `${start}:${colToLetter(col + cols - 1)}${row + rows}`;
}

export interface CellsToWrite {
  /** Every cell that shows something or is stored, row by row */
  rendered: readonly RenderedCell[];
  stored: Readonly<Record<string, WorkbookCell>>;
  /** The texts that header cells of tables have to have */
  headers: ReadonlyMap<string, { text: string }>;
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
      const issue = headerIssue(cell, header.text);
      if (issue) add(issue, place);
      return text(header.text);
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
    // Excel has a 29 February 1900, and so its days before it are one less
    if (typeof cell.value === 'number' && cell.value < 61 && cell.value >= 0 && format?.numberFormat && daysOf(format.numberFormat)?.(cell.value)) add('dates-1900', { row, col });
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
