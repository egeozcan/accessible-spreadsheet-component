/**
 * The filter of a sheet, or of a table on it, both ways. A sheet has one
 * here. Files filter by lists of texts too, but also by comparisons,
 * colours, dates, …: those become the list of what they show, taken from
 * the rows that are not hidden.
 */
import { filteredRows } from '../engine/filter.js';
import type { WorkbookSheet } from '../engine/workbook.js';
import { numberToText } from '../engine/values.js';
import { type GridData, type SelectionRange, type SheetTable, formatNumber, parseKey } from '../types.js';
import { rangesOverlap } from '../objects/collection.js';
import { headerAndData } from '../tables/table.js';
import { rangeToA1 } from '../utils/conditional-format.js';
import { sheetPrefix } from '../engine/parser.js';
import type { SheetPart, SheetReading } from './reading.js';
import { parseRange } from './reading.js';
import type { SheetWriting } from './writing.js';
import { type XmlNode, attributes, boolAttr, child, children, decodeXString, encodeXString, escapeAttribute, indexAttr } from './xml.js';

interface FileFilter {
  range: SelectionRange;
  /** `values` is null for a filter by something else than a list of texts */
  columns: Array<{ col: number; values: string[] | null }>;
  table?: string;
}

/** An `<autoFilter>`, of a worksheet or a table. */
function readFilter(node: XmlNode, table?: string): FileFilter | null {
  const range = parseRange(node.attrs.ref);
  if (!range) return null;
  const columns: FileFilter['columns'] = [];
  for (const column of children(node, 'filterColumn')) {
    const col = range.start.col + (indexAttr(column.attrs.colId) ?? 0);
    const criteria = column.children.filter((c) => c.name !== 'extLst')[0];
    if (!criteria || col > range.end.col || columns.some((c) => c.col === col)) continue;
    const list = criteria.name === 'filters' && !child(criteria, 'dateGroupItem');
    const values = children(criteria, 'filter').map((f) => decodeXString(f.attrs.val ?? ''));
    if (boolAttr(criteria.attrs.blank)) values.push('');
    columns.push({ col, values: list ? [...new Set(values)] : null });
  }
  return { range, columns, table };
}

const found = new WeakMap<SheetReading, FileFilter[]>();

function note(sheet: SheetReading, filter: FileFilter | null): void {
  if (!filter) return;
  sheet.claim(filter.range);
  found.set(sheet, [...(found.get(sheet) ?? []), filter]);
}

/** Called for every table: its filter counts when the sheet has none of its own. */
export function noteTableFilter(sheet: SheetReading, node: XmlNode | undefined, table: string): void {
  if (node) note(sheet, readFilter(node, table));
}

/** What the cells of the filtered columns show, as filters compare it. */
function shownCells(sheet: SheetReading, { range, columns }: FileFilter): GridData {
  const wanted = new Set(columns.map((c) => c.col));
  const out: GridData = new Map();
  for (const [key, { rawValue, format }] of Object.entries(sheet.out.cells)) {
    const { row, col } = parseKey(key);
    if (!wanted.has(col) || row <= range.start.row || row > range.end.row) continue;
    // A formula shows what the file has as its value
    const raw = sheet.values.get(key) ?? rawValue;
    if (raw === '') continue;
    const constant = /^="((?:[^"]|"")*)"$/.exec(raw);
    const number = Number(raw);
    const text = constant ? constant[1].replace(/""/g, '"') : Number.isNaN(number) ? raw : format?.numberFormat ? formatNumber(number, format.numberFormat) : numberToText(number);
    out.set(key, { rawValue: raw, displayValue: text, type: 'text' });
  }
  return out;
}

/** The columns with the lists of texts that hide the rows the file hides. */
function listsFor(sheet: SheetReading, filter: FileFilter): NonNullable<WorkbookSheet['filter']>['columns'] {
  const { range, columns } = filter;
  const { hiddenRows } = sheet;
  const shown = shownCells(sheet, filter);
  const last = Math.min(range.end.row, sheet.rows - 1);
  const hidden = [...hiddenRows].filter((row) => row > range.start.row && row <= last);
  const lists = columns.flatMap(({ col, values }) => (values ? [{ col, values }] : []));
  if (lists.length === columns.length) {
    const hides = filteredRows(shown, sheet.rows, range, new Map(lists.map((c) => [c.col, new Set(c.values)])));
    if (hides.size === hidden.length && hidden.every((row) => hides.has(row))) {
      for (const row of hidden) hiddenRows.delete(row);
      return lists;
    }
  }
  sheet.add('filter-criteria', { count: columns.length });
  const visible = new Map(columns.map((c) => [c.col, { values: new Set<string>(), filled: 0 }]));
  for (const [key, { displayValue }] of shown) {
    const { row, col } = parseKey(key);
    if (hiddenRows.has(row)) continue;
    const column = visible.get(col)!;
    column.values.add(displayValue);
    column.filled++;
  }
  const rows = last - range.start.row - hidden.length;
  for (const row of hidden) hiddenRows.delete(row);
  return [...visible].map(([col, { values, filled }]) => ({ col, values: [...values, ...(filled < rows ? [''] : [])] }));
}

export const FILTER: SheetPart = {
  elements: ['autoFilter'],
  read: (node, sheet) => void note(sheet, readFilter(node)),
  finish(sheet) {
    const filters = found.get(sheet) ?? [];
    // The sheet's own, else the first table's that hides something, else the first there is
    const chosen = filters.find((f) => f.table === undefined) ?? filters.find((f) => f.columns.length > 0) ?? filters[0];
    for (const f of filters) if (f !== chosen && f.columns.length > 0) sheet.add('table-filters', { name: f.table });
    if (!chosen) return;
    const range = sheet.clip(chosen.range);
    if (!range || chosen.columns.some((c) => c.col > range.end.col)) return sheet.add('filters');
    sheet.out.filter = { range, columns: chosen.columns.length > 0 ? listsFor(sheet, { ...chosen, range }) : [] };
  },
};

// ─── Writing ────────────────────────────────────────────

function filterXml({ range, columns }: NonNullable<WorkbookSheet['filter']>): string {
  const criteria = [...columns]
    .sort((a, b) => a.col - b.col)
    .map(({ col, values }) => {
      const texts = values.filter((v) => v !== '').map((v) => `<filter val="${escapeAttribute(encodeXString(v))}"/>`);
      return `<filterColumn colId="${col - range.start.col}"><filters${attributes({ blank: values.includes('') || undefined })}>${texts.join('')}</filters></filterColumn>`;
    });
  return `<autoFilter ref="${rangeToA1(range)}">${criteria.join('')}</autoFilter>`;
}

const sameRange = (a: SelectionRange, b: SelectionRange) => rangeToA1(a) === rangeToA1(b);

/** The `<autoFilter>` of a table, when the sheet's filter is on it. */
export function tableFilterXml(sheet: WorkbookSheet, table: SheetTable): string {
  return sheet.filter && sameRange(sheet.filter.range, headerAndData(table)) ? filterXml(sheet.filter) : '';
}

export function writeFilter(target: SheetWriting): void {
  const { filter, tables = [], name, id } = target.sheet;
  if (!filter) return;
  const hide = () => {
    for (const row of target.book.computed.hiddenRows(id)) target.rows.set(row, { ...target.rows.get(row), hidden: true });
  };
  if (tables.some((t) => sameRange(filter.range, headerAndData(t)))) return hide();
  // Excel takes a file for damaged when the sheet's filter is on part of a table
  if (tables.some((t) => rangesOverlap(t.range, filter.range))) return target.add('filters');
  hide();
  target.element('autoFilter', filterXml(filter));
  const absolute = rangeToA1(filter.range).replace(/([A-Z]+)([0-9]+)/g, '$$$1$$$2');
  target.ownNames.push({ name: '_xlnm._FilterDatabase', text: sheetPrefix(name) + absolute });
}
