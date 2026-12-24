/** From a workbook to a file. */
import { type HeadlessLoadOptions, type RenderedCell, HeadlessWorkbook } from '../../engine/headless.js';
import { type Workbook, type WorkbookLimits, type WorkbookSheet, WorkbookError, parseWorkbook } from '../../engine/workbook.js';
import { colToLetter } from '../../types.js';
import { FormulaEngine } from '../../engine/formula-engine.js';
import { foldCase } from '../../engine/values.js';
import { XlsxError } from '../errors.js';
import type { Report } from '../report.js';
import type { Pace } from '../pace.js';
import { type Memo, RECALLED, type SheetMemo, hashOf } from '../memo.js';
import { attributes, element } from '../xml.js';
import { NS, PackageWriter } from './package.js';
import type { FileBytes } from '../zip.js';
import { ZipWriter } from './zip.js';
import { FileNames } from './names.js';
import { type BookTable, type BookWriting, SheetWriting } from './sheet.js';
import { slicerCachesXml } from './slicers.js';
import { StyleWriter } from './styles.js';
import { StringWriter } from './strings.js';
import { WRITERS } from './parts.js';
import { headerCells } from './tables.js';
import { writeCells } from './cells.js';
import { themeXml } from './theme.js';
import { METADATA_XML } from './metadata.js';
import { writeMemo } from './memo.js';

export interface WriteSettings extends Pick<HeadlessLoadOptions, 'functions' | 'sheetCells' | 'now' | 'deadline'> {
  limits: Partial<WorkbookLimits>;
  /** Name of the sheet to show first */
  activeSheet?: string;
}

const BOOK = 'xl/workbook.xml';
const TYPES = 'application/vnd.openxmlformats-officedocument.spreadsheetml';
/** Excel recalculates what an older version of its calculation has computed, and so what we have */
const CALC_ID = 191029;

function check(json: unknown, limits: WriteSettings['limits']): Workbook {
  try {
    return parseWorkbook(json, limits);
  } catch (error) {
    throw error instanceof WorkbookError ? new XlsxError('invalid-workbook', error.message, error.message, error) : error;
  }
}

/** The cells to write: also those a merged cell covers, which still hold what they did, and header cells of tables without a text. */
function cellsOf(sheet: WorkbookSheet, computed: HeadlessWorkbook, headers: ReadonlyMap<string, string>): RenderedCell[] {
  const rendered = computed.cells(sheet.id);
  if (headers.size === 0 && !sheet.merges) return rendered;
  const missing = new Set(headers.keys());
  if (sheet.merges) for (const key in sheet.cells) missing.add(key);
  for (const { key } of rendered) missing.delete(key);
  if (missing.size === 0) return rendered;
  const place = (key: string) => key.split(':').map(Number);
  const more = [...missing].map((key): RenderedCell => {
    const [row, col] = place(key);
    return computed.cell(sheet.id, key) ?? { key, ref: `${colToLetter(col)}${row + 1}`, raw: '', value: null, type: 'text', display: '' };
  });
  return [...rendered, ...more].sort((a, b) => {
    const [[ra, ca], [rb, cb]] = [place(a.key), place(b.key)];
    return ra - rb || ca - cb;
  });
}

/** Which table a cell is in, by name. */
function tableFinder({ tables = [] }: WorkbookSheet): (row: number, col: number) => string | undefined {
  if (tables.length === 0) return () => undefined;
  return (row, col) => tables.find(({ range: { start, end } }) => row >= start.row && row <= end.row && col >= start.col && col <= end.col)?.name;
}

function usedRange(cells: readonly RenderedCell[]): string {
  if (cells.length === 0) return 'A1';
  let [top, bottom, left, right] = [Infinity, 0, Infinity, 0];
  for (const { key } of cells) {
    const cut = key.indexOf(':');
    const row = Number(key.slice(0, cut));
    const col = Number(key.slice(cut + 1));
    top = Math.min(top, row);
    bottom = Math.max(bottom, row);
    left = Math.min(left, col);
    right = Math.max(right, col);
  }
  const start = `${colToLetter(left)}${top + 1}`;
  const end = `${colToLetter(right)}${bottom + 1}`;
  return start === end ? start : `${start}:${end}`;
}

export async function writeBook(json: unknown, settings: WriteSettings, report: Report, pace: Pace): Promise<FileBytes> {
  // Checking and computing are one step each: others get a turn, and the signal is heard, around them
  const workbook = check(json, settings.limits);
  await pace.pause();
  const { functions, sheetCells, now, deadline, limits } = settings;
  await pace.progress(0.05);
  const computed = HeadlessWorkbook.load(workbook, { functions, sheetCells, now, deadline, limits });
  await pace.pause();
  await pace.progress(0.3);
  const known = new Set(computed.functionNames());
  const custom = new Set(Object.keys(functions ?? {}).map((name) => name.toUpperCase()));
  // A function of the host may have the name of one of ours: the file means Excel's then
  const own = new Set(new FormulaEngine().functionNames());
  for (const name of [...custom]) if (own.has(name)) custom.delete(name);

  const pkg = new PackageWriter(new ZipWriter(), pace);
  const names = new FileNames(workbook, known, custom);
  const book: BookWriting = { pkg, report, pace, workbook, path: BOOK, styles: new StyleWriter(), strings: new StringWriter(), names, computed, tables: tablesOf(workbook) };
  pkg.relate('', 'officeDocument', BOOK);
  pkg.path('xl/worksheets/sheet#.xml');

  const memo: Memo = { ...(workbook.calcLocale ? { calcLocale: workbook.calcLocale } : {}), sheets: Object.create(null) as Memo['sheets'] };
  const activeAt = Math.max(0, workbook.sheets.findIndex((s) => settings.activeSheet !== undefined && foldCase(s.name) === foldCase(settings.activeSheet)));
  const ownNames: Array<{ name: string; sheet?: number; text: string }> = [];
  let sheets = '';
  let dynamic = false;
  for (const [i, sheet] of workbook.sheets.entries()) {
    pace.stage(0.3 + (0.6 * i) / workbook.sheets.length, 0.3 + (0.6 * (i + 1)) / workbook.sheets.length);
    const path = `xl/worksheets/sheet${i + 1}.xml`;
    const target = new SheetWriting(book, sheet, path);
    for (const write of WRITERS) await write(target, i === activeAt);
    // What is on a local sheet is for this viewer only
    if (sheet.local) report.add('local-sheets', undefined, { name: sheet.name });
    const headers = headerCells(sheet);
    const cells = sheet.local ? [] : cellsOf(sheet, computed, headers);
    const written = await writeCells(
      { rendered: cells, stored: sheet.cells, headers, numberFormat: (key) => computed.numberFormat(sheet.id, key), tableAt: tableFinder(sheet), rows: target.rows },
      { names, strings: book.strings, styles: book.styles, report, pace, sheet: sheet.name }
    );
    dynamic ||= written.dynamic;
    target.element('dimension', element('dimension', { ref: usedRange(cells) }));
    target.element('sheetData', `<sheetData>${written.xml}</sheetData>`);
    const xml = target.xml();
    await pkg.add(path, `${TYPES}.worksheet+xml`, xml);
    sheets += element('sheet', { name: sheet.name, sheetId: i + 1, 'r:id': pkg.relate(BOOK, 'worksheet', path) });
    for (const { name, text, global } of target.ownNames) ownNames.push({ name, text, sheet: global ? undefined : i });
    memo.sheets[sheet.name] = sheetMemoOf(target, hashOf([xml, ...target.related]));
    if (sheet.meta) report.add('host-data');
    await pace.progress(1);
  }
  if (workbook.meta) report.add('host-data');

  pace.stage(0.9, 1);
  const part = async (path: string, type: string, relation: string, xml: string) => {
    await pkg.add(path, type, xml);
    pkg.relate(BOOK, relation, path);
  };
  await part('xl/theme/theme1.xml', 'application/vnd.openxmlformats-officedocument.theme+xml', 'theme', themeXml());
  await part('xl/styles.xml', `${TYPES}.styles+xml`, 'styles', book.styles.xml());
  if (book.strings.size > 0) await part('xl/sharedStrings.xml', `${TYPES}.sharedStrings+xml`, 'sharedStrings', book.strings.xml());
  if (dynamic) await part('xl/metadata.xml', `${TYPES}.sheetMetadata+xml`, 'sheetMetadata', METADATA_XML);
  if (workbook.names?.length) memo.names = Object.fromEntries(workbook.names.map(({ name, sheet }) => [names.nameFor(name) ?? name, sheet]));
  memo.formats = book.styles.memo();
  await writeMemo(pkg, BOOK, memo);
  const definedNames = names.xml(report, ownNames);
  const extensions = slicerCachesXml(book);
  await pkg.add(
    BOOK,
    `${TYPES}.sheet.main+xml`,
    `<workbook${attributes({ xmlns: NS.main, 'xmlns:r': NS.r })}><workbookPr/>` +
      (workbook.protection?.structure ? '<workbookProtection lockStructure="1"/>' : '') +
      `<bookViews>${element('workbookView', { activeTab: activeAt || undefined })}</bookViews><sheets>${sheets}</sheets>` +
      (definedNames ? `<definedNames>${definedNames}</definedNames>` : '') +
      element('calcPr', { calcId: CALC_ID, fullCalcOnLoad: true }) +
      (extensions ? `<extLst>${extensions}</extLst>` : '') +
      '</workbook>'
  );
  const bytes = await pkg.finish();
  await pace.progress(1);
  return bytes;
}

/** The tables of the workbook, numbered through all sheets. */
function tablesOf({ sheets }: Workbook): Map<string, BookTable> {
  const sliced = new Set(sheets.flatMap((s) => (s.slicers ?? []).map(({ source }) => ('table' in source ? source.table : ''))));
  const out = new Map<string, BookTable>();
  for (const sheet of sheets) for (const table of sheet.tables ?? []) out.set(table.id, { table, sheet, number: out.size + 1, sliced: sliced.has(table.id) });
  return out;
}

function sheetMemoOf({ sheet, comments, unfiltered }: SheetWriting, hash: string): SheetMemo {
  const { id, rows, cols, local, tables, hiddenRows, filter, tableFilters } = sheet;
  const memo: SheetMemo = { id, rows, cols, hash };
  if (local) memo.local = local;
  if (tables) memo.tables = tables.map((t) => ({ name: t.name, id: t.id }));
  if (comments.length > 0) memo.comments = comments;
  if (unfiltered.length > 0) memo.unfiltered = unfiltered;
  if (hiddenRows && (filter ?? tableFilters)) memo.hiddenRows = hiddenRows;
  if (sheet.pivots) memo.pivots = sheet.pivots;
  for (const key of RECALLED) if (sheet[key]) (memo as unknown as Record<string, unknown>)[key] = sheet[key];
  return memo;
}
