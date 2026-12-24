/** From a workbook to a file. */
import type { HeadlessLoadOptions, SheetCellsInput } from '../../engine/headless.js';
import { type Workbook, type WorkbookLimits, type WorkbookSheet, cellEntries } from '../../engine/workbook.js';
import { RangeIndex } from '../../objects/range-index.js';
import { EvalLimitError, EvalTimeoutError, FormulaEngine } from '../../engine/formula-engine.js';
import { foldCase } from '../../engine/values.js';
import { tooLarge } from '../errors.js';
import { checkWorkbook } from './check.js';
import type { Report } from '../report.js';
import type { Pace } from '../pace.js';
import { type Memo, PartsHash, hashOf } from '../memo.js';
import { attributes, element } from '../xml.js';
import { type PartContent, NS, PackageWriter } from './package.js';
import type { FileBytes } from '../zip.js';
import { ZipWriter } from './zip.js';
import { FileNames } from './names.js';
import { withFileSheetNames } from './sheet-names.js';
import { type BookTable, type BookWriting, SheetWriting } from './sheet.js';
import { slicerCachesXml } from './slicers.js';
import { StyleWriter } from './styles.js';
import { StringWriter } from './strings.js';
import { WRITERS } from './parts.js';
import { headerCells } from './tables.js';
import { placesOf, usedRange, writeCells } from './cells.js';
import { compute } from './computing.js';
import { themeXml } from './theme.js';
import { METADATA_XML } from './metadata.js';
import { sheetMemoOf, writeMemo } from './memo.js';

export interface WriteSettings extends Pick<HeadlessLoadOptions, 'functions' | 'sheetCells' | 'now'> {
  limits: Partial<WorkbookLimits>;
  /** Name of the sheet to show first */
  activeSheet?: string;
  /** Keep what the file format has no place for, also what a person wrote */
  keepDetails?: boolean;
}

const BOOK = 'xl/workbook.xml';
const TYPES = 'application/vnd.openxmlformats-officedocument.spreadsheetml';
/** Excel recalculates what an older version of its calculation has computed, and so what we have */
const CALC_ID = 191029;

/** Which table a cell is in, by name. */
function tableFinder({ tables = [] }: WorkbookSheet): (row: number, col: number) => string | undefined {
  if (tables.length === 0) return () => undefined;
  const index = new RangeIndex(tables.map((t) => t.range));
  return (row, col) => tables[index.at(row, col)]?.name;
}

export async function writeBook(json: unknown, settings: WriteSettings, report: Report, pace: Pace): Promise<FileBytes> {
  try {
    return await write(json, settings, report, pace);
  } catch (error) {
    if (!(error instanceof EvalTimeoutError)) throw error;
    const name = !(error instanceof EvalLimitError) ? 'time' : error.limit === 'bytes' ? 'memory' : 'work';
    throw tooLarge(error.message, { name, most: pace.budget.limits[name] });
  }
}

async function write(json: unknown, settings: WriteSettings, report: Report, pace: Pace): Promise<FileBytes> {
  const checked = await checkWorkbook(json, settings.limits, pace);
  await pace.pause();
  const activeAt = Math.max(0, checked.sheets.findIndex((s) => settings.activeSheet !== undefined && foldCase(s.name) === foldCase(settings.activeSheet)));
  const workbook = await withFileSheetNames(checked, report, pace);
  const { functions, sheetCells, now } = settings;
  // Computing is one step: others get a turn, and the signal is heard, around it
  await pace.progress(0.05);
  const computed = await compute(workbook, { functions, sheetCells, now }, pace);
  await pace.pause();
  await pace.progress(0.3);
  const known = new Set(computed.functionNames());
  const custom = new Set(Object.keys(functions ?? {}).map((name) => name.toUpperCase()));
  // A function of the host may have the name of one of ours: the file means Excel's then
  const own = new Set(new FormulaEngine().functionNames());
  // Bound: the functions we have
  for (const name of own) custom.delete(name);

  const { budget } = pace;
  const pkg = new PackageWriter(new ZipWriter({}, (bytes) => budget.spend(bytes), (others) => pace.wait(others)), pace);
  const names = await FileNames.of(workbook, known, custom, report, pace);
  // Where names are others in the file, what goes by the old ones would not fit it
  const renamed = names.renamed || workbook !== checked;
  const whole = settings.keepDetails === true && !renamed;
  if (settings.keepDetails && renamed) report.add('details-not-kept');
  const book: BookWriting = {
    pkg, report, pace, workbook, path: BOOK, styles: new StyleWriter(budget), strings: new StringWriter(budget), names, computed, tables: await tablesOf(workbook, pace), pivots: 0, whole, dynamic: false,
  };
  pkg.relate('', 'officeDocument', BOOK);
  pkg.path('xl/worksheets/sheet#.xml');

  const memo: Memo = { ...(workbook.calcLocale ? { calcLocale: workbook.calcLocale } : {}), sheets: [] };
  const ownNames: Array<{ name: string; sheet?: number; text: string }> = [];
  let sheets = '';
  await pace.each(workbook.sheets, async (sheet, i) => {
    pace.stage(0.3 + (0.6 * i) / workbook.sheets.length, 0.3 + (0.6 * (i + 1)) / workbook.sheets.length);
    const path = `xl/worksheets/sheet${i + 1}.xml`;
    const target = new SheetWriting(book, sheet, path);
    // Bound: the parts we know
    for (const write of WRITERS) await write(target, i === activeAt);
    // What is on a local sheet is for this viewer only
    if (sheet.local) report.add('local-sheets', undefined, { name: sheet.name });
    const headers = await headerCells(target);
    const places = sheet.local ? new Float64Array() : await placesOf(keysOf(sheet, sheetCells?.[sheet.id], headers), (key) => (sheet.cells[key]?.rawValue ?? '=').startsWith('=') ? computed.plainCell(sheet.id, key)?.spill : undefined, target);
    target.element('dimension', element('dimension', { ref: await usedRange(places, pace) }));
    const cells = writeCells(
      { places, rendered: (key) => computed.plainCell(sheet.id, key), stored: sheet.cells, headers, numberFormat: (key) => computed.numberFormat(sheet.id, key), tableAt: tableFinder(sheet) },
      target
    );
    const hash = whole ? new PartsHash() : null;
    await pkg.add(path, `${TYPES}.worksheet+xml`, hashed(target.xml(cells), hash));
    sheets += element('sheet', { name: sheet.name, sheetId: i + 1, 'r:id': pkg.relate(BOOK, 'worksheet', path) });
    await pace.each(target.ownNames, ({ name, text, global }) => void ownNames.push({ name, text, sheet: global ? undefined : i }));
    memo.sheets.push(sheetMemoOf(target, hash && (await hash.parts(target.related, pace)).toString()));
    if (sheet.meta) report.add('host-data');
    target.done();
    await pace.progress(1);
  });
  if (workbook.meta) report.add('host-data');

  pace.stage(0.9, 1);
  const part = async (path: string, type: string, relation: string, xml: PartContent) => {
    await pkg.add(path, type, xml);
    pkg.relate(BOOK, relation, path);
  };
  await part('xl/theme/theme1.xml', 'application/vnd.openxmlformats-officedocument.theme+xml', 'theme', themeXml());
  const styles = book.styles.xml();
  await part('xl/styles.xml', `${TYPES}.styles+xml`, 'styles', styles);
  if (book.strings.size > 0) await part('xl/sharedStrings.xml', `${TYPES}.sharedStrings+xml`, 'sharedStrings', book.strings.xml(pace));
  if (book.dynamic) await part('xl/metadata.xml', `${TYPES}.sheetMetadata+xml`, 'sheetMetadata', METADATA_XML);
  const definedNames = await names.write(report, ownNames);
  if (book.tables.size > 0) memo.tables = [...book.tables.keys()];
  if (whole) {
    const formats = book.styles.memo();
    memo.kept = {
      ...(definedNames.sheets.length > 0 ? { names: definedNames.sheets.map((at) => (at === null ? null : at + 1)) } : {}),
      ...(formats ? { formats, styles: await hashOf([styles], pace) } : {}),
    };
  }
  await writeMemo(pkg, BOOK, memo, pace);
  const extensions = slicerCachesXml(book);
  await pkg.add(
    BOOK,
    `${TYPES}.sheet.main+xml`,
    `<workbook${attributes({ xmlns: NS.main, 'xmlns:r': NS.r })}><workbookPr/>` +
      (workbook.protection?.structure ? '<workbookProtection lockStructure="1"/>' : '') +
      `<bookViews>${element('workbookView', { activeTab: activeAt || undefined })}</bookViews><sheets>${sheets}</sheets>` +
      (definedNames.xml ? `<definedNames>${definedNames.xml}</definedNames>` : '') +
      element('calcPr', { calcId: CALC_ID, fullCalcOnLoad: true }) +
      (extensions ? `<extLst>${extensions}</extLst>` : '') +
      '</workbook>'
  );
  const bytes = await pkg.finish();
  await pace.progress(1);
  return bytes;
}

/** The tables of the workbook, numbered through all sheets. */
async function tablesOf({ sheets }: Workbook, pace: Pace): Promise<Map<string, BookTable>> {
  const sliced = new Set(sheets.flatMap((s) => (s.slicers ?? []).map(({ source }) => ('table' in source ? source.table : ''))));
  const out = new Map<string, BookTable>();
  await pace.each(sheets, (sheet) =>
    pace.each(sheet.tables ?? [], (table) => void out.set(table.id, { table, sheet, number: out.size + 1, sliced: sliced.has(table.id) }))
  );
  return out;
}

/** The keys of a sheet's cells: those stored, those given in their place, and header cells of tables without a text. */
function* keysOf(sheet: WorkbookSheet, given: SheetCellsInput | undefined, headers: ReadonlyMap<string, unknown>): Generator<string> {
  // Bound, here and below: each is counted by who asks
  for (const key in sheet.cells) yield key;
  for (const [key] of given ? cellEntries(given) : []) yield key;
  yield* headers.keys();
}

/** Text as it passes, and its hash when there is to be one. */
async function* hashed(pieces: AsyncIterable<string>, hash: PartsHash | null): AsyncGenerator<string> {
  // Bound: the pieces, which are counted when they are packed
  for await (const piece of pieces) {
    hash?.add(piece);
    yield piece;
  }
  hash?.end();
}
