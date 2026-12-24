/** From a file to a workbook. */
import { type Workbook, type WorkbookLimits, type WorkbookName, DEFAULT_WORKBOOK_LIMITS, WorkbookError, parseWorkbook } from '../../engine/workbook.js';
import { isRecord } from '../../objects/collection.js';
import { FormulaEngine } from '../../engine/formula-engine.js';
import type { SelectionRange } from '../../types.js';
import { decodeText } from '../platform.js';
import { XlsxError, damaged, tooLarge } from '../errors.js';
import type { Report, XlsxReportCode } from '../report.js';
import type { Pace } from '../pace.js';
import type { FormatMemo } from '../number-formats.js';
import { RECALLED, type SheetMemo, hashOf } from '../memo.js';
import { isObjectId } from '../../objects/kind.js';
import { sheetFilters, storeSheetFilters } from '../../engine/sheet-filters.js';
import { type ZipLimits, ZipReader } from './zip.js';
import { type Relation, PackageReader, relationById } from './package.js';
import { type BookReading, type SheetPart, SheetReading } from './sheet.js';
import { foldCase } from '../../engine/values.js';
import { READERS } from './parts.js';
import { tableName } from './tables.js';
import { hasDayNumber } from './days.js';
import { recallComments } from './comments.js';
import { readMemo, sheetMemo } from './memo.js';
import { STYLES, StyleReader } from './styles.js';
import { Palette } from './colors.js';
import { readStrings } from './strings.js';
import { BookNames, sheetNames } from './names.js';
import { type XmlNode, XmlReader, boolAttr, child, children, decodeXString, indexAttr, relationAttr } from './xml.js';
import { METADATA, dynamicMetadata } from './metadata.js';
import { leaveElement, leaveExtension, leaveRelations, leaveUnseen, leaveWorkbook } from './unsupported.js';
import { readCells } from './cells.js';
import { PivotPlaces } from './pivot-tables.js';

export interface ReadSettings {
  limits: Partial<WorkbookLimits & ZipLimits>;
  unknownFunctions: 'keep' | 'values';
  /** Names of functions of the host */
  functions: Iterable<string>;
  hiddenSheets: 'include' | 'skip';
  /** What to call who wrote a note that doesn't say */
  noAuthor: string;
}

/** What of `<workbook>` has more to it than attributes */
const WORKBOOK = ['bookViews', 'sheets', 'definedNames', 'extLst'];
const ZIP_LIMITS: ZipLimits = { entries: 10_000, unpackedBytes: 256 * 1024 * 1024, ratio: 500 };
/** The first bytes of the container of `.xls` files and of encrypted ones */
const COMPOUND = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];
/** How often what isn't allowed is taken out of the result: each time all that was found */
const MAX_REPAIRS = 50;

function open(bytes: Uint8Array, limits: ReadSettings['limits']): PackageReader {
  if (COMPOUND.every((byte, i) => bytes[i] === byte)) {
    const start = decodeText(bytes.subarray(0, 1 << 20), 'utf-16le') + decodeText(bytes.subarray(1, 1 << 20), 'utf-16le');
    const encrypted = start.includes('EncryptedPackage') || start.includes('EncryptionInfo');
    throw new XlsxError(encrypted ? 'encrypted' : 'xls', encrypted ? 'The file is encrypted' : 'The file is in the .xls format');
  }
  const { entries, unpackedBytes, ratio } = { ...ZIP_LIMITS, ...limits };
  return new PackageReader(new ZipReader(bytes, { entries, unpackedBytes, ratio }));
}

interface FileSheet {
  /** As the file calls it */
  name: string;
  hidden: boolean;
  /** Its `sheetId` */
  number: number | undefined;
  target: string | undefined;
}

/** What is claimed by the parts, by element, extension and kind of relation. */
function claims(parts: readonly SheetPart[]): { elements: Map<string, SheetPart>; extensions: Map<string, SheetPart>; relations: Set<string> } {
  const elements = new Map<string, SheetPart>();
  const extensions = new Map<string, SheetPart>();
  const relations = new Set<string>();
  for (const part of parts) {
    for (const name of part.elements ?? []) elements.set(name, part);
    for (const uri of part.extensions ?? []) extensions.set(uri.toUpperCase(), part);
    for (const type of part.relations ?? []) relations.add(type);
  }
  return { elements, extensions, relations };
}

class BookReader {
  private readonly _claims = claims(READERS);
  private readonly _rowReaders = READERS.filter((part) => part.readRow);

  constructor(
    private readonly _pkg: PackageReader,
    private readonly _settings: ReadSettings,
    private readonly _report: Report,
    private readonly _pace: Pace
  ) {}

  async read(): Promise<{ workbook: Workbook; activeSheet: string }> {
    const { _pkg: pkg, _report: report, _pace: pace } = this;
    const packageRelations = await pkg.relations('');
    const path = packageRelations.find((r) => r.type === 'officeDocument' && !r.external)?.target;
    if (path === undefined || !pkg.zip.has(path)) throw new XlsxError('not-xlsx', 'The archive has no workbook');
    if (/\.bin$/i.test(path)) throw new XlsxError('xlsb', 'The workbook is in the .xlsb format');
    const root = (await pkg.xml(path, WORKBOOK))!;
    if (root.name !== 'workbook') throw new XlsxError('not-xlsx', `The document is a "${root.name}"`);
    const relations = await pkg.relations(path);
    const related = (type: string) => relations.find((r) => r.type === type && !r.external)?.target;
    const optional = async (type: string, only: readonly string[]) => {
      const target = related(type);
      return target === undefined ? null : pkg.xml(target, only);
    };

    const theme = await optional('theme', ['themeElements']);
    const stylesheet = await optional('styles', STYLES);
    const strings = related('sharedStrings');
    const memo = await readMemo(pkg, relations);
    // LibreOffice carries it along too, but numbers sheets and tables by where they are: it can't be known which is which
    const numbers = ['xl', undefined].includes(child(root, 'fileVersion')?.attrs.appName);
    pace.stage(0, 0.2);
    const book: BookReading = {
      pkg,
      report,
      pace,
      limits: { ...DEFAULT_WORKBOOK_LIMITS, ...this._settings.limits },
      styles: new StyleReader(stylesheet, new Palette(theme, stylesheet), pkg.budget, isRecord(memo?.formats) ? (memo.formats as FormatMemo) : undefined),
      strings: await readStrings(strings === undefined ? null : await pkg.text(strings), pace, pkg.budget),
      names: undefined as unknown as BookNames,
      date1904: boolAttr(child(root, 'workbookPr')?.attrs.date1904),
      dynamic: dynamicMetadata(await optional('sheetMetadata', METADATA)),
      unknownFunctions: this._settings.unknownFunctions,
      noAuthor: this._settings.noAuthor,
      relations,
      tableNames: new Set(),
      tableIds: numbers && Array.isArray(memo?.tables) ? memo.tables : [],
      goneTables: new Set(),
      pivotTables: new PivotPlaces(),
      pivots: 0,
      cells: 0,
      made: 0,
    };
    await pace.progress(1);

    const { all, kept } = await this._sheets(root, relations, book.goneTables);
    const names = sheetNames(kept.map((s) => s.name), report);
    const memos = kept.map((s) => (numbers ? sheetMemo(memo, s.number) : undefined));
    const ids = this._ids(memos);
    const sheets: SheetReading[] = [];
    for (const [i, { name, target }] of kept.entries()) {
      sheets.push(new SheetReading(book, name, target!, await pkg.relations(target!), memos[i], ids[i], names[i]));
    }
    for (const sheet of sheets) for (const part of READERS) await part.prepare?.(sheet);

    const functions = new Set(new FormulaEngine().functionNames());
    for (const name of this._settings.functions) functions.add(name.toUpperCase());
    const at = new Map(kept.map((s, i) => [s, i]));
    const here = all.map((s) => ({ name: s.name, as: names[at.get(s) ?? -1] ?? null }));
    book.names = new BookNames(here, book.tableNames, book.goneTables, functions, book.pivotTables, report, pkg.budget);
    await book.names.fill(children(child(root, 'definedNames'), 'definedName'), pace);

    const trusted = new Set<SheetReading>();
    for (const [i, sheet] of sheets.entries()) {
      pace.stage(0.2 + (0.7 * i) / sheets.length, 0.2 + (0.7 * (i + 1)) / sheets.length);
      const text = await pkg.text(sheet.path);
      if (text === null) throw damaged(`the sheet "${sheet.name}" is missing`);
      await this._readSheet(text, sheet);
      if (sheet.memo && sheet.memo.hash === hashOf([text, ...sheet.related])) trusted.add(sheet);
      await leaveRelations(sheet, this._claims.relations);
    }
    for (const sheet of sheets) {
      for (const part of READERS) await part.finish?.(sheet);
      Object.assign(sheet.out, sheet.size());
      // What only fits the sheet as it was: one that was local and has something on it now is not local any more
      if (sheet.memo) recall(sheet, sheet.memo, trusted.has(sheet));
      await pace.progress(1);
    }

    const protection = child(root, 'workbookProtection');
    if (protection && Object.keys(protection.attrs).some((key) => /password$|HashValue$/i.test(key))) report.add('sheet-passwords');
    await leaveWorkbook(root, relations, packageRelations, pkg, report);
    leaveUnseen(pkg, report);

    const workbook: Workbook = { format: 'y11n-workbook', version: 1, sheets: sheets.map((s) => s.out) };
    // Names have no ids: which is which is known only while nothing has changed
    const same = trusted.size === sheets.length && Array.isArray(memo?.names) ? new Map(all.map((s, i) => [s.number, i])) : undefined;
    const homes = same && memo!.names!.map((number) => (number === null ? null : same.get(number)));
    const definedNames = book.names.names(all.map((s) => ids[at.get(s) ?? -1] ?? null), homes);
    if (book.date1904) for (const { name, refersTo } of definedNames) if (hasDayNumber(refersTo)) report.add('date-formulas', undefined, { name });
    if (definedNames.length > 0) workbook.names = definedNames;
    if (boolAttr(protection?.attrs.lockStructure)) workbook.protection = { structure: true };
    if (typeof memo?.calcLocale === 'string') workbook.calcLocale = memo.calcLocale;
    const active = all[indexAttr(child(child(root, 'bookViews'), 'workbookView')?.attrs.activeTab) ?? 0];
    pace.stage(0.9, 1);
    await pace.pause();
    const out = { workbook: await this._parse(workbook), activeSheet: names[at.get(active) ?? 0] };
    await pace.pause();
    await pace.progress(1);
    return out;
  }

  /** The sheets with cells in the file, and those of them that are read. */
  private async _sheets(root: XmlNode, relations: readonly Relation[], goneTables: Set<string>): Promise<{ all: FileSheet[]; kept: FileSheet[] }> {
    const { _report: report, _pace: pace } = this;
    const limit = this._settings.limits.sheets ?? DEFAULT_WORKBOOK_LIMITS.sheets;
    const all: FileSheet[] = [];
    const kept: FileSheet[] = [];
    for (const { attrs } of children(child(root, 'sheets'), 'sheet')) {
      const relation = relationById(relations, relationAttr(attrs));
      const sheet: FileSheet = { name: decodeXString(attrs.name ?? ''), hidden: (attrs.state ?? 'visible') !== 'visible', number: indexAttr(attrs.sheetId), target: relation?.target };
      all.push(sheet);
      const place = { name: sheet.name };
      if (relation?.type !== 'worksheet') {
        report.add('other-sheets', undefined, place);
        if (relation) await this._markSheet(relation.target, goneTables);
      } else if (sheet.hidden && this._settings.hiddenSheets === 'skip') {
        report.add('sheets-skipped', undefined, place);
        await this._markSheet(relation.target, goneTables);
      } else {
        if (sheet.hidden) report.add('hidden-sheets', undefined, place);
        if (kept.push(sheet) > limit) throw tooLarge(`more than ${limit} sheets`, { name: 'sheets', most: limit });
      }
      if (pace.due) await pace.pause();
    }
    if (kept.length === 0) throw new XlsxError('not-xlsx', 'The workbook has no sheet with cells');
    if (new Set(kept.map((s) => s.target)).size < kept.length) throw damaged('two of its sheets are the same');
    return { all, kept };
  }

  /** A sheet that is left out takes what belongs to it along. */
  private async _markSheet(target: string, goneTables: Set<string>): Promise<void> {
    const { _pkg: pkg } = this;
    if (pkg.seen.has(target.toLowerCase())) return;
    pkg.mark(target);
    for (const { type, target: next, external } of await pkg.relations(target)) {
      if (external || pkg.seen.has(next.toLowerCase())) continue;
      if (type === 'table') {
        const table = await pkg.xml(next);
        pkg.seen.delete(next.toLowerCase());
        if (table) goneTables.add(foldCase(tableName(table)));
      }
      await this._markSheet(next, goneTables);
    }
  }

  private _ids(memos: ReadonlyArray<SheetMemo | undefined>): string[] {
    const ids: string[] = memos.map((memo) => (isObjectId(memo?.id) ? memo.id : ''));
    const taken = new Set<string>();
    return ids.map((id, i) => {
      let free = id;
      if (free === '' || taken.has(free)) for (let n = i + 1; free === '' || taken.has(free) || ids.includes(free); n++) free = `sheet${n}`;
      taken.add(free);
      return free;
    });
  }

  private async _readSheet(text: string, sheet: SheetReading): Promise<void> {
    const reader = new XmlReader(text, sheet.book.pkg.budget);
    reader.next();
    const { name }: { name: string } = reader;
    if (name !== 'worksheet') throw damaged(`"${sheet.name}" is not a worksheet`);
    const { elements, extensions } = this._claims;
    await this._each(reader, async () => {
      if (reader.name === 'sheetData') return readCells(reader, sheet, this._rowReaders);
      if (reader.name === 'extLst') {
        return this._each(reader, async () => {
          const uri = (reader.attrs.uri ?? '').toUpperCase();
          const part = extensions.get(uri);
          if (part) await this._give(part, reader, sheet, uri);
          else await leaveExtension(reader, sheet);
        });
      }
      const part = elements.get(reader.name);
      if (part) await this._give(part, reader, sheet);
      else await leaveElement(reader, sheet);
    });
    if (reader.next() !== 'end') throw damaged(`"${sheet.name}" has more than one root`);
  }

  /** The element at hand for a part, which may only have claimed it because what it is about is elsewhere. */
  private async _give(part: SheetPart, reader: XmlReader, sheet: SheetReading, extension?: string): Promise<void> {
    if (part.read) await part.read(reader.node(), sheet, extension);
    else await reader.leave(this._pace);
  }

  /** The elements in the one at hand, one after the other, and those of `AlternateContent` as `alternative()` has them. */
  private _each(reader: XmlReader, visit: () => Promise<void>): Promise<void> {
    return reader.inside(this._pace, async () => {
      if (reader.name !== 'AlternateContent') return visit();
      let chosen = false;
      await reader.inside(this._pace, async () => {
        if (chosen) return reader.leave(this._pace);
        chosen = true;
        await this._each(reader, visit);
      });
    });
  }

  /**
   * Check the result as any stored workbook; what a file has that isn't
   * allowed is left out, one by one. Each check is one step.
   */
  private async _parse(workbook: Workbook): Promise<Workbook> {
    for (let round = 0; ; round++) {
      try {
        return parseWorkbook(workbook, this._settings.limits);
      } catch (error) {
        if (!(error instanceof WorkbookError) || round >= MAX_REPAIRS || !repair(workbook, error, this._report)) {
          throw error instanceof WorkbookError ? new XlsxError('invalid-workbook', error.message, error.message, error) : error;
        }
        await this._pace.pause();
      }
    }
  }
}

/** What is said of a list that the memo has as it was. */
const KNOWN_BETTER: Readonly<Record<(typeof RECALLED)[number], readonly XlsxReportCode[]>> = {
  charts: ['charts', 'chart-details'],
  sparklines: ['sparklines', 'sparkline-details'],
  conditionalFormats: ['conditional-formats', 'conditional-details'],
  merges: ['merges'],
  validations: ['validations', 'validation-details'],
  slicers: ['slicers', 'slicer-details'],
  scenarios: ['scenarios', 'scenario-details'],
};

/** Objects with the ids they had, when it is all of them. */
function withIds<T extends { id: string }>(items: readonly T[] | undefined, ids: unknown): T[] | undefined {
  if (!items || !Array.isArray(ids) || ids.length !== items.length || !ids.every(isObjectId) || new Set(ids).size < ids.length) return undefined;
  return items.map((item, i) => ({ ...item, id: ids[i] }));
}

/** What a memo has of a sheet; most of it only when the file still has what was written with it. */
function recall(sheet: SheetReading, memo: SheetMemo, trusted: boolean): void {
  const { out } = sheet;
  // A pivot table is where its formula is
  const pivots = [...sheet.pivots.values()].filter(({ cell: { row, col } }) => {
    const key = `${row}:${col}`;
    return Object.prototype.hasOwnProperty.call(out.cells, key) && /^=(GROUPBY|PIVOTBY)\(/i.test(out.cells[key].rawValue);
  });
  if (pivots.length > 0) out.pivots = pivots.map((p) => ({ ...p, name: p.name ?? `PivotTable${++sheet.book.pivots}` }));
  if (!trusted) return;
  if (memo.local === true) out.local = true;
  const lists = out as unknown as Record<string, Array<{ id: string }> | undefined>;
  for (const key of RECALLED) {
    const before: unknown = memo.lists?.[key];
    if (Array.isArray(before)) {
      lists[key] = before as Array<{ id: string }>;
      sheet.book.report.forget(sheet.name, KNOWN_BETTER[key]);
    } else lists[key] = withIds(lists[key], memo.ids?.[key]) ?? lists[key];
    if (!lists[key]) delete lists[key];
  }
  if (Array.isArray(memo.comments)) out.comments = recallComments(out.comments ?? [], memo.comments);
  if (Array.isArray(memo.hiddenRows)) out.hiddenRows = memo.hiddenRows;
  if (Array.isArray(memo.unfiltered)) {
    const known = new Set<unknown>(memo.unfiltered);
    storeSheetFilters(out, sheetFilters(out).filter((f) => f.columns.length > 0 || !known.has(f.table)));
  }
  // Said when the file was written
  sheet.book.report.forget(sheet.name, ['comment-details', 'protection-options']);
}

const REPAIRS: Readonly<Record<string, XlsxReportCode>> = {
  conditionalFormats: 'conditional-formats', tables: 'tables', charts: 'charts', sparklines: 'sparklines', pivots: 'pivot-tables', filter: 'filters', tableFilters: 'filters',
  protection: 'protection-options', colWidths: 'column-widths', defaultColWidth: 'column-widths', rowHeights: 'row-heights', defaultRowHeight: 'row-heights', hiddenRows: 'hidden-rows', hiddenCols: 'hidden-columns',
  merges: 'merges', validations: 'validations', comments: 'comments', slicers: 'slicers', scenarios: 'scenarios',
};

/** Take out what an error is about. Whether there was something to take out. */
function repair(workbook: Workbook, error: WorkbookError, report: Report): boolean {
  const gone = new Set<string>();
  for (const { path } of error.problems) {
    const name = /^names\[(\d+)\]/.exec(path);
    const part = /^sheets\[(\d+)\]\.([A-Za-z]+)(?:\[(\d+)\])?/.exec(path);
    const key = name?.[0] ?? part?.[0] ?? '';
    if (key === '' || gone.has(key)) continue;
    if (name) {
      const names = workbook.names as Array<WorkbookName | null>;
      report.add('names', undefined, { name: names[Number(name[1])]?.name });
      names[Number(name[1])] = null;
    } else {
      const [, index, field, at] = part!;
      const sheet = workbook.sheets[Number(index)];
      const code = Object.prototype.hasOwnProperty.call(REPAIRS, field) ? REPAIRS[field] : undefined;
      if (!code) return false;
      const holder = sheet as unknown as Record<string, unknown>;
      const list = holder[field];
      if (at !== undefined && Array.isArray(list)) {
        const item = list[Number(at)] as { name?: unknown; range?: SelectionRange } | null;
        report.add(code, sheet.name, { ...item?.range?.start, name: typeof item?.name === 'string' ? item.name : undefined });
        list[Number(at)] = null;
      } else {
        report.add(code, sheet.name);
        delete holder[field];
      }
    }
    gone.add(key);
  }
  if (workbook.names) workbook.names = workbook.names.filter((n) => n !== null);
  for (const sheet of workbook.sheets) {
    const holder = sheet as unknown as Record<string, unknown>;
    for (const key in REPAIRS) {
      const list = holder[key];
      if (Array.isArray(list) && list.includes(null)) holder[key] = list.filter((item) => item !== null);
    }
  }
  return gone.size > 0;
}

export function readBook(bytes: Uint8Array, settings: ReadSettings, report: Report, pace: Pace): Promise<{ workbook: Workbook; activeSheet: string }> {
  return new BookReader(open(bytes, settings.limits), settings, report, pace).read();
}
