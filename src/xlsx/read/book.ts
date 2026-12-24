/** From a file to a workbook. */
import { type Workbook, type WorkbookLimits, DEFAULT_WORKBOOK_LIMITS } from '../../engine/workbook.js';
import { isRecord } from '../../objects/collection.js';
import { FormulaEngine } from '../../engine/formula-engine.js';
import { decodeText } from '../platform.js';
import { XlsxError, damaged, tooLarge } from '../errors.js';
import type { Report } from '../report.js';
import type { Pace } from '../pace.js';
import type { FormatMemo } from '../number-formats.js';
import { type SheetMemo, hashOf } from '../memo.js';
import { isObjectId } from '../../objects/kind.js';
import { type ZipLimits, ZipReader } from './zip.js';
import { type Relation, PackageReader, relationById } from './package.js';
import { type BookReading, type SheetPart, SheetReading } from './sheet.js';
import { foldCase } from '../../engine/values.js';
import { READERS } from './parts.js';
import { tableName } from './tables.js';
import { hasDayNumber } from './days.js';
import { readMemo, sheetMemo } from './memo.js';
import { isUnchanged, recall } from './recall.js';
import { STYLES, StyleReader } from './styles.js';
import { Palette } from './colors.js';
import { readStrings } from './strings.js';
import { BookNames, sheetNames } from './names.js';
import { type XmlNode, XmlReader, boolAttr, child, children, decodeXString, indexAttr, relationAttr } from './xml.js';
import { METADATA, dynamicMetadata } from './metadata.js';
import { leaveElement, leaveExtension, leaveRelations, leaveUnseen, leaveWorkbook } from './unsupported.js';
import { readCells } from './cells.js';
import { PivotPlaces } from './pivot-tables.js';
import { checkWorkbook } from './check.js';
import { applyFilters } from './filter.js';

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

function open(bytes: Uint8Array, limits: ReadSettings['limits'], pace: Pace): PackageReader {
  if (COMPOUND.every((byte, i) => bytes[i] === byte)) {
    const start = decodeText(bytes.subarray(0, 1 << 20), 'utf-16le') + decodeText(bytes.subarray(1, 1 << 20), 'utf-16le');
    const encrypted = start.includes('EncryptedPackage') || start.includes('EncryptionInfo');
    throw new XlsxError(encrypted ? 'encrypted' : 'xls', encrypted ? 'The file is encrypted' : 'The file is in the .xls format');
  }
  const { entries, unpackedBytes, ratio } = { ...ZIP_LIMITS, ...limits };
  return new PackageReader(new ZipReader(bytes, { entries, unpackedBytes, ratio }), pace);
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
  // Bound: what we know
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
    const styles = related('styles');
    const stylesText = styles === undefined ? null : await pkg.text(styles);
    const stylesheet = stylesText === null ? null : await pkg.parse(stylesText, STYLES);
    const strings = related('sharedStrings');
    const memo = await readMemo(pkg, relations);
    // LibreOffice carries it along too, but numbers sheets and tables by where they are: it can't be known which is which
    const numbers = ['xl', undefined].includes(child(root, 'fileVersion')?.attrs.appName);
    pace.stage(0, 0.2);
    const formats = isRecord(memo?.kept) && isRecord(memo.kept.formats) && memo.kept.styles === (await hashOf([stylesText ?? ''], pace)) ? memo.kept.formats : undefined;
    const book: BookReading = {
      pkg,
      report,
      pace,
      limits: { ...DEFAULT_WORKBOOK_LIMITS, ...this._settings.limits },
      styles: await StyleReader.read(stylesheet, new Palette(theme, stylesheet), pace, formats as FormatMemo | undefined),
      strings: await readStrings(strings === undefined ? null : await pkg.text(strings), pace),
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
    };
    await pace.progress(1);

    const { all, kept } = await this._sheets(root, relations, book.goneTables);
    const names = sheetNames(kept.map((s) => s.name), report);
    const memos = kept.map((s) => (numbers ? sheetMemo(memo, s.number) : undefined));
    const ids = this._ids(memos);
    const sheets: SheetReading[] = [];
    await pace.each(kept, async ({ name, target }, i) => {
      sheets.push(new SheetReading(book, name, target!, await pkg.relations(target!), memos[i], ids[i], names[i]));
    });
    await pace.each(sheets, async (sheet) => {
      // Bound: the parts we know
      for (const part of READERS) await part.prepare?.(sheet);
    });

    const functions = new Set(new FormulaEngine().functionNames());
    const own = [...this._settings.functions];
    // Bound: what the host has
    for (const name of own) functions.add(name.toUpperCase());
    const at = new Map(kept.map((s, i) => [s, i]));
    const here = all.map((s) => ({ name: s.name, as: names[at.get(s) ?? -1] ?? null }));
    book.names = new BookNames(here, book.tableNames, book.goneTables, functions, book.pivotTables, report, pace);
    await book.names.fill(children(child(root, 'definedNames'), 'definedName'));

    const unchanged = new Set<SheetReading>();
    await pace.each(sheets, async (sheet, i) => {
      pace.stage(0.2 + (0.7 * i) / sheets.length, 0.2 + (0.7 * (i + 1)) / sheets.length);
      const text = await pkg.text(sheet.path);
      if (text === null) throw damaged(`the sheet "${sheet.name}" is missing`);
      await this._readSheet(text, sheet);
      if (await isUnchanged(sheet, text)) unchanged.add(sheet);
      await leaveRelations(sheet, this._claims.relations);
    });
    const restored = new Set<SheetReading>();
    await pace.each(sheets, async (sheet) => {
      // Bound: the parts we know
      for (const part of READERS) await part.finish?.(sheet);
      Object.assign(sheet.out, sheet.size());
      if (sheet.memo && (await recall(sheet, sheet.memo, unchanged.has(sheet)))) restored.add(sheet);
      await pace.progress(1);
    });

    const protection = child(root, 'workbookProtection');
    if (protection && Object.keys(protection.attrs).some((key) => /password$|HashValue$/i.test(key))) report.add('sheet-passwords');
    await leaveWorkbook(root, relations, packageRelations, pkg, report);
    await leaveUnseen(pkg, report);

    const workbook: Workbook = { format: 'y11n-workbook', version: 1, sheets: sheets.map((s) => s.out) };
    // Names have no ids: which is which is known only while nothing has changed
    const homesBefore: unknown = unchanged.size === sheets.length ? memo?.kept?.names : undefined;
    const same = new Map(all.map((s, i) => [s.number, i]));
    const homes = Array.isArray(homesBefore) ? homesBefore.map((number: unknown) => (number === null ? null : same.get(number as number))) : undefined;
    const definedNames = await book.names.names(all.map((s) => ids[at.get(s) ?? -1] ?? null), homes);
    if (book.date1904) await pace.each(definedNames, ({ name, refersTo }) => void (hasDayNumber(refersTo) && report.add('date-formulas', undefined, { name })), 20);
    if (definedNames.length > 0) workbook.names = definedNames;
    if (boolAttr(protection?.attrs.lockStructure)) workbook.protection = { structure: true };
    if (typeof memo?.calcLocale === 'string') workbook.calcLocale = memo.calcLocale;
    const active = all[indexAttr(child(child(root, 'bookViews'), 'workbookView')?.attrs.activeTab) ?? 0];
    pace.stage(0.9, 1);
    await pace.pause();
    const checked = await checkWorkbook(workbook, this._settings.limits, report, pace);
    await pace.progress(0.5);
    const out = { workbook: await applyFilters(checked, sheets, restored, own), activeSheet: names[at.get(active) ?? 0] };
    await pace.progress(1);
    return out;
  }

  /** The sheets with cells in the file, and those of them that are read. */
  private async _sheets(root: XmlNode, relations: readonly Relation[], goneTables: Set<string>): Promise<{ all: FileSheet[]; kept: FileSheet[] }> {
    const { _report: report, _pace: pace } = this;
    const limit = this._settings.limits.sheets ?? DEFAULT_WORKBOOK_LIMITS.sheets;
    const all: FileSheet[] = [];
    const kept: FileSheet[] = [];
    await pace.each(children(child(root, 'sheets'), 'sheet'), async ({ attrs }) => {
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
    });
    if (kept.length === 0) throw new XlsxError('not-xlsx', 'The workbook has no sheet with cells');
    if (new Set(kept.map((s) => s.target)).size < kept.length) throw damaged('two of its sheets are the same');
    return { all, kept };
  }

  /** A sheet that is left out takes what belongs to it along. */
  private async _markSheet(target: string, goneTables: Set<string>): Promise<void> {
    const { _pkg: pkg } = this;
    if (pkg.seen.has(target.toLowerCase())) return;
    await pkg.markAll(target, async ({ type, target: part }) => {
      const table = type === 'table' ? await pkg.xml(part) : null;
      if (table) goneTables.add(foldCase(tableName(table)));
    });
  }

  private _ids(memos: ReadonlyArray<SheetMemo | undefined>): string[] {
    const ids: string[] = memos.map((memo) => (isObjectId(memo?.id) ? memo.id : ''));
    const known = new Set(ids);
    const taken = new Set<string>();
    return ids.map((id, i) => {
      let free = id;
      // Bound: the sheets, twice
      if (free === '' || taken.has(free)) for (let n = i + 1; free === '' || taken.has(free) || known.has(free); n++) free = `sheet${n}`;
      taken.add(free);
      return free;
    });
  }

  private async _readSheet(text: string, sheet: SheetReading): Promise<void> {
    const reader = new XmlReader(text, this._pace);
    reader.next();
    const { name }: { name: string } = reader;
    if (name !== 'worksheet') throw damaged(`"${sheet.name}" is not a worksheet`);
    // The sheet's own filter comes after its cells
    sheet.keepsValues ||= text.includes('filterColumn', text.lastIndexOf('</sheetData') + 1);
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
    if (part.read) await part.read(await reader.node(), sheet, extension);
    else await reader.leave();
  }

  /** The elements in the one at hand, one after the other, and those of `AlternateContent` as `alternative()` has them. */
  private _each(reader: XmlReader, visit: () => Promise<void>): Promise<void> {
    return reader.inside(async () => {
      if (reader.name !== 'AlternateContent') return visit();
      let chosen = false;
      await reader.inside(async () => {
        if (chosen) return reader.leave();
        chosen = true;
        await this._each(reader, visit);
      });
    });
  }
}

export function readBook(bytes: Uint8Array, settings: ReadSettings, report: Report, pace: Pace): Promise<{ workbook: Workbook; activeSheet: string }> {
  return new BookReader(open(bytes, settings.limits, pace), settings, report, pace).read();
}
