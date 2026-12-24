/**
 * Reads the names of sheets and defined names. A file may have a name for
 * one sheet; here they belong to the workbook, so one that is there twice
 * gets another name, in the formulas of its sheet too.
 */
import { CACHE_NAME } from '../slicers.js';
import { MAX_SHEET_NAME_LENGTH, freeSheetName, sheetNameProblem } from '../../utils/sheet-names.js';
import { foldCase } from '../../engine/values.js';
import { MAX_STORED_FORMULA_LENGTH, isValidName } from '../../engine/parser.js';
import type { WorkbookName } from '../../engine/workbook.js';
import { mapFormulaReferences } from '../../utils/references.js';
import type { Pace } from '../pace.js';
import type { Report } from '../report.js';
import { type Budget, COST, WORK } from '../budget.js';
import type { PivotPlaces } from './pivot-tables.js';
import { standsForMany } from '../formulas.js';
import { type ReadFormula, type ReadNames, type ReadPlace, readFormula } from './formulas.js';
import { type XmlNode, boolAttr, decodeXString, indexAttr } from './xml.js';

/** Unique names for the sheets of a file that the grid allows. */
export function sheetNames(given: readonly string[], report: Report): string[] {
  const names: string[] = [];
  // Bound: the most sheets there can be
  for (const name of given) {
    if (sheetNameProblem(name, names) === null) names.push(name);
    else {
      const clean = name.slice(0, 1000).replace(/[:\\/?*[\]]/g, () => '_').trim().replace(/^'+|'+$/g, () => '').slice(0, MAX_SHEET_NAME_LENGTH - 4).trim();
      const free = freeSheetName(clean || 'Sheet', names);
      names.push(free);
      report.add('sheet-names', undefined, { name: name || free });
    }
  }
  return names;
}

interface FileName {
  name: string;
  /** What it is called here */
  as: string;
  /** Index of the sheet it belongs to */
  sheet?: number;
  text: string;
  many: boolean;
  /** Its formula as the grid has it; null when it can't be carried over */
  read: ReadFormula;
  /** Names whose formulas use it, as often as they do */
  users: FileName[];
}

export class BookNames implements ReadNames {
  private readonly _names: FileName[] = [];
  /** By folded name, `sheet!name` for one that belongs to a sheet */
  private readonly _byName = new Map<string, FileName>();
  private readonly _here = new Map<string, FileName>();
  private readonly _sheets = new Map<string, { index: number; as: string }>();
  /** Indexes of the sheets by what they are called here */
  private readonly _byOwnName = new Map<string, number>();
  /** Names left out before anything was read of them, by the same keys as `_byName` */
  private readonly _left = new Set<string>();
  /** Whose formula is being read, to know who uses whom */
  private _user: FileName | null = null;

  /**
   * @param sheets - The sheets as the file calls them, with their names here; null for one that is not read
   * @param tables - Names of tables, which names can't have
   * @param goneTables - Names of the file's tables that are not among them, folded
   */
  constructor(
    private readonly _all: ReadonlyArray<{ name: string; as: string | null }>,
    private readonly _tables: ReadonlySet<string>,
    private readonly _goneTables: ReadonlySet<string>,
    private readonly _functions: ReadonlySet<string>,
    private readonly _pivots: Pick<PivotPlaces, 'has'>,
    private readonly _report: Report,
    private readonly _pace: Pace
  ) {
    _all.forEach(({ name, as }, index) => {
      if (as === null || this._sheets.has(foldCase(name))) return;
      this._sheets.set(foldCase(name), { index, as });
      this._byOwnName.set(foldCase(as), index);
    });
  }

  private get _budget(): Budget {
    return this._pace.budget;
  }

  /** Read the names of the file, once. */
  async fill(nodes: readonly XmlNode[]): Promise<void> {
    const { _all: sheets, _pace: pace } = this;
    const key = ({ name, sheet }: { name: string; sheet?: number }) => (sheet === undefined ? foldCase(name) : `${sheet}!${foldCase(name)}`);
    const found: Array<Pick<FileName, 'name' | 'sheet' | 'text'>> = [];
    await pace.each(nodes, ({ attrs, text }) => {
      this._budget.spend(COST.item * 5);
      const name = decodeXString(attrs.name ?? '');
      const sheet = indexAttr(attrs.localSheetId);
      if (/^_xlnm\.(Print_Area|Print_Titles)$/i.test(name)) this._report.add('print-setup', sheets[sheet ?? -1]?.as ?? undefined);
      // What Excel itself keeps under a hidden name
      const internal = /^_xl/i.test(name) || (CACHE_NAME.test(name) && text.trim() === '#N/A');
      const macro = boolAttr(attrs.vbProcedure) || boolAttr(attrs.xlm);
      const valid = isValidName(name) && name.length <= 255 && (sheet === undefined || !!sheets[sheet]);
      if (internal || macro || !valid) {
        this._left.add(key({ name: name.replace(/^_xlnm\./i, ''), sheet }));
        if (!internal) this._report.add(macro ? 'macros' : 'names', undefined, macro ? {} : { name });
      } else if (sheet === undefined || sheets[sheet].as !== null) found.push({ name, sheet, text: decodeXString(text) });
    });
    // The workbook's own names keep theirs
    const taken = new Set(this._tables);
    /** Where to go on numbering one that is there over and over */
    const next = new Map<string, number>();
    await pace.each([...found.filter((n) => n.sheet === undefined), ...found.filter((n) => n.sheet !== undefined)], (entry) => {
      if (this._byName.has(key(entry))) return;
      let as = entry.name;
      let n = next.get(foldCase(as)) ?? 2;
      // Bound: once over the names that are taken, for all of them together
      for (; taken.has(foldCase(as)); n++) as = `${entry.name}_${n}`;
      next.set(foldCase(entry.name), n);
      taken.add(foldCase(as));
      if (entry.sheet !== undefined || as !== entry.name) this._report.add('name-scopes', undefined, { name: as });
      const full: FileName = { ...entry, as, many: false, read: { formula: null, reason: 'unsupported' }, users: [] };
      this._names.push(full);
      this._byName.set(key(entry), full);
      this._here.set(foldCase(as), full);
    });
    // A name can stand for another one: twice is as deep as anyone goes
    // Bound: two
    for (let round = 0; round < 2; round++) {
      await pace.each(this._names, (n) => {
        this._budget.work(n.text.length);
        n.many = standsForMany(n.text, (name) => this._find(name, n.sheet)?.many ?? false);
      });
    }
    await this._readAll();
  }

  /** What each name stands for; one that uses another that can't be carried over can't be either. */
  private async _readAll(): Promise<void> {
    const { _pace: pace } = this;
    await pace.each(this._names, (n) => {
      this._user = n;
      const read = this.read(n.text, { sheet: this._all[n.sheet ?? 0]?.name ?? '', as: 'array' });
      n.read = read.formula !== null && read.formula.length > MAX_STORED_FORMULA_LENGTH ? { formula: null, reason: 'unsupported' } : read;
    });
    this._user = null;
    const gone = this._names.filter((n) => n.read.formula === null);
    // Bound, here and below: each name once
    for (let n = gone.pop(); n; n = gone.pop()) {
      await pace.each(n.users, (user) => {
        if (user.read.formula === null) return;
        user.read = { formula: null, reason: 'unsupported' };
        gone.push(user);
      });
    }
    // One that uses another with a function there is none of shows no value either
    const unknown = this._names.filter((n) => n.read.formula !== null && n.read.unknown.length > 0);
    for (let n = unknown.pop(); n; n = unknown.pop()) {
      const { read } = n;
      await pace.each(n.users, (user) => {
        if (user.read.formula === null || user.read.unknown.length > 0 || read.formula === null) return;
        user.read = { formula: user.read.formula, unknown: read.unknown };
        unknown.push(user);
      });
    }
  }

  private _find(name: string, sheet: number | undefined): FileName | undefined {
    const key = foldCase(name);
    return (sheet === undefined ? undefined : this._byName.get(`${sheet}!${key}`)) ?? this._byName.get(key);
  }

  isPivot = (sheet: string, cell: { row: number; col: number } | null): boolean => this._pivots.has(sheet, cell);
  /** While names are read it isn't known of all of them; what they use is passed on after that. */
  unknownIn = (name: string, sheet: string | null): readonly string[] => {
    const read = this._user ? undefined : this._used(name, sheet)?.read;
    if (!read || read.formula === null) return [];
    this._budget.work(read.unknown.length);
    return read.unknown;
  };
  hasFunction = (name: string): boolean => this._functions.has(name);
  /** The name used on a sheet as the file calls it, or as it is called here (null). */
  private _used(name: string, sheet: string | null): FileName | undefined {
    return sheet === null ? this._here.get(foldCase(name)) : this._find(name, this._sheets.get(foldCase(sheet))?.index);
  }

  isMany = (name: string, sheet: string | null): boolean => this._used(name, sheet)?.many ?? false;
  hasName = (name: string, sheet: string | null): boolean => this._used(name, sheet) !== undefined;

  nameFor = (name: string, sheet: string): string | null => {
    const found = this._used(name, sheet);
    return found && found.as !== found.name ? found.as : null;
  };

  isGone = (name: string, sheet: string | null): boolean => {
    const found = this._used(name, sheet);
    if (found && this._user && found.users[found.users.length - 1] !== this._user) {
      this._budget.spend(16);
      found.users.push(this._user);
    }
    if (found) return !this._user && found.read.formula === null;
    const key = foldCase(name);
    // Here every name is the whole workbook's: one of another sheet, or a new one, would be taken for it
    if (sheet !== null && this._here.has(key)) return true;
    const index = sheet === null ? undefined : this._sheets.get(foldCase(sheet))?.index;
    return this._left.has(key) || (index !== undefined && this._left.has(`${index}!${key}`)) || (this._goneTables.has(key) && !this._tables.has(key));
  };

  sheetFor = (name: string): string | null | undefined => {
    const sheet = this._sheets.get(foldCase(name));
    return sheet && (sheet.as === name ? null : sheet.as);
  };

  /** A formula of the file as the grid has it. `place.sheet` is the sheet as the file calls it. */
  read(text: string, place: ReadPlace): ReadFormula {
    this._budget.work(text.length * WORK.formula);
    return readFormula(text, place, this);
  }

  /**
   * The names for the workbook. `ids` are those of its sheets, by index in
   * the file; `known` the sheets names had when the file was written, by
   * their index too, as long as these are the names it was written with.
   */
  async names(ids: ReadonlyArray<string | null>, known: unknown): Promise<WorkbookName[]> {
    const out: WorkbookName[] = [];
    const usual = ids.find((i) => i !== null) ?? null;
    const before = Array.isArray(known) && known.length === this._names.length ? known : [];
    await this._pace.each(this._names, ({ as, sheet, read }, i) => {
      if (read.formula === null) return this._report.add(read.reason === 'external' ? 'external-links' : 'names', undefined, { name: as });
      this._budget.work(read.unknown.length + read.formula.length);
      // Bound: counted with the name
      for (const name of read.unknown) this._report.add('unknown-functions', undefined, { name });
      if (before[i] === null) return void out.push({ name: as, refersTo: read.formula, sheet: null });
      // The sheet its references are on; which one it is matters only for references without a sheet
      let first: string | undefined;
      mapFormulaReferences(read.formula, (ref) => ((first ??= ref.sheet), null));
      const index = indexAttr(String(before[i])) ?? sheet ?? (first === undefined ? undefined : this._byOwnName.get(foldCase(first)));
      out.push({ name: as, refersTo: read.formula, sheet: (index === undefined ? null : ids[index]) ?? usual });
    });
    return out;
  }
}
