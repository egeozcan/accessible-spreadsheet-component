/**
 * Sheets and defined names: what they are called in a file and here, and the
 * names themselves, both ways. A file may have a name for one sheet; here
 * they belong to the workbook, so one that is there twice gets another name,
 * in the formulas of its sheet too.
 */
import { MAX_FORMULA_LENGTH, isValidName, sheetPrefix } from '../engine/parser.js';
import { foldCase } from '../engine/values.js';
import type { Workbook, WorkbookName } from '../engine/workbook.js';
import { columnNames } from '../tables/columns.js';
import { MAX_SHEET_NAME_LENGTH, freeSheetName, sheetNameProblem } from '../utils/sheet-names.js';
import { hasOwn } from '../utils/json.js';
import { mapFormulaReferences } from '../utils/references.js';
import { type ReadFormula, type ReadNames, type ReadPlace, type WriteNames, readFormula, standsForMany, writeFormula } from './formulas.js';
import type { Report } from './report.js';
import { type XmlNode, boolAttr, decodeXString, encodeXString, indexAttr, textElement } from './xml.js';

/** Unique names for the sheets of a file that the grid allows. */
export function sheetNames(given: readonly string[], report: Report): string[] {
  const names: string[] = [];
  for (const name of given) {
    if (sheetNameProblem(name, names) === null) names.push(name);
    else {
      const clean = name.replace(/[:\\/?*[\]]/g, '_').trim().replace(/^'+|'+$/g, '').slice(0, MAX_SHEET_NAME_LENGTH - 4).trim();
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
}

export class BookNames implements ReadNames {
  private readonly _names: FileName[] = [];
  /** By folded name, `sheet!name` for one that belongs to a sheet */
  private readonly _byName = new Map<string, FileName>();
  private readonly _here = new Map<string, FileName>();
  private readonly _sheets = new Map<string, { index: number; as: string }>();

  /**
   * @param sheets - The sheets as the file calls them, with their names here; null for one that is not read
   * @param tables - Names of tables, which names can't have
   */
  constructor(
    nodes: XmlNode[],
    sheets: ReadonlyArray<{ name: string; as: string | null }>,
    tables: ReadonlySet<string>,
    private readonly _functions: ReadonlySet<string>,
    private readonly _report: Report
  ) {
    sheets.forEach(({ name, as }, index) => {
      if (as !== null && !this._sheets.has(foldCase(name))) this._sheets.set(foldCase(name), { index, as });
    });
    const found: Array<Omit<FileName, 'as' | 'many'>> = [];
    for (const { attrs, text } of nodes) {
      const name = decodeXString(attrs.name ?? '');
      const sheet = indexAttr(attrs.localSheetId);
      if (/^_xlnm\.(Print_Area|Print_Titles)$/i.test(name)) this._report.add('print-setup', sheets[sheet ?? -1]?.as ?? undefined);
      // What Excel itself keeps under a hidden name
      if (/^_xl/i.test(name)) continue;
      if (boolAttr(attrs.vbProcedure) || boolAttr(attrs.xlm)) this._report.add('macros');
      else if (!isValidName(name) || name.length > 255 || (sheet !== undefined && !sheets[sheet])) this._report.add('names', undefined, { name });
      else if (sheet === undefined || sheets[sheet].as !== null) found.push({ name, sheet, text: decodeXString(text) });
    }
    // The workbook's own names keep theirs
    const taken = new Set(tables);
    const key = ({ name, sheet }: { name: string; sheet?: number }) => (sheet === undefined ? foldCase(name) : `${sheet}!${foldCase(name)}`);
    for (const entry of [...found.filter((n) => n.sheet === undefined), ...found.filter((n) => n.sheet !== undefined)]) {
      if (this._byName.has(key(entry))) continue;
      let as = entry.name;
      for (let n = 2; taken.has(foldCase(as)); n++) as = `${entry.name}_${n}`;
      taken.add(foldCase(as));
      if (entry.sheet !== undefined || as !== entry.name) this._report.add('name-scopes', undefined, { name: as });
      const full: FileName = { ...entry, as, many: false };
      this._names.push(full);
      this._byName.set(key(entry), full);
      this._here.set(foldCase(as), full);
    }
    // A name can stand for another one: twice is as deep as anyone goes
    for (let round = 0; round < 2; round++) for (const n of this._names) n.many = standsForMany(n.text, (name) => this._find(name, n.sheet)?.many ?? false);
  }

  private _find(name: string, sheet: number | undefined): FileName | undefined {
    const key = foldCase(name);
    return (sheet === undefined ? undefined : this._byName.get(`${sheet}!${key}`)) ?? this._byName.get(key);
  }

  hasFunction = (name: string): boolean => this._functions.has(name);
  isMany = (name: string): boolean => (this._byName.get(foldCase(name)) ?? this._here.get(foldCase(name)))?.many ?? false;
  hasName = (name: string): boolean => this._byName.has(foldCase(name)) || this._here.has(foldCase(name));

  nameFor = (name: string, sheet: string): string | null => {
    const found = this._find(name, this._sheets.get(foldCase(sheet))?.index);
    return found && found.as !== found.name ? found.as : null;
  };

  sheetFor = (name: string): string | null | undefined => {
    const sheet = this._sheets.get(foldCase(name));
    return sheet && (sheet.as === name ? null : sheet.as);
  };

  /** A formula of the file as the grid has it. `place.sheet` is the sheet as the file calls it. */
  read(text: string, place: ReadPlace): ReadFormula {
    return readFormula(text, place, this);
  }

  /**
   * The names for the workbook. `ids` are those of its sheets, by index in
   * the file; `known` the sheets names had when the file was written.
   */
  names(ids: ReadonlyArray<string | null>, fileNames: readonly string[], known: Readonly<Record<string, unknown>> = {}): WorkbookName[] {
    const out: WorkbookName[] = [];
    for (const { as, sheet, text } of this._names) {
      const own = fileNames[sheet ?? 0] ?? '';
      const read = this.read(text, { sheet: own, as: 'array' });
      if (read.formula === null || read.formula.length > MAX_FORMULA_LENGTH) {
        this._report.add(read.formula === null && read.reason === 'external' ? 'external-links' : 'names', undefined, { name: as });
        continue;
      }
      for (const name of read.unknown) this._report.add('unknown-functions', undefined, { name });
      const before = hasOwn(known, as) ? known[as] : undefined;
      if (before === null || ids.includes(before as string)) {
        out.push({ name: as, refersTo: read.formula, sheet: before as string | null });
        continue;
      }
      // The sheet its references are on; which one it is matters only for references without a sheet
      let first: string | undefined;
      mapFormulaReferences(read.formula, (ref) => ((first ??= ref.sheet), null));
      const index = sheet ?? [...this._sheets.values()].find((s) => first !== undefined && foldCase(s.as) === foldCase(first))?.index;
      const id = (index === undefined ? undefined : ids[index]) ?? ids.find((i) => i !== null) ?? null;
      out.push({ name: as, refersTo: read.formula, sheet: id });
    }
    return out;
  }
}

/** Names as formulas are written with, and the names themselves. */
export class FileNames implements WriteNames {
  private readonly _names = new Map<string, { as: string | null; many: boolean }>();
  /** The columns of each table, all folded */
  private readonly _tables: ReadonlyMap<string, ReadonlySet<string>>;
  private readonly _sheets: ReadonlySet<string>;

  constructor(
    private readonly _workbook: Workbook,
    private readonly _functions: ReadonlySet<string>,
    private readonly _custom: ReadonlySet<string>
  ) {
    this._sheets = new Set(_workbook.sheets.map((s) => foldCase(s.name)));
    this._tables = new Map(
      _workbook.sheets.flatMap((s) =>
        (s.tables ?? []).map(({ name, range: { start, end } }) => {
          const headers = Array.from({ length: end.col - start.col + 1 }, (_, i) => s.cells[`${start.row}:${start.col + i}`]);
          return [foldCase(name), new Set(columnNames(headers).map(foldCase))] as const;
        })
      )
    );
    const names = _workbook.names ?? [];
    const taken = new Set(names.map((n) => foldCase(n.name)));
    for (const { name } of names) {
      // In Excel these stand for the row and the column a cell is in, and `\` is no letter
      let as = /^[RC]$/i.test(name) ? `_${name}` : name.startsWith('\\') ? `_${name.slice(1)}` : name;
      if (as !== name) while (taken.has(foldCase(as))) as = `_${as}`;
      taken.add(foldCase(as));
      this._names.set(foldCase(name), { as: as === name ? null : as, many: false });
    }
    for (let round = 0; round < 2; round++) for (const n of names) this._names.get(foldCase(n.name))!.many = standsForMany(n.refersTo, this.isMany);
  }

  isCustom = (name: string): boolean => this._custom.has(name);
  hasFunction = (name: string): boolean => this._functions.has(name);
  isMany = (name: string): boolean => this._tables.has(foldCase(name)) || (this._names.get(foldCase(name))?.many ?? false);
  hasName = (name: string): boolean => this._names.has(foldCase(name));
  isTable = (name: string): boolean => this._tables.has(foldCase(name));
  hasColumns = (table: string, columns: readonly string[]): boolean => columns.every((c) => this._tables.get(foldCase(table))?.has(foldCase(c))) && this.isTable(table);
  hasSheet = (name: string): boolean => this._sheets.has(foldCase(name));
  nameFor = (name: string): string | null => this._names.get(foldCase(name))?.as ?? null;

  /** `<definedName>` elements, sorted as Excel wants them, with those the parts need for themselves. */
  xml(report: Report, own: Array<{ name: string; sheet: number; text: string }>): string {
    const entries: Array<{ name: string; xml: string }> = own.map(({ name, sheet, text }) => ({
      name,
      xml: textElement('definedName', text, { name, localSheetId: sheet, hidden: true }),
    }));
    for (const { name, refersTo, sheet } of this._workbook.names ?? []) {
      const owner = this._workbook.sheets.find((s) => s.id === sheet);
      const as = this.nameFor(name) ?? name;
      if (as !== name) report.add('name-scopes', undefined, { name: as });
      const written = writeFormula(owner ? qualify(refersTo, owner.name) : refersTo, this);
      if (written.text === null) report.add('names', undefined, { name });
      else entries.push({ name: as, xml: textElement('definedName', encodeXString(written.text), { name: as }) });
    }
    const order = (a: string, b: string) => (a < b ? -1 : a > b ? 1 : 0);
    entries.sort((a, b) => order(foldCase(a.name), foldCase(b.name)));
    return entries.map((e) => e.xml).join('');
  }
}

/** A formula whose references all say which sheet they are on. */
export function qualify(formula: string, sheet: string): string {
  const prefix = sheetPrefix(sheet);
  return mapFormulaReferences(formula, (ref, text) => (ref.sheet === undefined ? prefix + text.ref : null));
}
