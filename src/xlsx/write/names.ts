/** Defined names as files have them. */
import type { Workbook } from '../../engine/workbook.js';
import { foldCase } from '../../engine/values.js';
import { columnNames } from '../../tables/columns.js';
import { sheetPrefix } from '../../engine/parser.js';
import { mapFormulaReferences } from '../../utils/references.js';
import { standsForMany } from '../formulas.js';
import type { Report } from '../report.js';
import { type WriteNames, writeFormula } from './formulas.js';
import { encodeXString, textElement } from './xml.js';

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

  /**
   * `<definedName>` elements, sorted as Excel wants them, with those the parts
   * need for themselves; and for each of the workbook's the index of its sheet.
   */
  write(report: Report, own: Array<{ name: string; sheet?: number; text: string }>): { xml: string; sheets: Array<number | null> } {
    const entries: Array<{ name: string; xml: string; sheet?: number | null }> = own.map(({ name, sheet, text }) => ({
      name,
      xml: textElement('definedName', text, { name, localSheetId: sheet, hidden: sheet === undefined ? undefined : true }),
    }));
    for (const { name, refersTo, sheet } of this._workbook.names ?? []) {
      const index = this._workbook.sheets.findIndex((s) => s.id === sheet);
      const owner = index < 0 ? undefined : this._workbook.sheets[index];
      const as = this.nameFor(name) ?? name;
      if (as !== name) report.add('name-scopes', undefined, { name: as });
      const written = writeFormula(owner ? qualify(refersTo, owner.name) : refersTo, this);
      if (written.text === null) report.add('names', undefined, { name });
      else entries.push({ name: as, xml: textElement('definedName', encodeXString(written.text), { name: as }), sheet: owner ? index : null });
    }
    const order = (a: string, b: string) => (a < b ? -1 : a > b ? 1 : 0);
    entries.sort((a, b) => order(foldCase(a.name), foldCase(b.name)));
    return { xml: entries.map((e) => e.xml).join(''), sheets: entries.flatMap((e) => (e.sheet === undefined ? [] : [e.sheet])) };
  }
}

/** A formula whose references all say which sheet they are on. */
export function qualify(formula: string, sheet: string): string {
  const prefix = sheetPrefix(sheet);
  return mapFormulaReferences(formula, (ref, text) => (ref.sheet === undefined ? prefix + text.ref : null));
}
