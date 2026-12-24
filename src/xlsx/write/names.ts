/** Defined names as files have them. */
import type { Workbook } from '../../engine/workbook.js';
import { foldCase } from '../../engine/values.js';
import { type HeaderCell, columnNames, headerText } from '../../tables/columns.js';
import { sheetPrefix } from '../../engine/parser.js';
import { mapFormulaReferences } from '../../utils/references.js';
import { standsForMany } from '../formulas.js';
import type { Report } from '../report.js';
import { type WriteNames, writeFormula } from './formulas.js';
import { encodeXString, textElement } from './xml.js';

interface FileTable {
  as: string;
  /** What the file calls each column, by its folded name here, in their order */
  columns: ReadonlyMap<string, string>;
  /** Whether some of them are too long for it */
  cut: boolean;
}

const MAX_COLUMN = 255;

/**
 * What a file calls the columns of a table, which is what their header
 * cells say: with the line breaks that are spaces here, but no longer than
 * Excel allows.
 */
function fileColumns(headers: ReadonlyArray<HeaderCell | undefined>): Map<string, string> {
  const names = columnNames(headers);
  const taken = new Set(names.filter((name) => name.length <= MAX_COLUMN).map(foldCase));
  return new Map(
    names.map((name, i): [string, string] => {
      if (name.length > MAX_COLUMN) {
        let as = name.slice(0, MAX_COLUMN);
        for (let n = 2; taken.has(foldCase(as)); n++) as = name.slice(0, MAX_COLUMN - String(n).length) + n;
        taken.add(foldCase(as));
        return [foldCase(name), as];
      }
      const raw = headers[i]?.rawValue ?? '';
      const text = raw.startsWith('="') ? raw.slice(2, -1).replace(/""/g, '"') : raw;
      return [foldCase(name), /[\r\n]/.test(text) && headerText(headers[i]) === name ? text.replace(/\r\n?/g, '\n') : name];
    })
  );
}

/** Names as formulas are written with, and the names themselves. */
export class FileNames implements WriteNames {
  private readonly _names = new Map<string, { as: string | null; many: boolean }>();
  /** By folded name */
  private readonly _tables = new Map<string, FileTable>();
  private readonly _sheets: ReadonlySet<string>;
  /** Whether the file calls some of them, or a column, otherwise */
  readonly renamed: boolean;

  constructor(
    private readonly _workbook: Workbook,
    private readonly _functions: ReadonlySet<string>,
    private readonly _custom: ReadonlySet<string>,
    report: Report
  ) {
    this._sheets = new Set(_workbook.sheets.map((s) => foldCase(s.name)));
    const names = _workbook.names ?? [];
    const tables = _workbook.sheets.flatMap((s) => (s.tables ?? []).map((table) => ({ s, table })));
    const taken = new Set([...names, ...tables.map((t) => t.table)].map((n) => foldCase(n.name)));
    const fileName = (name: string): string => {
      // In Excel these stand for the row and the column a cell is in, and `\` is no letter
      let as = /^[RC]$/i.test(name) ? `_${name}` : name.startsWith('\\') ? `_${name.slice(1)}` : name;
      if (as === name) return name;
      while (taken.has(foldCase(as))) as = `_${as}`;
      taken.add(foldCase(as));
      report.add('renamed', undefined, { name: `${name} → ${as}` });
      return as;
    };
    for (const { name } of names) {
      const as = fileName(name);
      this._names.set(foldCase(name), { as: as === name ? null : as, many: false });
    }
    for (const { s, table } of tables) {
      const { start, end } = table.range;
      const headers = Array.from({ length: end.col - start.col + 1 }, (_, i) => s.cells[`${start.row}:${start.col + i}`]);
      const cut = columnNames(headers).some((name) => name.length > MAX_COLUMN);
      this._tables.set(foldCase(table.name), { as: fileName(table.name), columns: fileColumns(headers), cut });
    }
    this.renamed = [...this._names.values()].some((n) => n.as !== null) || [...this._tables].some(([name, t]) => t.cut || foldCase(t.as) !== name);
    for (let round = 0; round < 2; round++) for (const n of names) this._names.get(foldCase(n.name))!.many = standsForMany(n.refersTo, this.isMany);
  }

  isCustom = (name: string): boolean => this._custom.has(name);
  hasFunction = (name: string): boolean => this._functions.has(name);
  isMany = (name: string): boolean => this._tables.has(foldCase(name)) || (this._names.get(foldCase(name))?.many ?? false);
  hasName = (name: string): boolean => this._names.has(foldCase(name));
  tableFor = (name: string): string | null => this._tables.get(foldCase(name))?.as ?? null;
  columnFor = (table: string, column: string): string | undefined => this._tables.get(foldCase(table))?.columns.get(foldCase(column));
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
