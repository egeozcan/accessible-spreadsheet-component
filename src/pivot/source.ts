/** Where a pivot table's data comes from: a table, or a range with a header row. */
import type { SelectionRange } from '../types.js';
import { colToLetter } from '../types.js';
import { formatStruct, sheetPrefix } from '../engine/parser.js';
import { foldCase } from '../engine/values.js';
import type { FindSource } from './formula.js';
import { type PivotSource, columnOf } from './model.js';

export function tableSource(name: string, columns: readonly string[]): PivotSource {
  return {
    name,
    columns,
    reference: (column, header) =>
      name + formatStruct({ items: header ? ['headers', 'data'] : [], from: columns[column], to: columns[column] }),
    whole: (part) => (part === 'header' ? name + formatStruct({ items: ['headers'] }) : name),
  };
}

/** `titles` is what the header row shows; blank and repeated ones get a name, as a table's would. */
export function rangeSource(sheet: string, range: SelectionRange, titles: readonly string[]): PivotSource {
  const taken = new Set<string>();
  const columns = titles.map((title, i) => {
    const base = title.trim() || `Column${i + 1}`;
    let name = base;
    for (let n = 2; taken.has(foldCase(name)); n++) name = `${base}${n}`;
    taken.add(foldCase(name));
    return name;
  });
  const prefix = sheetPrefix(sheet);
  const { start, end } = range;
  const ref = (col: number, row: number) => `$${colToLetter(col)}$${row + 1}`;
  return {
    name: `${prefix}${colToLetter(start.col)}${start.row + 1}:${colToLetter(end.col)}${end.row + 1}`,
    columns,
    reference(column, header) {
      const col = start.col + column;
      return `${prefix}${ref(col, header ? start.row : start.row + 1)}:${ref(col, end.row)}`;
    },
    whole(part) {
      const [first, last] = part === 'header' ? [start.row, start.row] : [start.row + 1, end.row];
      return `${prefix}${ref(start.col, first)}:${ref(end.col, last)}`;
    },
  };
}

/** What finding a source needs to know of the workbook. */
export interface SourceLookup {
  table(name: string): { name: string; columns: readonly string[] } | null;
  /** The text in a cell; undefined when there is no such sheet */
  text(sheet: string, row: number, col: number): string | undefined;
}

/**
 * The source a formula's columns are of. A range is only named by the
 * columns that are used: it is as wide as its header row has names.
 */
export function sourceFinder(lookup: SourceLookup): FindSource {
  return (references) => {
    const [first] = references;
    if (first?.table) {
      const table = lookup.table(first.table.name);
      if (!table || references.some((r) => !r.table || foldCase(r.table.name) !== foldCase(table.name))) return null;
      const source = tableSource(table.name, table.columns);
      return { source, columnOf: (r) => columnOf(source, r.table!.column) };
    }
    const cells = references.flatMap((r) => r.cells ?? []);
    const one = cells[0];
    if (!one?.sheet || cells.length < references.length) return null;
    if (cells.some((c) => c.sheet !== one.sheet || c.first !== one.first || c.last !== one.last)) return null;
    const { sheet, first: row, last } = one;
    if (row < 0 || last <= row) return null;
    let from = Math.min(...cells.map((c) => c.col));
    let to = Math.max(...cells.map((c) => c.col));
    while (from > 0 && lookup.text(sheet, row, from - 1)) from--;
    while (lookup.text(sheet, row, to + 1)) to++;
    const titles = Array.from({ length: to - from + 1 }, (_, i) => lookup.text(sheet, row, from + i));
    if (titles.includes(undefined)) return null;
    const source = rangeSource(sheet, { start: { row, col: from }, end: { row: last, col: to } }, titles as string[]);
    return { source, columnOf: (r) => r.cells!.col - from };
  };
}
