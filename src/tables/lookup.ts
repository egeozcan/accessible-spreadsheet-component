/** The workbook's tables as the engine looks them up: by name, by cell, with their column names read from the header cells. */
import type { GridData, SelectionRange, SheetTable } from '../types.js';
import { foldCase } from '../engine/values.js';
import { inRange, rangesOverlap } from '../objects/collection.js';
import { jsonEqual } from '../utils/json.js';
import { tableColumns } from './operations.js';

export interface TableEntry {
  table: SheetTable;
  sheetId: number;
  /** The name, folded */
  key: string;
}

export class TableLookup {
  private _entries = new Map<string, TableEntry>();
  private _bySheet = new Map<number, TableEntry[]>();
  private _columns = new Map<TableEntry, string[]>();

  /** Tables whose definition or column names changed since `takeChanges()`: their folded names. */
  private _changed = new Set<string>();

  constructor(private readonly _data: (sheetId: number) => GridData | undefined) {}

  get size(): number {
    return this._entries.size;
  }

  /** Replace the tables of a sheet. */
  set(sheetId: number, tables: readonly SheetTable[]): void {
    const before = this._bySheet.get(sheetId) ?? [];
    const after = tables.map((table) => {
      const key = foldCase(table.name);
      return before.find((e) => e.key === key && jsonEqual(e.table, table)) ?? { table, sheetId, key };
    });
    for (const entry of before) {
      if (after.includes(entry)) continue;
      if (this._entries.get(entry.key) === entry) this._entries.delete(entry.key);
      this._columns.delete(entry);
      this._changed.add(entry.key);
    }
    for (const entry of after) {
      if (before.includes(entry)) continue;
      this._entries.set(entry.key, entry);
      this._changed.add(entry.key);
    }
    if (after.length > 0) this._bySheet.set(sheetId, after);
    else this._bySheet.delete(sheetId);
  }

  clear(): void {
    this._entries.clear();
    this._bySheet.clear();
    this._columns.clear();
    this._changed.clear();
  }

  /** Read the column names again: every table's, or those of tables with a changed header cell. */
  forgetColumns(): void {
    this._columns.clear();
  }

  cellChanged(sheetId: number, row: number, col: number): void {
    const list = this._bySheet.get(sheetId);
    if (!list) return;
    for (const entry of list) {
      const { start, end } = entry.table.range;
      if (row !== start.row || col < start.col || col > end.col) continue;
      this._columns.delete(entry);
      this._changed.add(entry.key);
    }
  }

  takeChanges(): Set<string> {
    const changed = this._changed;
    if (changed.size > 0) this._changed = new Set();
    return changed;
  }

  /** @param key - The name, folded */
  byName(key: string): TableEntry | undefined {
    return this._entries.get(key);
  }

  at(sheetId: number, row: number, col: number): TableEntry | undefined {
    return this._bySheet.get(sheetId)?.find((e) => inRange(e.table.range, row, col));
  }

  overlaps(sheetId: number, range: SelectionRange): boolean {
    return this._bySheet.get(sheetId)?.some((e) => rangesOverlap(e.table.range, range)) ?? false;
  }

  columns(entry: TableEntry): readonly string[] {
    let names = this._columns.get(entry);
    if (!names) {
      const data = this._data(entry.sheetId);
      names = tableColumns(entry.table, (row, col) => data?.get(`${row}:${col}`));
      this._columns.set(entry, names);
    }
    return names;
  }
}
