/** Pivot tables of a file: their values are cells like any other here, and what reads them by their fields (`GETPIVOTDATA`) can't. */
import { RangeIndex } from '../../objects/range-index.js';
import { foldCase } from '../../engine/values.js';
import type { SelectionRange } from '../../types.js';
import { type BookReading, type SheetPart, parseRange } from './sheet.js';
import { child } from './xml.js';
import { COST } from '../budget.js';

/** Where the pivot tables of a file are, by its names for the sheets. */
export class PivotPlaces {
  private readonly _ranges = new Map<string, SelectionRange[]>();
  private readonly _indexes = new Map<string, RangeIndex>();

  add(sheet: string, range: SelectionRange): void {
    const key = foldCase(sheet);
    const ranges = this._ranges.get(key);
    if (ranges) ranges.push(range);
    else this._ranges.set(key, [range]);
  }

  /** Whether a cell belongs to one; for one that isn't known (null), whether there are any. Asked once all are there. */
  has(sheet: string, cell: { row: number; col: number } | null): boolean {
    if (!cell) return this._ranges.size > 0;
    const key = foldCase(sheet);
    const ranges = this._ranges.get(key);
    if (!ranges) return false;
    let index = this._indexes.get(key);
    if (!index) this._indexes.set(key, (index = new RangeIndex(ranges)));
    return index.at(cell.row, cell.col) >= 0;
  }
}

export const PIVOT_TABLES: SheetPart = {
  relations: ['pivotTable'],

  // Before any formula is read
  async prepare(sheet) {
    const { pkg, pace }: BookReading = sheet.book;
    await pace.each(sheet.relations, async ({ type, target, external }) => {
      if (type !== 'pivotTable' || external) return;
      const root = await pkg.xml(target, []);
      const range = parseRange(child(root ?? undefined, 'location')?.attrs.ref);
      if (range) {
        pace.budget.spend(COST.range);
        sheet.book.pivotTables.add(sheet.fileName, range);
      }
      sheet.add('pivot-tables', { ...range?.start, name: root?.attrs.name });
      await pkg.markAll(target);
    });
  },
};
