/** Reads merged cells. What cells under a merge hold stays, as in the file. */
import { MERGES, isSingleCell } from '../../merges/merge.js';
import { RangeIndex } from '../../objects/range-index.js';
import type { SelectionRange, SheetMerge } from '../../types.js';
import { COST } from '../budget.js';
import { type SheetPart, type SheetReading, parseRange } from './sheet.js';
import { children } from './xml.js';

const found = new WeakMap<SheetReading, SelectionRange[]>();

export const MERGES_PART: SheetPart = {
  elements: ['mergeCells'],

  async read(node, sheet) {
    const ranges: SelectionRange[] = [];
    await sheet.book.pace.each(children(node, 'mergeCell'), ({ attrs }) => {
      const range = parseRange(attrs.ref);
      if (!range || isSingleCell(range)) return sheet.add('merges', range?.start);
      sheet.budget.spend(COST.range);
      sheet.claim(range);
      ranges.push(range);
    }, 5);
    found.set(sheet, ranges);
  },

  async finish(sheet) {
    const { pace } = sheet.book;
    const ranges = (found.get(sheet) ?? []).map((range) => sheet.clip(range) ?? range);
    // Excel has none that overlap: of those, the first counts
    const index = new RangeIndex(ranges, true);
    const { rows, cols } = sheet.size();
    const most = Math.min(MERGES.limit * 4, sheet.book.limits.objectsPerSheet);
    const merges: SheetMerge[] = [];
    await pace.each(ranges, (range, i) => {
      const fits = merges.length < most && range.end.row < rows && range.end.col < cols && !isSingleCell(range) && index.anyIn(range) < 0;
      if (!fits) return sheet.add('merges', range.start);
      index.add(i);
      merges.push({ id: `merge${merges.length + 1}`, range });
    }, 10);
    if (merges.length > 0) sheet.out.merges = merges;
  },
};
