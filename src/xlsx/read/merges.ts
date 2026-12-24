/** Reads merged cells. What cells under a merge hold stays, as in the file. */
import { MERGES, isSingleCell } from '../../merges/merge.js';
import { RangeIndex } from '../../objects/range-index.js';
import type { SelectionRange } from '../../types.js';
import { type SheetPart, type SheetReading, parseRange } from './sheet.js';
import { children } from './xml.js';

const found = new WeakMap<SheetReading, SelectionRange[]>();

export const MERGES_PART: SheetPart = {
  elements: ['mergeCells'],

  read(node, sheet) {
    const ranges = children(node, 'mergeCell').flatMap(({ attrs }) => {
      const range = parseRange(attrs.ref);
      if (range && !isSingleCell(range)) return [range];
      sheet.add('merges', range?.start);
      return [];
    });
    ranges.forEach((range) => sheet.claim(range));
    found.set(sheet, ranges);
  },

  finish(sheet) {
    const ranges = (found.get(sheet) ?? []).map((range) => sheet.clip(range) ?? range);
    // Excel has none that overlap: of those, the first counts
    const index = new RangeIndex(ranges, true);
    const { rows, cols } = sheet.size();
    const merges = ranges.filter((range, i) => {
      const fits = range.end.row < rows && range.end.col < cols && !isSingleCell(range) && index.anyIn(range) < 0;
      if (fits) index.add(i);
      return fits;
    });
    const most = Math.min(MERGES.limit * 4, sheet.book.limits.objectsPerSheet);
    const kept = new Set(merges.splice(0, most));
    for (const range of ranges) if (!kept.has(range)) sheet.add('merges', range.start);
    if (kept.size > 0) sheet.out.merges = [...kept].map((range, i) => ({ id: `merge${i + 1}`, range }));
  },
};
