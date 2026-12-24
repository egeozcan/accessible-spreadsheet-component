/** Writes merged cells: those in effect, as Excel takes a file for damaged where two overlap, or one is in a table. */
import { effectiveMerges } from '../../merges/merge.js';
import { RangeIndex } from '../../objects/range-index.js';
import { rangeToA1 } from '../../utils/conditional-format.js';
import { placeOfRanges } from '../memo.js';
import { element } from '../xml.js';
import { WORK } from '../budget.js';
import type { SheetWriting } from './sheet.js';

export async function writeMerges(target: SheetWriting): Promise<void> {
  const { merges = [], tables = [] } = target.sheet;
  const inEffect = new Set(effectiveMerges(merges));
  const inTables = new RangeIndex(tables.map((t) => t.range));
  let xml = '';
  let count = 0;
  await target.book.pace.each(merges, (merge) => {
    if (!inEffect.has(merge) || inTables.anyIn(merge.range) >= 0) target.add('merges', merge.range.start);
    else {
      xml += target.text(element('mergeCell', { ref: rangeToA1(merge.range) }));
      target.placed('merges', merge.id, placeOfRanges([merge.range]));
      count++;
    }
  }, WORK.cell);
  if (count > 0) target.element('mergeCells', element('mergeCells', { count }, xml));
}
