/**
 * Puts what our own part of a file (`../memo.ts`) says back onto a sheet.
 * Others may have changed the sheet since, and without `keepDetails` the
 * part has nothing to tell by: then there are only ids to give back, each to
 * what is where it was, and one that ends up at something else does no harm.
 */
import { isPivotFormula } from '../../pivot/formula.js';
import { isObjectId } from '../../objects/kind.js';
import { isRecord } from '../../objects/collection.js';
import { hasOwn } from '../../utils/json.js';
import type { ChartAnchor, SelectionRange } from '../../types.js';
import type { WorkbookSheet } from '../../engine/workbook.js';
import { RECALLED, type RecalledList, type SheetMemo, hashOf, placeOfCell, placeOfRanges } from '../memo.js';
import type { XlsxReportCode } from '../report.js';
import { recallComments } from './comments.js';
import { cellInFile } from './drawings.js';
import { type SheetReading, parseCell, parseRange } from './sheet.js';

/** What is said of a sheet that is given back as it was. */
const KNOWN_BETTER: readonly XlsxReportCode[] = [
  'charts', 'chart-details', 'sparklines', 'sparkline-details', 'conditional-formats', 'conditional-details', 'merges', 'validations', 'validation-details',
  'slicers', 'slicer-details', 'scenarios', 'scenario-details', 'comments', 'comment-details', 'notes', 'filters', 'filter-criteria', 'protection-options',
];

type Item<K extends RecalledList> = NonNullable<WorkbookSheet[K]>[number];

const drawnPlace = ({ anchor }: { anchor: ChartAnchor }) => placeOfCell(cellInFile(anchor));
const rangePlace = ({ range }: { range: SelectionRange }) => placeOfRanges([range]);

/** Where the file has each thing: `SheetWriting.placed()` is given the same. */
const PLACES: { readonly [K in RecalledList]: (item: Item<K>) => string } = {
  charts: drawnPlace,
  slicers: drawnPlace,
  sparklines: rangePlace,
  conditionalFormats: rangePlace,
  merges: rangePlace,
  validations: ({ ranges }) => placeOfRanges(ranges),
  scenarios: ({ cells }) => placeOfCell(cells[0].cell),
  pivots: ({ cell }) => placeOfCell(cell),
};

/**
 * Things with the ids they had, by where they are. Of several at one place
 * the order tells which is which, as long as there are as many as there
 * were. The others get new ids, none of which has stood for something else.
 */
export function recallIds<T extends { id: string }>(items: readonly T[], known: unknown, placeOf: (item: T) => string): T[] {
  const before = new Map<string, unknown[]>();
  const taken = new Set<unknown>();
  // Bound, here and below: once over what the memo has and over the things, both counted when they were read
  for (const entry of Array.isArray(known) ? known : []) {
    if (!Array.isArray(entry)) continue;
    const [id, place]: unknown[] = entry;
    if (typeof place !== 'string') continue;
    taken.add(id);
    const list = before.get(place);
    if (list) list.push(id);
    else before.set(place, [id]);
  }
  if (before.size === 0) return [...items];
  const places = items.map(placeOf);
  const count = new Map<string, number>();
  for (const place of places) count.set(place, (count.get(place) ?? 0) + 1);
  const next = new Map<string, number>();
  const used = new Set<string>();
  let n = 0;
  return items.map((item, i) => {
    const place = places[i];
    const at = next.get(place) ?? 0;
    next.set(place, at + 1);
    const list = before.get(place);
    const old = list?.length === count.get(place) ? list![at] : undefined;
    let id = isObjectId(old) && !used.has(old) ? old : '';
    while (id === '' || (id !== old && taken.has(id))) id = item.id.replace(/\d+$/, (digits) => String(++n).padStart(digits.startsWith('0') ? digits.length : 1, '0'));
    used.add(id);
    return { ...item, id };
  });
}

/** Whether the sheet's parts are what was written, to the letter: only then is what `keepDetails` kept still true. */
export async function isUnchanged({ memo, related, book }: SheetReading, text: string): Promise<boolean> {
  return typeof memo?.kept?.hash === 'string' && memo.kept.hash === (await hashOf([text, ...related], book.pace));
}

/** Pivot tables are formulas in the file: what makes one more than that is known only by its id. */
function recallPivots(sheet: SheetReading, known: unknown): void {
  const { out, book } = sheet;
  const seen = new Set<string>();
  // Bound: what the memo has, counted when it was read
  for (const entry of Array.isArray(known) ? known : []) {
    const cell = Array.isArray(entry) ? parseCell(String(entry[1])) : null;
    const key = cell ? `${cell.row}:${cell.col}` : '';
    if (!cell || seen.has(key) || !hasOwn(out.cells, key) || !isPivotFormula(out.cells[key].rawValue)) continue;
    seen.add(key);
    const name = `PivotTable${++book.pivots}`;
    (out.pivots ??= []).push({ id: `pivot${seen.size}`, name, cell, valueFormats: [], labelFormats: [], style: 'pivot' });
  }
}

/** All of a sheet as it was, but for its cells. */
async function restore({ out, book }: SheetReading, kept: NonNullable<SheetMemo['kept']>): Promise<void> {
  const { id, name, cells } = out;
  // Bound: the fields of a sheet
  for (const key of Object.keys(out)) delete (out as unknown as Record<string, unknown>)[key];
  Object.assign(out, kept.sheet, { id, name, cells });
  // Number formats of a pivot table are its own again, not those of the cells it fills
  await book.pace.each(Array.isArray(kept.pivots) ? kept.pivots : [], async (ref) => {
    const range = typeof ref === 'string' ? parseRange(ref) : null;
    if (!range) return;
    const { start, end } = range;
    for (let row = start.row; row <= end.row; row++) {
      if (book.pace.step(1 + end.col - start.col)) await book.pace.pause();
      // Bound: counted with the row
      for (let col = start.col; col <= end.col; col++) {
        const key = `${row}:${col}`;
        const cell = cells[key];
        if (!cell?.format) continue;
        const { numberFormat: _, ...format } = cell.format;
        if (Object.keys(format).length > 0) cell.format = format;
        else if (cell.rawValue === '' && !cell.unlocked) delete cells[key];
        else delete cell.format;
      }
    }
  });
}

/** What a memo has of a sheet. `unchanged` as `isUnchanged()` says, once everything is read. Whether it is all as it was. */
export async function recall(sheet: SheetReading, memo: SheetMemo, unchanged: boolean): Promise<boolean> {
  const { out, book } = sheet;
  if (unchanged && isRecord(memo.kept?.sheet)) {
    await restore(sheet, memo.kept);
    book.report.forget(sheet.name, KNOWN_BETTER);
    return true;
  }
  const known: Record<string, unknown> = isRecord(memo.ids) ? memo.ids : {};
  recallPivots(sheet, known.pivots);
  const lists = out as unknown as Record<string, Array<{ id: string }> | undefined>;
  for (const key of RECALLED) {
    const list = lists[key];
    if (list) lists[key] = recallIds(list, known[key], PLACES[key] as (item: { id: string }) => string);
    if (book.pace.step(list?.length)) await book.pace.pause();
  }
  if (out.comments && Array.isArray(memo.comments)) out.comments = recallComments(out.comments, memo.comments, memo.id);
  return false;
}
