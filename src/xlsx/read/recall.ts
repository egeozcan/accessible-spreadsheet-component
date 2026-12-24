/**
 * Puts what our own part of a file (`../memo.ts`) says back onto a sheet.
 * Others may have changed the sheet since, and the part has nothing to tell
 * by, so each thing is looked for by what the file itself says of it; what
 * isn't found stays as the file has it.
 */
import type { SelectionRange } from '../../types.js';
import { isObjectId } from '../../objects/kind.js';
import { isRecord } from '../../objects/collection.js';
import type { WorkbookSheet } from '../../engine/workbook.js';
import { sheetFilters, storeSheetFilters } from '../../engine/sheet-filters.js';
import { rangeToA1 } from '../../utils/conditional-format.js';
import { hasOwn } from '../../utils/json.js';
import { type LineRange, hasLine, linesOf, normalizeLines } from '../../utils/line-ranges.js';
import { RECALLED, type RecalledList, type SheetMemo, hashOf, placeOfCell, placeOfRanges } from '../memo.js';
import type { XlsxReportCode } from '../report.js';
import { recallComments } from './comments.js';
import { cellInFile } from './drawings.js';
import type { SheetReading } from './sheet.js';

/** What is said of a list that the memo has as it was. */
const KNOWN_BETTER: Readonly<Record<RecalledList, readonly XlsxReportCode[]>> = {
  charts: ['charts', 'chart-details'],
  sparklines: ['sparklines', 'sparkline-details'],
  conditionalFormats: ['conditional-formats', 'conditional-details'],
  merges: ['merges'],
  validations: ['validations', 'validation-details'],
  slicers: ['slicers', 'slicer-details'],
  scenarios: ['scenarios', 'scenario-details'],
};

type Item<K extends RecalledList> = NonNullable<WorkbookSheet[K]>[number];

/** Where the file has each thing: `SheetWriting.placed()` is given the same. */
const PLACES: { readonly [K in RecalledList]: (item: Item<K>) => string } = {
  charts: ({ anchor }) => placeOfCell(cellInFile(anchor)),
  slicers: ({ anchor }) => placeOfCell(cellInFile(anchor)),
  sparklines: ({ range }) => placeOfRanges([range]),
  conditionalFormats: ({ range }) => placeOfRanges([range]),
  merges: ({ range }) => placeOfRanges([range]),
  validations: ({ ranges }) => placeOfRanges(ranges),
  scenarios: ({ cells }) => placeOfCell(cells[0].cell),
};

/**
 * Things with the ids they had, by where they are. Of several at one place
 * the order tells which is which, as long as there are as many as there
 * were. The others get new ids, none of which has stood for something else.
 */
export function recallIds<T extends { id: string }>(items: readonly T[], known: unknown, placeOf: (item: T) => string): T[] {
  const before = new Map<string, unknown[]>();
  const taken = new Set<unknown>();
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

/** Rows hidden by hand in the range of a filter, which the file has together with those the filter hides. */
function recallHiddenRows(sheet: SheetReading, memo: SheetMemo): void {
  const { out, hiddenRows } = sheet;
  if (!Array.isArray(memo.hiddenRows) || !Array.isArray(memo.filters)) return;
  const byHand = normalizeLines(memo.hiddenRows.filter((line: unknown): line is LineRange => Array.isArray(line) && line.length === 2 && line.every(Number.isInteger)));
  // Where rows came or went the filter lies elsewhere, and so do they
  const ranges = new Set<unknown>(memo.filters);
  const same: SelectionRange[] = sheetFilters(out).flatMap(({ range }) => (ranges.has(rangeToA1(range)) ? [range] : []));
  if (same.length === 0 || byHand.length === 0) return;
  const inFilter = linesOf([...hiddenRows].filter((row) => hasLine(byHand, row)).sort((a, b) => a - b)).flatMap(([from, to]) =>
    same.flatMap(({ start, end }): LineRange[] => (from <= end.row && to > start.row ? [[Math.max(from, start.row + 1), Math.min(to, end.row)]] : []))
  );
  if (inFilter.length > 0) out.hiddenRows = normalizeLines([...(out.hiddenRows ?? []), ...inFilter]);
}

/** Whether the sheet's parts are what was written, to the letter: only then is what `keepDetails` kept still true. */
export const isUnchanged = (sheet: SheetReading, text: string): boolean => typeof sheet.memo?.hash === 'string' && sheet.memo.hash === hashOf([text, ...sheet.related]);

/** What a memo has of a sheet. `unchanged` as `isUnchanged()` says, once everything is read. */
export function recall(sheet: SheetReading, memo: SheetMemo, unchanged: boolean): void {
  const { out } = sheet;
  // A pivot table is where its formula is
  const pivots = [...sheet.pivots.values()].filter(({ cell: { row, col } }) => {
    const key = `${row}:${col}`;
    return hasOwn(out.cells, key) && /^=(GROUPBY|PIVOTBY)\(/i.test(out.cells[key].rawValue);
  });
  if (pivots.length > 0) out.pivots = pivots.map((p) => ({ ...p, name: p.name ?? `PivotTable${++sheet.book.pivots}` }));
  // One that has cells now is not only its viewer's any more
  if (memo.local === true && Object.keys(out.cells).length === 0) out.local = true;
  const lists = out as unknown as Record<string, Array<{ id: string }> | undefined>;
  for (const key of RECALLED) {
    const before: unknown = unchanged ? memo.lists?.[key] : undefined;
    const list = lists[key];
    if (Array.isArray(before)) {
      lists[key] = before as Array<{ id: string }>;
      sheet.book.report.forget(sheet.name, KNOWN_BETTER[key]);
    } else if (list && isRecord(memo.ids)) lists[key] = recallIds(list, memo.ids[key], PLACES[key] as (item: { id: string }) => string);
  }
  if (out.comments && Array.isArray(memo.comments)) out.comments = recallComments(out.comments, memo.comments, memo.id);
  recallHiddenRows(sheet, memo);
  if (Array.isArray(memo.unfiltered)) {
    const known = new Set<unknown>(memo.unfiltered);
    storeSheetFilters(out, sheetFilters(out).filter((f) => f.columns.length > 0 || !known.has(f.table)));
  }
}
