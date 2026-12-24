/** Writes our own part of a file (`../memo.ts`). */
import { type Memo, type SheetMemo, NAMESPACE, placeOfCell } from '../memo.js';
import { rangeToA1 } from '../../utils/conditional-format.js';
import { COST } from '../budget.js';
import { element, escapeText } from '../xml.js';
import type { Pace } from '../pace.js';
import type { PackageWriter } from './package.js';
import type { SheetWriting } from './sheet.js';

const ITEM_ID = '{6B8F2B0E-3C64-4C0B-9E57-0D4B5A1F7C21}';

export async function writeMemo(pkg: PackageWriter, book: string, memo: Memo, pace: Pace): Promise<void> {
  const path = pkg.path('customXml/item#.xml');
  // A sheet at a time: with `keepDetails` it is as large as the workbook without its cells
  async function* json(): AsyncGenerator<string> {
    const { sheets, ...rest } = memo;
    yield `<workbook xmlns="${NAMESPACE}" version="1">{"sheets":[`;
    for (const [i, sheet] of sheets.entries()) {
      await pace.pause();
      yield `${i > 0 ? ',' : ''}${escapeText(JSON.stringify(sheet))}`;
    }
    const more = JSON.stringify(rest);
    yield `]${more === '{}' ? '' : ','}${escapeText(more.slice(1))}</workbook>`;
  }
  await pkg.add(path, 'application/xml', json());
  pkg.relate(book, 'customXml', path);
  const properties = pkg.path('customXml/itemProps#.xml');
  const schema = 'http://schemas.openxmlformats.org/officeDocument/2006/customXml';
  await pkg.add(
    properties,
    'application/vnd.openxmlformats-officedocument.customXmlProperties+xml',
    element('ds:datastoreItem', { 'ds:itemID': ITEM_ID, 'xmlns:ds': schema }, element('ds:schemaRefs', {}, element('ds:schemaRef', { 'ds:uri': NAMESPACE })))
  );
  pkg.relate(path, 'customXmlProps', properties);
}

/**
 * What the memo has of a sheet.
 * @param hash - Of the sheet's parts, to keep everything as it is, also what a person wrote
 */
export function sheetMemoOf(target: SheetWriting, hash: string | null): SheetMemo {
  const { sheet, comments, ids, pivotCells, book } = target;
  const { id, name: _name, cells: _cells, meta: _meta, ...kept } = sheet;
  if (sheet.pivots) writePivots(target, hash !== null);
  const memo: SheetMemo = { id };
  if (Object.keys(ids).length > 0) memo.ids = ids;
  if (comments.length > 0) memo.comments = comments;
  if (hash !== null) {
    book.pace.budget.spend(pivotCells.length * COST.text);
    memo.kept = { hash, sheet: kept, ...(pivotCells.length > 0 ? { pivots: pivotCells.map(rangeToA1) } : {}) };
  }
  return memo;
}

/** Pivot tables are formulas in a file: what they have more than that is only in the memo. */
function writePivots(target: SheetWriting, whole: boolean): void {
  // Bound: `objectsPerSheet`
  for (const { id, name, cell, style, valueFormats, labelFormats } of target.sheet.pivots ?? []) {
    target.placed('pivots', id, placeOfCell(cell));
    // Without a name of its own it is called what reading it calls it
    const own = name !== `PivotTable${++target.book.pivots}` || style !== 'pivot' || [...valueFormats, ...labelFormats].some((format) => format);
    if (own && !whole) target.add('pivot-details', { ...cell, name });
  }
}
