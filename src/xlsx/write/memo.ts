/** Writes our own part of a file (`../memo.ts`). */
import { isObjectId } from '../../objects/kind.js';
import { type Memo, type PivotMemo, type SheetMemo, NAMESPACE, RECALLED, plainFormat } from '../memo.js';
import { jsonEqual } from '../../utils/json.js';
import type { SheetPivot } from '../../types.js';
import { element, escapeText } from '../xml.js';
import type { PackageWriter } from './package.js';
import type { SheetWriting } from './sheet.js';

const ITEM_ID = '{6B8F2B0E-3C64-4C0B-9E57-0D4B5A1F7C21}';

export async function writeMemo(pkg: PackageWriter, book: string, memo: Memo): Promise<void> {
  const path = pkg.path('customXml/item#.xml');
  await pkg.add(path, 'application/xml', element('workbook', { xmlns: NAMESPACE, version: 1 }, escapeText(JSON.stringify(memo))));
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
 * @param hash - Of the sheet's parts
 * @param whole - Keep everything as it is, also what a person wrote
 */
export function sheetMemoOf(target: SheetWriting, hash: string, whole: boolean): SheetMemo {
  const { sheet, comments, unfiltered } = target;
  const { id, rows, cols, local, hiddenRows, filter, tableFilters } = sheet;
  const memo: SheetMemo = { id, rows, cols, hash };
  if (local) memo.local = local;
  if (comments.length > 0) memo.comments = comments;
  if (unfiltered.length > 0) memo.unfiltered = unfiltered;
  if (hiddenRows && (filter ?? tableFilters)) memo.hiddenRows = hiddenRows;
  if (sheet.pivots) memo.pivots = whole ? sheet.pivots : sheet.pivots.map((pivot) => pivotMemo(pivot, target));
  for (const key of RECALLED) {
    const list = sheet[key];
    if (!list) continue;
    if (whole) memo.lists = { ...memo.lists, [key]: list };
    // Some ids may be any text
    else if (list.every((item) => isObjectId(item.id))) memo.ids = { ...memo.ids, [key]: list.map((item) => item.id) };
  }
  return memo;
}

function pivotMemo({ name, ...pivot }: SheetPivot, target: SheetWriting): PivotMemo {
  const plain = { ...pivot, valueFormats: pivot.valueFormats.map(plainFormat), labelFormats: pivot.labelFormats.map(plainFormat) };
  // Without a name of its own it is called what reading it calls it
  if (name !== `PivotTable${++target.book.pivots}` || !jsonEqual(plain, pivot)) target.add('pivot-details', { ...pivot.cell, name });
  return plain;
}
