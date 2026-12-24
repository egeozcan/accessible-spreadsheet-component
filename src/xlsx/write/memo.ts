/** Writes our own part of a file (`../memo.ts`). */
import { type Memo, NAMESPACE } from '../memo.js';
import { element, escapeText } from '../xml.js';
import type { PackageWriter } from './package.js';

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
