/**
 * What a workbook has that the file format has no place for, kept in a part
 * of its own (`customXml`), as Office programs keep what others add. A
 * sheet's lists of objects are taken from it only while the file's own
 * parts are byte for byte what was written with it; whatever another program
 * changed is read from the file. It is as untrusted as the rest: what comes
 * from it goes through `parseWorkbook()` too.
 */
import type { ConditionalFormatRule, SheetChart, SheetPivot, SheetSparkline } from '../types.js';
import { isRecord } from '../objects/collection.js';
import { hasOwn } from '../utils/json.js';
import type { FormatMemo } from './number-formats.js';
import type { PackageReader, PackageWriter, Relation } from './package.js';
import { XML_HEADER, element, escapeText, parseXml } from './xml.js';

const NAMESPACE = 'urn:y11n-spreadsheet:workbook';
const ITEM_ID = '{6B8F2B0E-3C64-4C0B-9E57-0D4B5A1F7C21}';

export interface SheetMemo {
  id: string;
  rows: number;
  cols: number;
  local?: true;
  /** Of the text of the parts the lists below were written to */
  hash: string;
  tables?: Array<{ name: string; id: string }>;
  pivots?: SheetPivot[];
  charts?: SheetChart[];
  sparklines?: SheetSparkline[];
  conditionalFormats?: ConditionalFormatRule[];
}

export interface Memo {
  calcLocale?: string;
  /** The id of the sheet each defined name is relative to, by its name in the file */
  names?: Record<string, string | null>;
  formats?: FormatMemo;
  /** By the sheet's name */
  sheets: Record<string, SheetMemo>;
}

/** A hash of 53 bits (cyrb53) of XML parts, without their header: tells whether they are the ones that were written, not who wrote them. */
export function hashOf(texts: Iterable<string>): string {
  let a = 0xdeadbeef;
  let b = 0x41c6ce57;
  for (const text of texts) {
    for (let i = text.startsWith(XML_HEADER) ? XML_HEADER.length : 0; i < text.length; i++) {
      const c = text.charCodeAt(i);
      a = Math.imul(a ^ c, 2654435761);
      b = Math.imul(b ^ c, 1597334677);
    }
    a = Math.imul(a ^ 0x100, 2654435761);
  }
  a = Math.imul(a ^ (a >>> 16), 2246822507) ^ Math.imul(b ^ (b >>> 13), 3266489909);
  b = Math.imul(b ^ (b >>> 16), 2246822507) ^ Math.imul(a ^ (a >>> 13), 3266489909);
  return (4294967296 * (2097151 & b) + (a >>> 0)).toString(36);
}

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

/** The memo among a workbook's `customXml` parts; the relations that are something else stay unread. */
export async function readMemo(pkg: PackageReader, relations: Relation[]): Promise<Memo | null> {
  for (const { target } of relations.filter((r) => r.type === 'customXml').slice(0, 100)) {
    const seen = pkg.seen.has(target.toLowerCase());
    const text = await pkg.text(target);
    if (text?.slice(0, 500).includes(`"${NAMESPACE}"`)) {
      for (const { target: properties } of await pkg.relations(target)) pkg.mark(properties);
      try {
        const memo: unknown = JSON.parse(parseXml(text).text);
        if (isRecord(memo) && isRecord(memo.sheets)) return memo as unknown as Memo;
      } catch {
        // Changed by someone: as if it weren't there
      }
      return null;
    }
    if (!seen) pkg.seen.delete(target.toLowerCase());
  }
  return null;
}

export function sheetMemo(memo: Memo | null, name: string): SheetMemo | undefined {
  if (!memo || !hasOwn(memo.sheets, name)) return undefined;
  const sheet: unknown = memo.sheets[name];
  return isRecord(sheet) ? (sheet as unknown as SheetMemo) : undefined;
}
