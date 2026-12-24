/**
 * What a workbook has that the file format has no place for, kept in a part
 * of its own (`customXml`), as Office programs keep what others add. A
 * sheet's lists of objects are taken from it only while the file's own
 * parts are byte for byte what was written with it; whatever another program
 * changed is read from the file. It is as untrusted as the rest: what comes
 * from it goes through `parseWorkbook()` too.
 */
import type { ConditionalFormatRule, SheetChart, SheetPivot, SheetSparkline } from '../types.js';
import type { FormatMemo } from './number-formats.js';
import { XML_HEADER } from './xml.js';

export const NAMESPACE = 'urn:y11n-spreadsheet:workbook';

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
