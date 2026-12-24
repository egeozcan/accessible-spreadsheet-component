/**
 * What a workbook has that the file format has no place for, kept in a part
 * of its own (`customXml`), as Office programs keep what others add. Excel
 * carries that part along without looking into it, so it has nothing in it
 * that a person wrote: what is deleted in Excel would still be in the file.
 * Ids, sizes, kinds of things and a hash of each whole sheet are all there
 * is, unless the host asks for more (`keepDetails`). What belongs to the
 * things on a sheet is used only while the file's own parts are byte for
 * byte what was written with it. The part is as untrusted as the rest: what
 * comes from it goes through `parseWorkbook()` too.
 */
import type { CellCoord, NumberFormatOptions, SheetPivot } from '../types.js';
import type { WorkbookSheet } from '../engine/workbook.js';
import type { LineRange } from '../utils/line-ranges.js';
import type { FormatMemo } from './number-formats.js';
import { XML_HEADER } from './xml.js';

export const NAMESPACE = 'urn:y11n-spreadsheet:workbook';

/** What a file doesn't say of a comment, or says otherwise. */
export interface CommentMemo {
  id: string;
  cell?: CellCoord;
  edited?: string;
  parent?: string | null;
  resolved?: boolean;
  /** Its author's id is the author's name */
  named?: true;
}

/** A pivot table, whose formula and number formats the file has: without its name, which the formula doesn't give. */
export type PivotMemo = Omit<SheetPivot, 'name'> & { name?: string };

/** Lists of a sheet whose ids the file has no place for. */
export const RECALLED = ['charts', 'sparklines', 'conditionalFormats', 'merges', 'validations', 'slicers', 'scenarios'] as const;
export type RecalledList = (typeof RECALLED)[number];

export interface SheetMemo {
  id: string;
  rows: number;
  cols: number;
  local?: true;
  /** Of the text of the sheet's parts */
  hash: string;
  pivots?: PivotMemo[];
  comments?: CommentMemo[];
  /** Rows hidden by hand, on a sheet with filters: the file has them together with those of the filters */
  hiddenRows?: LineRange[];
  /** Ids of the tables that have a filter in the file but not here */
  unfiltered?: string[];
  /** The ids of what is in each list, in its order */
  ids?: Partial<Record<RecalledList, string[]>>;
  /** With `keepDetails`: the lists as they were */
  lists?: Pick<WorkbookSheet, RecalledList>;
}

export interface Memo {
  calcLocale?: string;
  /** The number of the sheet each defined name is relative to, in the order of the file */
  names?: Array<number | null>;
  formats?: FormatMemo;
  /** Ids by the number tables have in the file, from 1 */
  tables?: string[];
  /** By the number (`sheetId`) sheets have in the file, from 1 */
  sheets: SheetMemo[];
}

/** A number format without what a person may have written: symbols and codes. Null when it needs them. */
export function plainFormat(options: NumberFormatOptions | null): NumberFormatOptions | null {
  return options && Object.entries(options).every(([key, value]) => key === 'type' || typeof value !== 'string') ? options : null;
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
