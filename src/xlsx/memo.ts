/**
 * What a workbook has that the file format has no place for, kept in a part
 * of its own (`customXml`), as Office programs keep what others add. Excel
 * carries that part along without looking into it, so it has nothing in it
 * that a person wrote: what is deleted in Excel would still be in the file.
 * Ids, places, sizes and kinds of things are all there is, unless the host
 * asks for more (`keepDetails`): not even a hash, by which someone could try
 * out what a deleted value was. So nothing tells whether a sheet is still
 * what was written, and each thing is looked for by what the file says of
 * it (`read/recall.ts`). The part is as untrusted as the rest: what comes
 * from it goes through `parseWorkbook()` too.
 */
import { type CellCoord, type NumberFormatOptions, type SelectionRange, type SheetPivot, coordToRef } from '../types.js';
import { rangeToA1 } from '../utils/conditional-format.js';
import type { WorkbookSheet } from '../engine/workbook.js';
import type { LineRange } from '../utils/line-ranges.js';
import type { FormatMemo } from './number-formats.js';
import { XML_HEADER } from './xml.js';

export const NAMESPACE = 'urn:y11n-spreadsheet:workbook';

/** What a file doesn't say of a comment, or says otherwise; there is none for one whose id is a GUID and that is what the file says. */
export interface CommentMemo {
  /** Its id in the file is this, or made from it (`commentGuid`) */
  id: string;
  /** The cell it has here, and the one it was written at */
  cell?: [here: string, inFile: string];
  edited?: string;
  /** Null begins a thread of its own at a cell with another one */
  parent?: string | null;
  /** Of a thread at a cell with others that are open */
  resolved?: true;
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
  /** With `keepDetails`: of the text of the sheet's parts, whose texts `lists` has anyway */
  hash?: string;
  pivots?: PivotMemo[];
  comments?: CommentMemo[];
  /** Rows hidden by hand, on a sheet with filters: the file has them together with those of the filters */
  hiddenRows?: LineRange[];
  /** With `hiddenRows`: the ranges of the filters */
  filters?: string[];
  /** That charts and slicers can be changed where comments can has been said */
  allowComments?: true;
  /** Ids of the tables that have a filter in the file but not here */
  unfiltered?: string[];
  /** The ids of what is in each list and where the file has it, in its order */
  ids?: Partial<Record<RecalledList, Array<[id: string, place: string]>>>;
  /** With `keepDetails`: the lists as they were */
  lists?: Pick<WorkbookSheet, RecalledList>;
}

export interface Memo {
  calcLocale?: string;
  /** With `keepDetails`: the number of the sheet each defined name is relative to, in the order of the file */
  names?: Array<number | null>;
  formats?: FormatMemo;
  /** Ids by the number tables have in the file, from 1 */
  tables?: string[];
  /** By the number (`sheetId`) sheets have in the file, from 1 */
  sheets: SheetMemo[];
}

/** Where something is, for `SheetMemo.ids`. */
export const placeOfCell = (cell: CellCoord): string => coordToRef(cell);
/** The first of its ranges, in whatever order a file has them */
export const placeOfRanges = (ranges: readonly SelectionRange[]): string =>
  rangeToA1(ranges.reduce((a, b) => (b.start.row < a.start.row || (b.start.row === a.start.row && b.start.col < a.start.col) ? b : a)));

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
