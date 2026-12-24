/**
 * What a workbook has that the file format has no place for, kept in a part
 * of its own (`customXml`), as Office programs keep what others add. Excel
 * carries that part along without looking into it, and may have changed
 * anything since: moved sheets, put rows in, written over cells. What is
 * looked up by its place may be given to something else then. So without
 * `keepDetails` there is only what does no harm when it is wrong: the
 * calculation locale, and the ids of sheets and objects.
 *
 * With `keepDetails` there is the rest too, with a hash of the parts it
 * belongs to: it counts only while they are, to the letter, what was
 * written. Without it there is not even a hash, by which someone could try
 * out what a deleted value was, and nothing that a person wrote: what is
 * deleted in Excel would still be in the file.
 *
 * The part is as untrusted as the rest: what comes from it goes through
 * `parseWorkbook()` too.
 */
import { type CellCoord, type SelectionRange, coordToRef } from '../types.js';
import { rangeToA1 } from '../utils/conditional-format.js';
import type { WorkbookSheet } from '../engine/workbook.js';
import type { FormatMemo } from './number-formats.js';
import type { Pace } from './pace.js';
import { XML_HEADER } from './xml.js';

export const NAMESPACE = 'urn:y11n-spreadsheet:workbook';
const PIECE = 1 << 20;

/** Lists of a sheet whose ids the file has no place for. */
export const RECALLED = ['charts', 'sparklines', 'conditionalFormats', 'merges', 'validations', 'slicers', 'scenarios', 'pivots'] as const;
export type RecalledList = (typeof RECALLED)[number];

/** A sheet but for its cells, and what goes by other names in a file. */
export type KeptSheet = Omit<WorkbookSheet, 'id' | 'name' | 'cells' | 'meta'>;

export interface SheetMemo {
  id: string;
  /** The ids of what is in each list and where the file has it, in its order */
  ids?: Partial<Record<RecalledList, Array<[id: string, place: string]>>>;
  /** Ids of comments: the file has others made from them (`commentGuid`) */
  comments?: string[];
  /** With `keepDetails` */
  kept?: {
    /** Of the text of the sheet's parts */
    hash: string;
    sheet: KeptSheet;
    /** The cells of pivot tables, whose number formats the file has as those of the cells */
    pivots?: string[];
  };
}

export interface Memo {
  calcLocale?: string;
  /** Ids by the number tables have in the file, from 1 */
  tables?: string[];
  /** By the number (`sheetId`) sheets have in the file, from 1 */
  sheets: SheetMemo[];
  /** With `keepDetails` */
  kept?: {
    /** The number of the sheet each defined name is relative to, in the order of the file */
    names?: Array<number | null>;
    /** Formats that are others when their codes are read by themselves, and the hash of the part of the file with the codes */
    formats?: FormatMemo;
    styles?: string;
  };
}

/** Where something is, for `SheetMemo.ids`. */
export const placeOfCell = (cell: CellCoord): string => coordToRef(cell);
/** The first of its ranges, in whatever order a file has them */
export const placeOfRanges = (ranges: readonly SelectionRange[]): string =>
  rangeToA1(ranges.reduce((a, b) => (b.start.row < a.start.row || (b.start.row === a.start.row && b.start.col < a.start.col) ? b : a)));

/** A hash of 53 bits (cyrb53) of XML parts, however they are cut into pieces: tells whether they are the ones that were written, not who wrote them. */
export class PartsHash {
  private _a = 0xdeadbeef;
  private _b = 0x41c6ce57;

  /** A piece of a part, or all of it. */
  add(text: string): void {
    let { _a: a, _b: b } = this;
    for (let i = 0; i < text.length; i++) {
      const c = text.charCodeAt(i);
      a = Math.imul(a ^ c, 2654435761);
      b = Math.imul(b ^ c, 1597334677);
    }
    this._a = a;
    this._b = b;
  }

  /** Whole parts, in slices: they may be as large as a file. Their headers don't count. */
  async parts(parts: Iterable<string>, pace: Pace): Promise<this> {
    for (const text of parts) {
      for (let at = text.startsWith(XML_HEADER) ? XML_HEADER.length : 0; at < text.length; at += PIECE) {
        this.add(text.slice(at, at + PIECE));
        if (pace.step(PIECE >> 6)) await pace.pause();
      }
      this.end();
    }
    return this;
  }

  /** The end of a part. */
  end(): void {
    this._a = Math.imul(this._a ^ 0x100, 2654435761);
  }

  toString(): string {
    let { _a: a, _b: b } = this;
    a = Math.imul(a ^ (a >>> 16), 2246822507) ^ Math.imul(b ^ (b >>> 13), 3266489909);
    b = Math.imul(b ^ (b >>> 16), 2246822507) ^ Math.imul(a ^ (a >>> 13), 3266489909);
    return (4294967296 * (2097151 & b) + (a >>> 0)).toString(36);
  }
}

export async function hashOf(parts: Iterable<string>, pace: Pace): Promise<string> {
  return (await new PartsHash().parts(parts, pace)).toString();
}
