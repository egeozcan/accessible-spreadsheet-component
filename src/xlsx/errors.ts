import type { XlsxLimitStrings } from '../i18n/ns/xlsx.js';

/** Why a file can't be read, or a workbook not be written. */
export type XlsxErrorCode =
  /** Not a zip archive, so not an `.xlsx` file */
  | 'not-a-zip'
  /** A zip archive with something else in it */
  | 'not-xlsx'
  /** The old binary format of Excel 97-2003 */
  | 'xls'
  /** The binary format of newer Excel versions */
  | 'xlsb'
  /** Protected with a password to open it */
  | 'encrypted'
  /** Cut off, or changed since it was written */
  | 'damaged'
  /** Beyond the limits (`XlsxLimits`, `WorkbookLimits`) */
  | 'too-large'
  /** The result, or the workbook to write, is not a valid workbook; `cause` has the problems */
  | 'invalid-workbook';

/** A limit a file is over: `name` as in `XlsxLimits`, and what it is. */
export interface XlsxLimitReached {
  name: keyof XlsxLimitStrings;
  most: number;
}

/** Thrown by `readXlsx()` and `writeXlsx()`. */
export class XlsxError extends Error {
  /**
   * @param code - What is wrong, for a program
   * @param message - What is wrong, for the person who chose the file
   * @param detail - Where exactly, for a developer (English)
   * @param limit - With `too-large`: which limit it is, when it is one of `XlsxLimits`
   */
  constructor(
    readonly code: XlsxErrorCode,
    message: string,
    readonly detail: string = message,
    readonly cause?: unknown,
    readonly limit?: XlsxLimitReached
  ) {
    super(message);
    this.name = 'XlsxError';
  }
}

export function damaged(what: string): XlsxError {
  return new XlsxError('damaged', `The file is damaged: ${what}`);
}

export function tooLarge(what: string, limit?: XlsxLimitReached): XlsxError {
  return new XlsxError('too-large', `The file is too large: ${what}`, undefined, undefined, limit);
}
