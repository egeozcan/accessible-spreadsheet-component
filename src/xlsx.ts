/**
 * `y11n-spreadsheet/xlsx`: Excel files to and from a workbook. An entry of
 * its own, so only who uses it loads it, and reading and writing are each
 * loaded when first called; it needs no DOM and also runs in a worker or in
 * Node.
 */
import type { HeadlessLoadOptions } from './engine/headless.js';
import type { Workbook, WorkbookLimits } from './engine/workbook.js';
import { resolveLocalization } from './i18n/messages.js';
import { XlsxError } from './xlsx/errors.js';
import { Pace } from './xlsx/pace.js';
import type { AbortSignalLike, BlobLike } from './xlsx/platform.js';
import type { FileBytes } from './xlsx/zip.js';
import { Report, type XlsxReportEntry, xlsxStrings } from './xlsx/report.js';

export { XlsxError, type XlsxErrorCode, type XlsxLimitReached } from './xlsx/errors.js';
export type { XlsxReportCode, XlsxReportEntry, XlsxSeverity } from './xlsx/report.js';
export type { AbortSignalLike, BlobLike } from './xlsx/platform.js';
export type { Workbook, WorkbookLimits } from './engine/workbook.js';

/** Bounds for a file that may come from anyone. */
export interface XlsxLimits extends WorkbookLimits {
  /** Files in the archive (10,000) */
  entries: number;
  /** Bytes it may unpack to (256 MB) */
  unpackedBytes: number;
  /** How many times larger than packed a part of more than a megabyte may be (500) */
  ratio: number;
}

interface XlsxOptions {
  /** The language of the report and of errors, as a BCP 47 tag. Default: English */
  locale?: string;
  /** Stops the work: the promise rejects with the signal's reason */
  signal?: AbortSignalLike;
  /** Called with how much is done, from 0 to 1 */
  onProgress?: (done: number) => void;
}

export interface ReadXlsxOptions extends XlsxOptions {
  limits?: Partial<XlsxLimits>;
  /**
   * What to do with formulas that use functions there are none of: `keep`
   * (default) keeps them, showing `#NAME?`; `values` takes the values the
   * file has for them. Both are reported. Formulas that ask another program
   * or read a pivot table by its fields (`CUBEVALUE`, `RTD`, `GETPIVOTDATA`)
   * always become their values: nothing here could give them.
   */
  unknownFunctions?: 'keep' | 'values';
  /** Names of functions the grid has registered (`registerFunction()`), which are not unknown then */
  functions?: Iterable<string>;
  /** Sheets hidden in the file: `include` (default) shows them, `skip` leaves them out. Both are reported. */
  hiddenSheets?: 'include' | 'skip';
}

export interface ReadXlsxResult {
  /** For `loadWorkbook()`, or `HeadlessWorkbook.load()` */
  workbook: Workbook;
  /** The name of the sheet that was shown, for `activeSheet` */
  activeSheet: string;
  /** What of the file is not in the workbook, or is there in another way */
  report: XlsxReportEntry[];
}

export interface WriteXlsxOptions extends XlsxOptions, Pick<HeadlessLoadOptions, 'functions' | 'sheetCells' | 'now' | 'deadline'> {
  /** The name of the sheet to show when the file is opened. Default: the first */
  activeSheet?: string;
  limits?: Partial<WorkbookLimits>;
  /**
   * Keep what Excel has no place for, so that `readXlsx()` gives it back:
   * labels of rules, names of pivot tables, charts and rules that go by a
   * table, and all objects exactly as they were. Default: `false`, and the
   * report says what is lost. A sheet gets them back only if it is as it was
   * written, which a hash of its parts tells: once another program has
   * changed it, what the file itself says counts, with the ids of what is
   * still in its place. Has no effect when a name or table had to be renamed for Excel
   * (`renamed` in the report). Without it the file has only ids, places and
   * sizes in a part of its own: nothing a person wrote, nor a hash of it.
   *
   * This stores texts of the workbook a second time, in a part of the file
   * Excel doesn't show or change: names, lists of allowed values, rules,
   * scenarios, titles. **They stay in the file after someone deletes them in
   * Excel**, for anyone who looks inside. Use it for files you store and read
   * again yourself, not for files you pass on.
   */
  keepDetails?: boolean;
}

export interface WriteXlsxResult {
  /** The file */
  bytes: FileBytes;
  /** What of the workbook is not in the file, or is there in another way */
  report: XlsxReportEntry[];
}

/** Errors in the language of the person who chose the file. */
async function worded<T>(options: XlsxOptions, work: () => Promise<T>, unexpected?: (error: unknown) => XlsxError): Promise<T> {
  try {
    return await work();
  } catch (error) {
    const known = error instanceof XlsxError ? error : options.signal?.aborted ? undefined : unexpected?.(error);
    if (!known) throw error;
    const l10n = resolveLocalization(options.locale);
    const { code, detail, cause, limit } = known;
    const strings = xlsxStrings(l10n);
    const most = limit?.name === 'unpackedBytes' ? limit.most / 2 ** 20 : limit?.most;
    const text = limit ? l10n.t(strings.limit[limit.name], { count: most!.toLocaleString(l10n.tag, { maximumFractionDigits: 1 }) }) : l10n.t(strings.error[code]);
    throw new XlsxError(code, text, detail, cause, limit);
  }
}

/** Whatever a file nobody foresaw does to us, it is the file that can't be read. */
const unreadable = (error: unknown) => new XlsxError('damaged', 'The file cannot be read', error instanceof Error ? error.message : String(error), error);

/**
 * Read an Excel file.
 *
 * Works in slices of 20 ms, and stops between them when `signal` is aborted.
 * Two things are one step, however large the file: taking a part of it out of
 * the archive as text, and checking the result at the end (`parseWorkbook()`).
 * For files of many thousand cells use a worker.
 *
 * @param input - The bytes of the file, or the `File` itself
 * @throws {XlsxError} If it can't be read
 */
export async function readXlsx(input: ArrayBuffer | Uint8Array | BlobLike, options: ReadXlsxOptions = {}): Promise<ReadXlsxResult> {
  const { limits = {}, unknownFunctions = 'keep', functions = [], hiddenSheets = 'include', signal, onProgress, locale } = options;
  return worded(options, async () => {
    const pace = new Pace(signal, onProgress);
    pace.check();
    const data = 'arrayBuffer' in input ? await input.arrayBuffer() : input;
    const bytes = data instanceof Uint8Array ? data : new Uint8Array(data);
    const report = new Report();
    const l10n = resolveLocalization(locale);
    const noAuthor = l10n.t(xlsxStrings(l10n).noAuthor);
    const { readBook } = await import('./xlsx/read/book.js');
    const { workbook, activeSheet } = await readBook(bytes, { limits, unknownFunctions, functions, hiddenSheets, noAuthor }, report, pace);
    return { workbook, activeSheet, report: report.entries(locale) };
  }, unreadable);
}

/**
 * Write a workbook as an Excel file. It is computed first (`HeadlessWorkbook`),
 * so programs that don't calculate show its values too.
 *
 * Writing works in slices of 20 ms, and stops between them when `signal` is
 * aborted. Checking the workbook and computing it before that are one step
 * each: `deadline` limits how long computing may take, and for workbooks of
 * many thousand cells or slow formulas use a worker.
 *
 * @param workbook - From `getWorkbook()`, or stored
 * @throws {XlsxError} With the code `invalid-workbook` if it isn't one
 */
export async function writeXlsx(workbook: Workbook, options: WriteXlsxOptions = {}): Promise<WriteXlsxResult> {
  const { limits = {}, activeSheet, keepDetails, functions, sheetCells, now, deadline, signal, onProgress, locale } = options;
  return worded(options, async () => {
    const pace = new Pace(signal, onProgress);
    pace.check();
    const report = new Report();
    const { writeBook } = await import('./xlsx/write/book.js');
    const bytes = await writeBook(workbook, { limits, activeSheet, keepDetails, functions, sheetCells, now, deadline }, report, pace);
    return { bytes, report: report.entries(locale) };
  });
}
