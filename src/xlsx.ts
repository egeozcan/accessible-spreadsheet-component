/**
 * `y11n-spreadsheet/xlsx`: Excel files to and from a workbook. An entry of
 * its own, so only who uses it loads it, and reading and writing are each
 * loaded when first called; it needs no DOM and also runs in a worker or in
 * Node.
 */
import type { HeadlessLoadOptions } from './engine/headless.js';
import type { Workbook, WorkbookLimits } from './engine/workbook.js';
import { type BudgetLimits, Budget } from './xlsx/budget.js';
import { XlsxError, type XlsxLimitReached } from './xlsx/errors.js';
import { Pace } from './xlsx/pace.js';
import type { AbortSignalLike, BlobLike } from './xlsx/platform.js';
import type { FileBytes } from './xlsx/zip.js';
import { Report, type XlsxLocalization, type XlsxReportEntry, localization } from './xlsx/report.js';

export { XlsxError, type XlsxErrorCode, type XlsxLimitReached } from './xlsx/errors.js';
export type { XlsxReportCode, XlsxReportEntry, XlsxSeverity } from './xlsx/report.js';
export type { AbortSignalLike, BlobLike } from './xlsx/platform.js';
export type { Workbook, WorkbookLimits } from './engine/workbook.js';

/**
 * What reading or writing may cost, whatever the size of the file: `memory`
 * in bytes (700 MB) and `work` in steps (2 billion), both estimated the same way
 * on every machine, and `time` in milliseconds (60,000; 0 or `Infinity` for no
 * limit), the time the work itself runs on the one it is on.
 * A program with 1 GB of memory has room for the default.
 * Writing takes about 1 kB for each formula, so a workbook with more than
 * some 300,000 of them needs more `memory` than that.
 */
export type XlsxCosts = BudgetLimits;

/** Bounds for a file that may come from anyone. */
export interface XlsxLimits extends WorkbookLimits, XlsxCosts {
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

export interface WriteXlsxOptions extends XlsxOptions, Pick<HeadlessLoadOptions, 'functions' | 'sheetCells' | 'now'> {
  /** The name of the sheet to show when the file is opened. Default: the first */
  activeSheet?: string;
  limits?: Partial<WorkbookLimits & XlsxCosts>;
  /**
   * Keep what Excel has no place for, so that `readXlsx()` gives it back:
   * the size of the grid, which sheets are `local`, which rows are hidden by
   * hand, labels of rules, pivot tables with their formats, charts and rules
   * that go by a table, comments and all objects exactly as they were.
   * Default: `false`, and the report says what is lost. A sheet gets them
   * back only if it is as it was written, which a hash of its parts tells:
   * once another program has changed it, it is read as if this had not been
   * set. Has no effect when a name or table had to be renamed for Excel
   * (`renamed` in the report). Without it the file has only ids in a part of
   * its own: nothing a person wrote, nor a hash of it.
   *
   * This stores texts of the workbook a second time, in a part of the file
   * Excel doesn't show or change: names, comments, lists of allowed values,
   * rules, scenarios, titles. **They stay in the file after someone deletes
   * them in Excel**, for anyone who looks inside. Use it for files you store
   * and read again yourself, not for files you pass on.
   */
  keepDetails?: boolean;
}

export interface WriteXlsxResult {
  /** The file */
  bytes: FileBytes;
  /** What of the workbook is not in the file, or is there in another way */
  report: XlsxReportEntry[];
}

/** What a limit is counted in, where the message says it in something larger */
const UNITS: Partial<Record<XlsxLimitReached['name'], number>> = { unpackedBytes: 2 ** 20, memory: 1e6, time: 1000 };

/** Errors in the language of the person who chose the file. */
async function worded<T>(options: XlsxOptions, work: (l10n: XlsxLocalization) => Promise<T>, unexpected?: (error: unknown) => XlsxError): Promise<T> {
  const l10n = await localization(options.locale);
  try {
    return await work(l10n);
  } catch (error) {
    // Whatever it was in the middle of when it was told to stop
    if (options.signal?.aborted) throw options.signal.reason ?? new Error('Aborted');
    const known = error instanceof XlsxError ? error : unexpected?.(error);
    if (!known) throw error;
    const { code, detail, cause, limit } = known;
    const text = limit ? l10n.t(l10n.strings.limit[limit.name], { count: (limit.most / (UNITS[limit.name] ?? 1)).toLocaleString(l10n.tag, { maximumFractionDigits: 1 }) }) : l10n.t(l10n.strings.error[code]);
    throw new XlsxError(code, text, detail, cause, limit);
  }
}

/** Each half is loaded when it is asked for */
const reading = async () => await import('./xlsx/read/book.js');
const writing = async () => await import('./xlsx/write/book.js');

/** Whatever a file nobody foresaw does to us, it is the file that can't be read. */
const unreadable = (error: unknown) => new XlsxError('damaged', 'The file cannot be read', error instanceof Error ? error.message : String(error), error);

/**
 * Read an Excel file.
 *
 * Works in slices of about 20 ms, and stops between them when `signal` is
 * aborted; past `limits.time` it stops by itself. For files of many thousand
 * cells use a worker, and for files from strangers one that can be ended (see
 * "Files from strangers" in the README).
 *
 * @param input - The bytes of the file, or the `File` itself
 * @throws {XlsxError} If it can't be read
 */
export async function readXlsx(input: ArrayBuffer | Uint8Array | BlobLike, options: ReadXlsxOptions = {}): Promise<ReadXlsxResult> {
  const { limits = {}, unknownFunctions = 'keep', functions = [], hiddenSheets = 'include', signal, onProgress } = options;
  return worded(options, async (l10n) => {
    const pace = new Pace(signal, onProgress, new Budget(limits));
    pace.check();
    const data = 'arrayBuffer' in input ? await pace.wait(() => input.arrayBuffer()) : input;
    const bytes = data instanceof Uint8Array ? data : new Uint8Array(data);
    const report = new Report();
    const noAuthor = l10n.t(l10n.strings.noAuthor);
    const { readBook } = await pace.wait(reading);
    const { workbook, activeSheet } = await readBook(bytes, { limits, unknownFunctions, functions, hiddenSheets, noAuthor }, report, pace);
    return { workbook, activeSheet, report: report.entries(l10n) };
  }, unreadable);
}

/**
 * Write a workbook as an Excel file. It is computed first (`HeadlessWorkbook`),
 * so programs that don't calculate show its values too.
 *
 * Works in slices of about 20 ms, and stops between them when `signal` is
 * aborted. Computing the workbook is one step, though, in which `signal` is
 * not heard: `limits.time` ends that too, wherever it is, within a second or
 * so. For workbooks of many thousand cells or slow formulas use a worker.
 *
 * @param workbook - From `getWorkbook()`, or stored
 * @throws {XlsxError} With the code `invalid-workbook` if it isn't one
 */
export async function writeXlsx(workbook: Workbook, options: WriteXlsxOptions = {}): Promise<WriteXlsxResult> {
  const { limits = {}, activeSheet, keepDetails, functions, sheetCells, now, signal, onProgress } = options;
  return worded(options, async (l10n) => {
    const pace = new Pace(signal, onProgress, new Budget(limits));
    pace.check();
    const report = new Report();
    const { writeBook, xlsxWriteEn } = await pace.wait(writing);
    const bytes = await writeBook(workbook, { limits, activeSheet, keepDetails, functions, sheetCells, now }, report, pace);
    return { bytes, report: report.entries(l10n, xlsxWriteEn) };
  });
}
