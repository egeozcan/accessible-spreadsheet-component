/**
 * Computes a workbook: the one to write, for the values of its formulas, and
 * one that was read, where a filter goes by a formula. The engine keeps far
 * more of a cell than the file does, and running out of memory can't be caught: so the cells are
 * counted before, and what formulas take and do while it computes. It is one
 * step, in which nobody else gets a turn, and ends as any other when there is
 * too much (`overLimit()`).
 */
import { EvalLimitError, EvalTimeoutError } from '../engine/formula-engine.js';
import { type HeadlessLoadOptions, HeadlessWorkbook } from '../engine/headless.js';
import type { Workbook, WorkbookSheet } from '../engine/workbook.js';
import { type XlsxError, tooLarge } from './errors.js';
import type { Pace } from './pace.js';

/** About how many bytes cells take */
const TAKES = {
  /** A cell of the checked copy, and its format */
  stored: 100,
  format: 100,
  /** One with a value while it is computed */
  value: 300,
} as const;

/** The most formulas may take: more than there is of memory is no limit */
const NO_LIMIT = 1e15;

/** What is said when computing was too much; undefined for any other error. */
export function overLimit(error: unknown, { budget }: Pace): XlsxError | undefined {
  if (!(error instanceof EvalTimeoutError)) return undefined;
  const name = !(error instanceof EvalLimitError) ? 'time' : error.limit === 'bytes' ? 'memory' : 'work';
  return tooLarge(error.message, { name, most: budget.limits[name] });
}

/**
 * A checked workbook computed, without the cells that have nothing but a format:
 * no formula can tell them from cells that aren't there.
 *
 * @param share - How much of the time and the steps there are it may take
 */
export async function compute(workbook: Workbook, options: HeadlessLoadOptions, pace: Pace, share = 1): Promise<HeadlessWorkbook> {
  const { budget } = pace;
  const sheets: WorkbookSheet[] = [];
  await pace.each(workbook.sheets, async (sheet) => {
    const cells: WorkbookSheet['cells'] = {};
    for (const key in sheet.cells) {
      if (pace.step()) await pace.pause();
      const cell = sheet.cells[key];
      budget.spend(TAKES.stored + (cell.format ? TAKES.format : 0));
      if (cell.rawValue === '') continue;
      budget.spend(TAKES.value);
      cells[key] = cell;
    }
    sheets.push({ ...sheet, cells });
  });
  await pace.pause();
  const end = share < 1 ? Date.now() + budget.limits.time * share : Infinity;
  try {
    return HeadlessWorkbook.compute(
      { ...workbook, sheets },
      // The deadline is later by every pause there is until it is looked at
      { ...options, maxBytes: Math.min(NO_LIMIT, budget.left), maxSteps: budget.stepsLeft * share, deadline: () => Math.min(pace.deadline, end) }
    );
  } catch (error) {
    throw overLimit(error, pace) ?? error;
  }
}
