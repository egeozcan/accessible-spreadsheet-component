/**
 * Computes the workbook to write. The engine keeps far more of a cell than
 * the file does, and running out of memory can't be caught: so the cells are
 * counted before, and what formulas take and do while it computes. It is one
 * step, in which nobody else gets a turn: `EvalLimitError` ends it, or
 * `EvalTimeoutError` when the time of all of the work is over (`Pace`), then
 * or when a chart is read.
 */
import { type HeadlessLoadOptions, HeadlessWorkbook } from '../../engine/headless.js';
import type { Workbook, WorkbookSheet } from '../../engine/workbook.js';
import type { Pace } from '../pace.js';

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

/**
 * A checked workbook computed, without the cells that have nothing but a format:
 * no formula can tell them from cells that aren't there.
 */
export async function compute(workbook: Workbook, options: HeadlessLoadOptions, pace: Pace): Promise<HeadlessWorkbook> {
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
  return HeadlessWorkbook.compute(
    { ...workbook, sheets },
    // The deadline is later by every pause there is until it is looked at
    { ...options, maxBytes: Math.min(NO_LIMIT, budget.left), maxSteps: budget.stepsLeft, deadline: () => pace.deadline }
  );
}
