/**
 * Checks a workbook as `parseWorkbook()` does, some cells at a time: a
 * million of them in one step would keep a page, and an abort, waiting.
 */
import { DEFAULT_WORKBOOK_LIMITS, WorkbookError, type Workbook, type WorkbookLimits, type WorkbookSheet, parseWorkbook, requiredVersion } from '../../engine/workbook.js';
import { isRecord } from '../../objects/collection.js';
import { XlsxError, tooLarge } from '../errors.js';
import type { Pace } from '../pace.js';

/** Cells checked at once */
const CELLS = 5000;

type Json = Record<string, unknown>;

/** @param at - The place of the sheet, where it is the only one of `json` */
function parse(json: unknown, limits: Partial<WorkbookLimits> | undefined, at = 0): Workbook {
  try {
    return parseWorkbook(json, limits);
  } catch (error) {
    if (!(error instanceof WorkbookError)) throw error;
    const { message } = new WorkbookError(error.problems.map(({ path, message: text }) => ({ path: path.replace(/^sheets\[0\]/, `sheets[${at}]`), message: text })));
    throw new XlsxError('invalid-workbook', message, message, error);
  }
}

/** The workbook as it is stored. */
export async function checkWorkbook(json: unknown, limits: Partial<WorkbookLimits> | undefined, pace: Pace): Promise<Workbook> {
  const sheets: unknown = isRecord(json) ? json.sheets : undefined;
  const most = { ...DEFAULT_WORKBOOK_LIMITS, ...limits };
  /** Too large is told as such, with what there can be; the rest of what `parse()` says is for a developer */
  const atMost = (name: 'sheets' | 'rows' | 'cols' | 'cellsPerSheet' | 'cells', count: unknown, where = 'the workbook'): void => {
    if (typeof count === 'number' && count > most[name]) throw tooLarge(`${where} has more than ${most[name]} ${name === 'cellsPerSheet' ? 'cells' : name}`, { name, most: most[name] });
  };
  if (Array.isArray(sheets)) atMost('sheets', sheets.length);
  // What is no workbook is told as such at once
  if (!isRecord(json) || !Array.isArray(sheets) || !sheets.every((s) => isRecord(s) && isRecord(s.cells))) return parse(json, limits);
  const keys = (sheets as Json[]).map((s) => Object.keys(s.cells as Json));
  (sheets as Json[]).forEach(({ rows, cols }, at) => {
    const where = `sheets[${at}]`;
    atMost('rows', rows, where);
    atMost('cols', cols, where);
    atMost('cellsPerSheet', keys[at].length, where);
  });
  atMost('cells', keys.reduce((sum, list) => sum + list.length, 0));
  await pace.pause();
  const checked = parse({ ...json, sheets: (sheets as Json[]).map((s) => ({ ...s, cells: {} })) }, limits);
  const { format, version } = json;
  await pace.each(checked.sheets, async (sheet, at) => {
    const { id, name, rows, cols } = sheet;
    const given = (sheets as Json[])[at].cells as Json;
    // A new object: what is known of the empty one is no longer true
    const cells: WorkbookSheet['cells'] = {};
    for (let from = 0; from < keys[at].length; from += CELLS) {
      if (pace.step(CELLS)) await pace.pause();
      const some = Object.fromEntries(keys[at].slice(from, from + CELLS).map((key) => [key, given[key]]));
      Object.assign(cells, parse({ format, version, sheets: [{ id, name, rows, cols, cells: some }] }, limits, at).sheets[0].cells);
    }
    sheet.cells = cells;
  });
  return { ...checked, version: requiredVersion(checked.sheets) };
}
