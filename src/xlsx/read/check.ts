/**
 * Checks what was read as any stored workbook is (`parseWorkbook()`), and
 * leaves out what isn't allowed: a file may say anything.
 *
 * One check of everything takes as long as the workbook is large, and tells
 * of the first hundred problems only. So each kind of thing on each sheet is
 * checked by itself, once: where that finds a problem each thing of the kind
 * is checked alone, and what is left is checked together again, for what is
 * only wrong between two of them. Whatever a file has, nothing is checked
 * more than `ROUNDS` + 2 times.
 */
import { DEFAULT_WORKBOOK_LIMITS, type Workbook, type WorkbookLimits, type WorkbookSheet, WorkbookError, parseWorkbook, requiredVersion } from '../../engine/workbook.js';
import type { SelectionRange, WorkbookCell } from '../../types.js';
import { isRecord } from '../../objects/collection.js';
import { XlsxError } from '../errors.js';
import type { Pace } from '../pace.js';
import type { Report, XlsxReportCode } from '../report.js';
import { foldCase } from '../../engine/values.js';

/** How often a list is checked for what is wrong between two of its things, before all of it is left out */
const ROUNDS = 5;
/** Cells checked at once */
const CELLS = 5000;

const REPAIRS = {
  conditionalFormats: 'conditional-formats', tables: 'tables', charts: 'charts', sparklines: 'sparklines', pivots: 'pivot-tables', filter: 'filters', tableFilters: 'filters',
  protection: 'protection-options', colWidths: 'column-widths', defaultColWidth: 'column-widths', rowHeights: 'row-heights', defaultRowHeight: 'row-heights', hiddenRows: 'hidden-rows', hiddenCols: 'hidden-columns',
  merges: 'merges', validations: 'validations', comments: 'comments', slicers: 'slicers', scenarios: 'scenarios', frozenRows: 'view-options', frozenCols: 'view-options',
} as const satisfies Partial<Record<keyof WorkbookSheet, XlsxReportCode>>;
type Field = keyof typeof REPAIRS;

type Fields = Partial<Record<Field, unknown>>;

class Check {
  constructor(
    private readonly _limits: Partial<WorkbookLimits>,
    private readonly _report: Report,
    private readonly _pace: Pace
  ) {}

  /** The workbook as it is stored. */
  async workbook(book: Workbook): Promise<Workbook> {
    const { _pace: pace } = this;
    const sheets: WorkbookSheet[] = [];
    await pace.each(book.sheets, async (sheet) => void sheets.push(await this._sheet(sheet)));
    // What has to be unique in all of it: sheets, tables and names
    const shells = sheets.map(({ id, name, rows, cols, tables }): WorkbookSheet => ({ id, name, rows, cols, cells: {}, ...(tables ? { tables } : {}) }));
    const names = await this._names(book, shells);
    await pace.pause();
    const { calcLocale, protection } = book;
    const checked = this._parse({ sheets: shells, names, ...(protection ? { protection } : {}), ...(this._isLocale(calcLocale) ? { calcLocale } : {}) });
    if (!checked.names?.length) delete checked.names;
    return { ...checked, sheets, version: requiredVersion(sheets) };
  }

  /** A workbook that has nothing else that could be wrong with it. */
  private _parse(book: Partial<Workbook>): Workbook {
    try {
      return parseWorkbook({ format: 'y11n-workbook', version: 1, ...book }, this._limits);
    } catch (error) {
      throw error instanceof WorkbookError ? new XlsxError('invalid-workbook', error.message, error.message, error) : error;
    }
  }

  private _isLocale(calcLocale: string | undefined): boolean {
    if (calcLocale === undefined) return false;
    try {
      return parseWorkbook({ format: 'y11n-workbook', version: 1, sheets: [{ id: 's', name: 's', rows: 1, cols: 1 }], calcLocale }).calcLocale === calcLocale;
    } catch {
      return false;
    }
  }

  /** Try some of a sheet by itself: how it is stored, or what is wrong with it. */
  private _try({ name, rows, cols }: WorkbookSheet, fields: Fields): WorkbookSheet | WorkbookError {
    try {
      return parseWorkbook({ format: 'y11n-workbook', version: 1, sheets: [{ id: 's', name, rows, cols, ...fields }] }, this._limits).sheets[0];
    } catch (error) {
      if (error instanceof WorkbookError) return error;
      throw error;
    }
  }

  private async _sheet(sheet: WorkbookSheet): Promise<WorkbookSheet> {
    const { id, name, rows, cols, cells, local } = sheet;
    const { _pace: pace } = this;
    const out: WorkbookSheet = { ...this._parse({ sheets: [{ id, name, rows, cols, cells: {}, ...(local === true ? { local } : {}) }] }).sheets[0], cells: await this._cells(sheet, cells) };
    // The filters of tables go by the tables
    let tables: unknown;
    await pace.each(Object.keys(REPAIRS) as Field[], async (field) => {
      if (sheet[field] === undefined) return;
      await pace.pause();
      const checked = await this._field(sheet, field, field === 'tableFilters' ? { tables, filter: out.filter } : {});
      if (field === 'tables') tables = checked?.tables;
      if (field === 'tableFilters' && checked) {
        delete out.filter;
        Object.assign(out, { ...(checked.filter ? { filter: checked.filter } : {}), ...(checked.tableFilters ? { tableFilters: checked.tableFilters } : {}) });
      } else if (checked?.[field] !== undefined) Object.assign(out, { [field]: checked[field] });
    });
    return out;
  }

  /** The cells, some at a time. */
  private async _cells(sheet: WorkbookSheet, cells: Record<string, WorkbookCell>): Promise<Record<string, WorkbookCell>> {
    const { _pace: pace } = this;
    const out: Record<string, WorkbookCell> = {};
    let some: Record<string, WorkbookCell> = {};
    let count = 0;
    const flush = async () => {
      const checked = this._parse({ sheets: [{ id: 's', name: sheet.name, rows: sheet.rows, cols: sheet.cols, cells: some }] }).sheets[0].cells;
      // Bound: CELLS at a time
      for (const key in checked) out[key] = checked[key];
      some = {};
      count = 0;
      if (pace.step(CELLS)) await pace.pause();
    };
    // Bound: CELLS, then `flush()` pauses
    for (const key in cells) {
      some[key] = cells[key];
      // One of the two is there from here on
      delete cells[key];
      if (++count === CELLS) await flush();
    }
    if (count > 0) await flush();
    return out;
  }

  /** One field of a sheet as it is stored, without what isn't allowed. */
  private async _field(sheet: WorkbookSheet, field: Field, context: Fields): Promise<WorkbookSheet | null> {
    const { _pace: pace, _report: report } = this;
    const code = REPAIRS[field];
    let value: unknown = sheet[field];
    let checked = this._try(sheet, { ...context, [field]: value });
    if (!(checked instanceof WorkbookError)) return checked;
    if (Array.isArray(value) && !['hiddenRows', 'hiddenCols'].includes(field)) {
      let list: unknown[] = [];
      const gone = (item: unknown) => {
        const { name, range } = (isRecord(item) ? item : {}) as { name?: unknown; range?: SelectionRange };
        report.add(code, sheet.name, { ...range?.start, name: typeof name === 'string' ? name : undefined });
      };
      await pace.each(value as unknown[], (item) => {
        if (this._try(sheet, { ...context, [field]: [item] }) instanceof WorkbookError) gone(item);
        else list.push(item);
      }, 20);
      value = list;
      for (let round = 0; round < ROUNDS; round++) {
        if (pace.step(20 * list.length)) await pace.pause();
        checked = this._try(sheet, { ...context, [field]: list });
        if (!(checked instanceof WorkbookError)) return checked;
        const at = new Set(checked.problems.map(({ path }) => Number(/^sheets\[0\]\.\w+\[(\d+)\]/.exec(path)?.[1] ?? -1)));
        if (at.has(-1)) break;
        list = list.filter((item, i) => !at.has(i) || (gone(item), false));
      }
      report.add(code, sheet.name, { count: list.length });
    } else report.add(code, sheet.name);
    checked = this._try(sheet, context);
    return checked instanceof WorkbookError ? null : checked;
  }

  /** The names that can be, and those of tables only once. */
  private async _names({ names }: Workbook, sheets: readonly WorkbookSheet[]): Promise<Workbook['names']> {
    const taken = new Set(sheets.flatMap((s) => (s.tables ?? []).map((t) => foldCase(t.name))));
    const shells = sheets.map(({ id, name, rows, cols }): WorkbookSheet => ({ id, name, rows, cols, cells: {} }));
    const out: NonNullable<Workbook['names']> = [];
    const most = this._limits.names ?? DEFAULT_WORKBOOK_LIMITS.names;
    await this._pace.each(
      names ?? [],
      (name) => {
        try {
          if (out.length >= most || taken.has(foldCase(name.name))) throw new WorkbookError([]);
          out.push(...(parseWorkbook({ format: 'y11n-workbook', version: 1, sheets: shells, names: [name] }, this._limits).names ?? []));
          taken.add(foldCase(name.name));
        } catch (error) {
          if (!(error instanceof WorkbookError)) throw error;
          this._report.add('names', undefined, { name: name.name });
        }
      },
      20 + sheets.length
    );
    return out;
  }
}

/** The workbook as `parseWorkbook()` gives it back, without what it wouldn't. Its cells are gone after that. */
export function checkWorkbook(workbook: Workbook, limits: Partial<WorkbookLimits>, report: Report, pace: Pace): Promise<Workbook> {
  return new Check(limits, report, pace).workbook(workbook);
}
