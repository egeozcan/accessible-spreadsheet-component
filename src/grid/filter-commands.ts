/**
 * What users and the API do to the filters of the sheet shown: which one a
 * call means, evaluating criteria, and the undo step a change is. The grid
 * applies the step, shows the menu and keeps the filters (`SheetState`).
 */
import { filterCellMatches, filteredRows } from '../engine/filter.js';
import type { MessageParams } from '../i18n/messages.js';
import type { GridStrings } from '../i18n/strings.js';
import { findObject, inRange, sameRange } from '../objects/collection.js';
import { headerAndData, sameTableName } from '../tables/table.js';
import { type CellCoord, type CellData, type FilterChangeDetail, type FilterTarget, type GridData, type SelectionRange, type SheetTable, cellKey } from '../types.js';
import { rangeToA1 } from '../utils/conditional-format.js';
import { type FilterList, filterAt, filterChanges, filterDetail, filterOf, hiddenByFilters, sameFilters, withFilter } from './filters.js';
import type { FilterState } from './state-types.js';

/** Distinct displayed values of cells, and what each shows the reader where that differs. */
export interface DistinctValues {
  /** In ascending sort order; `''` is a blank cell */
  values: string[];
  labels: ReadonlyMap<string, string>;
}

/** The filter of one table, on any sheet: what a slicer changes. */
export interface TableFilter {
  /** Whether the user can't change it: the sheet is protected */
  readonly locked: boolean;
  /** The values of a column, given by its place in the table; `present`: those the other columns' criteria leave rows with */
  values(column: number): DistinctValues & { present: ReadonlySet<string> };
  /** The values kept, or null for all */
  kept(column: number): ReadonlySet<string> | null;
  /** Data rows no filter of the sheet hides */
  rowsShown(): number;
  /** Whether it was changed. What came of it isn't said, only that it couldn't be */
  keep(column: number, values: ReadonlySet<string> | null, source: 'user' | 'programmatic'): boolean;
}

export interface FilterHost {
  /** Name of the sheet when it isn't the one shown */
  readonly sheet?: string;
  readonly filters: FilterList;
  readonly tables: readonly SheetTable[];
  readonly cells: GridData;
  readonly rows: number;
  readonly active: CellCoord;
  readonly range: SelectionRange;
  isFilled(row: number, col: number): boolean;
  /** The distinct values of cells, as they are chosen from */
  distinct(cells: Iterable<{ key: string; cell: CellData | undefined }>): DistinctValues;
  /** The block of data around a cell, or null when there is none */
  blockAround(cell: CellCoord): SelectionRange | null;
  /** A range up to its last filled cell */
  clipped(range: SelectionRange): SelectionRange | null;
  t(key: keyof GridStrings, params?: MessageParams): string;
  announce(text: string): void;
  /** Whether the user can't filter this sheet */
  readonly locked: boolean;
  /** The same, and says so */
  refuse(): boolean;
  /** Import pending data and end an edit; false while nothing can be changed */
  settle(): boolean;
  /** Changes with every change of cells or filters */
  revision(): string;
  /** Fires `before-filter`; false when a listener refused */
  allowed(detail: FilterChangeDetail): boolean;
  /** Record and apply a change */
  commit(before: FilterList, after: FilterList, source: 'user' | 'programmatic'): void;
  /** Whether a calculation was stopped, so that what is shown may not be final */
  readonly busy: boolean;
}

type Outcome = 'applied' | 'unchanged' | 'cancelled' | 'refused';
type Criteria = FilterState['criteria'];

export class FilterCommands {
  constructor(private readonly _host: FilterHost) {}

  // ─── Which one ───

  private _table(nameOrId: string, method: string): SheetTable {
    const { tables } = this._host;
    const table = findObject(tables, nameOrId) ?? tables.find((t) => sameTableName(t.name, nameOrId));
    if (!table) throw new RangeError(`${method}: there is no table "${nameOrId}" on this sheet`);
    return table;
  }

  /** The filter a call means: the one asked for, else the one the active cell is in, else the only one. */
  find(method: string, { table }: FilterTarget = {}): FilterState | undefined {
    const { filters, active } = this._host;
    if (table !== undefined) return filterOf(filters, table === null ? null : this._table(table, method).id);
    return filterAt(filters, active.row, active.col) ?? (filters.length === 1 ? filters[0] : undefined);
  }

  /** `find()` for a call that changes it: throws when it isn't clear which one is meant. */
  require(method: string, target?: FilterTarget): FilterState | undefined {
    const filter = this.find(method, target);
    const { filters, tables } = this._host;
    if (filter || target?.table !== undefined || filters.length < 2) return filter;
    const names = filters.map((f) => (f.table === null ? 'null' : `'${findObject(tables, f.table)?.name}'`));
    throw new RangeError(`${method}: the sheet has several filters; say which one with { table: ${names.join(' | ')} }`);
  }

  // ─── Criteria ───

  /** A filter on a range: a table's when that is the table's header and data. */
  on(range: SelectionRange, criteria: Criteria = new Map()): FilterState {
    const table = this._host.tables.find((t) => sameRange(headerAndData(t), range))?.id ?? null;
    return this._evaluated({ table, range: { start: { ...range.start }, end: { ...range.end } }, criteria });
  }

  private _evaluated(filter: Omit<FilterState, 'hidden'>): FilterState {
    return { ...filter, hidden: filteredRows(this._host.cells, this._host.rows, filter.range, filter.criteria) };
  }

  /**
   * A filter's range grown down over rows of data added right below it, as
   * Excel does when the user changes or reapplies a filter.
   */
  private _grown({ table, range }: FilterState): SelectionRange {
    const { rows, tables, isFilled } = this._host;
    // A table's filter covers the table, whatever is below it
    if (table !== null || tables.some((t) => inRange(t.range, range.start.row, range.start.col))) return range;
    const filled = (r: number) => {
      for (let c = range.start.col; c <= range.end.col; c++) if (isFilled(r, c)) return true;
      return false;
    };
    let end = range.end.row;
    while (end + 1 < rows && filled(end + 1)) end++;
    return { start: { ...range.start }, end: { row: end, col: range.end.col } };
  }

  /**
   * The cells of a column to choose values from: those of the rows that pass
   * the other columns' criteria. A cell that holds several values matches
   * when any one of them is kept, so a list can be filtered by its items.
   */
  choices(filter: FilterState, col: number): Array<{ key: string; cell: CellData | undefined }> {
    const { cells } = this._host;
    const { start, end } = this._grown(filter);
    const others = [...filter.criteria].filter(([c]) => c !== col);
    const out: Array<{ key: string; cell: CellData | undefined }> = [];
    for (let r = start.row + 1; r <= end.row; r++) {
      if (!others.every(([c, values]) => filterCellMatches(cells.get(cellKey(r, c)), values))) continue;
      const key = cellKey(r, col);
      out.push({ key, cell: cells.get(key) });
    }
    return out;
  }

  /** A table's filter for a slicer, whether or not the table has one yet. */
  forTable(id: string): TableFilter | null {
    const now = (): FilterState | null => {
      const table = findObject(this._host.tables, id);
      return table ? (filterOf(this._host.filters, id) ?? { table: id, range: headerAndData(table), criteria: new Map(), hidden: new Set() }) : null;
    };
    const filter = now();
    if (!filter) return null;
    const { range } = filter;
    const host = this._host;
    return {
      get locked() { return host.locked; },
      values: (column) => {
        const col = range.start.col + column;
        const { cells, rows } = this._host;
        const all: Array<{ key: string; cell: CellData | undefined }> = [];
        for (let r = range.start.row + 1; r <= Math.min(range.end.row, rows - 1); r++) all.push({ key: cellKey(r, col), cell: cells.get(cellKey(r, col)) });
        const found = this._host.distinct(all);
        const criteria = [...filter.criteria.keys()].some((c) => c !== col);
        const present = new Set(criteria ? this._host.distinct(this.choices(filter, col)).values : found.values);
        // Kept, though no cell has it any longer: it is what hides the others
        const gone = [...(filter.criteria.get(col) ?? [])].filter((value) => !found.values.includes(value));
        return { ...found, values: [...found.values, ...gone], present };
      },
      kept: (column) => filter.criteria.get(range.start.col + column) ?? null,
      rowsShown: () => {
        const last = Math.min(range.end.row, this._host.rows - 1);
        const hidden = hiddenByFilters(this._host.filters) ?? new Set<number>();
        let shown = 0;
        for (let r = range.start.row + 1; r <= last; r++) if (!hidden.has(r)) shown++;
        return shown;
      },
      keep: (column, values, source) => {
        // A cell being edited is part of what is filtered
        const current = this._host.settle() ? now() : null;
        if (!current) return false;
        const criteria = new Map(current.criteria);
        if (values) criteria.set(range.start.col + column, new Set(values));
        else criteria.delete(range.start.col + column);
        const result = this._commit(withFilter(this._host.filters, id, this._evaluated({ ...current, criteria })), source);
        if (result === 'cancelled') this._host.announce(this._host.t('filterCancelled'));
        return result === 'applied';
      },
    };
  }

  // ─── Changing, as code ───

  /** Put a filter in the place of the one on its table, or on a plain range. */
  set(filter: FilterState): void {
    this._commit(withFilter(this._host.filters, filter.table, filter), 'programmatic');
  }

  setCriteria(filter: FilterState, criteria: Criteria): void {
    this.set(this._evaluated({ ...filter, criteria }));
  }

  remove(filter: FilterState | undefined): void {
    if (filter) this._commit(withFilter(this._host.filters, filter.table, null), 'programmatic');
  }

  // ─── Changing, as the user ───

  /** Ctrl+Shift+L: the filter of the table the active cell is in, else the one meant, on or off. */
  toggle(target?: FilterTarget): boolean {
    const { tables, active, range } = this._host;
    const given = typeof target?.table === 'string' ? this._table(target.table, 'toggleFilter') : null;
    const table = given ?? (target ? undefined : tables.find((t) => inRange(t.range, active.row, active.col)));
    if (table) return this.toggleTable(table);
    const filter = this.find('toggleFilter', target);
    if (filter) return this._removeAsUser(filter.table);
    const single = sameRange(range, { start: active, end: active });
    const found = single ? this._host.blockAround(active) : this._host.clipped(range);
    if (found) return this._addAsUser(found);
    this._host.announce(this._host.t(this._host.filters.length > 1 ? 'whichFilter' : 'nothingToFilter'));
    return false;
  }

  toggleTable(table: SheetTable, on = !filterOf(this._host.filters, table.id)): boolean {
    return on ? this._addAsUser(headerAndData(table)) : this._removeAsUser(table.id);
  }

  private _addAsUser(range: SelectionRange): boolean {
    const filter = this.on(range);
    return this._say(this._commit(withFilter(this._host.filters, filter.table, filter), 'user'), () =>
      this._host.t('filterAdded', { range: rangeToA1(range) })
    );
  }

  private _removeAsUser(table: string | null): boolean {
    return this._say(this._commit(withFilter(this._host.filters, table, null), 'user'), () => this._host.t('filterRemoved'));
  }

  /** Ctrl+Alt+L: re-filter the rows with the current criteria, of one filter or of all. */
  reapply(target?: FilterTarget): void {
    const filter = target && this.find('reapplyFilterAsUser', target);
    const filters = target ? (filter ? [filter] : []) : this._host.filters;
    if (filters.length === 0) this._host.announce(this._host.t('noFilterToReapply'));
    else this.refilter(filters);
  }

  /** Filter with these criteria, over the rows added below the ranges too, and say what came of it. */
  refilter(filters: FilterList): boolean {
    let next = this._host.filters;
    const done = filters.map((filter) => this._evaluated({ ...filter, range: this._grown(filter) }));
    for (const filter of done) next = withFilter(next, filter.table, filter);
    return this._say(this._commit(next, 'user'), () => this._summary(done));
  }

  /** "Showing 12 of 40 rows", for the data rows of filters. */
  private _summary(filters: FilterList): string {
    let total = 0;
    let shown = 0;
    for (const { range, hidden } of filters) {
      const rows = Math.max(0, Math.min(range.end.row, this._host.rows - 1) - range.start.row);
      total += rows;
      shown += rows - hidden.size;
    }
    return this._host.t(filters.every((f) => f.criteria.size === 0) ? 'filterShowingAll' : 'filterShowing', { shown, total });
  }

  /** Say what came of a user's change; returns whether it was applied. */
  private _say(result: Outcome, applied: () => string): boolean {
    const { t } = this._host;
    if (result === 'cancelled') this._host.announce(t('filterCancelled'));
    else if (result === 'unchanged') this._host.announce(t('filterUnchanged'));
    else if (result === 'applied') {
      const summary = applied();
      this._host.announce(this._host.busy ? t('filterWithCalculationStopped', { summary, stopped: t('calculationStopped') }) : summary);
    }
    return result === 'applied';
  }

  /**
   * Change the filters as one undoable step. User changes can be vetoed via
   * `before-filter`. Allowed in read-only mode: filtering changes the view,
   * not the data.
   */
  private _commit(next: FilterList, source: 'user' | 'programmatic'): Outcome {
    if (!this._host.settle()) return 'unchanged';
    if (source === 'user' && this._host.refuse()) return 'refused';
    const before = this._host.filters;
    if (sameFilters(before, next)) return 'unchanged';
    if (source === 'user') {
      const revision = this._host.revision();
      for (const { table, after } of filterChanges(before, next)) {
        // A listener that changed the grid or a filter: `next` was worked out from stale state
        if (!this._host.allowed(filterDetail(after, table, source, this._host.sheet)) || revision !== this._host.revision()) return 'cancelled';
      }
    }
    this._host.commit(before, next, source);
    return 'applied';
  }
}
