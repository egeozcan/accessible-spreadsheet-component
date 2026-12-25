/** The filter menu of a column: sort, clear, and a searchable list of its values to keep. */
import { html, nothing } from 'lit';
import { repeat } from 'lit/directives/repeat.js';
import { trapTab } from '../../components/modal.js';
import { inlineStyle } from '../../directives/inline-style.js';
import { localArrayItemText } from '../../engine/display.js';
import { arrayScalars } from '../../engine/filter.js';
import type { LocaleDefinition } from '../../locale/locale.js';
import { type CellCoord, type CellData, type SortDirection, colToLetter } from '../../types.js';
import { type SortValue, type TextOrder, compareSortValues } from '../../utils/sort.js';
import { arrayItemText } from '../array-text.js';
import type { DistinctValues } from '../filter-commands.js';
import type { FilterState } from '../state-types.js';
import { type PartHost, Popup } from './host.js';

/** The values the menu lists for a column. */
export type ColumnValues = DistinctValues;

export interface FilterMenuHost extends PartHost {
  readonly readOnly: boolean;
  /** The filter of a table, or (null) the one on a plain range */
  filterOf(table: string | null): FilterState | undefined;
  columnValues(filter: FilterState, col: number): ColumnValues;
  /** What a cell shows */
  cellText(cell: CellCoord): string;
  /** Filter a column to the values in `keep`, or stop filtering it (null) */
  filterColumn(filter: FilterState, col: number, keep: ReadonlySet<string> | null): void;
  /** Sort the filter's range by a column */
  sortByColumn(filter: FilterState, col: number, direction: SortDirection): void;
}

interface MenuState extends ColumnValues {
  /** The table whose filter it is for, or null for the one on a plain range */
  table: string | null;
  /** Values that are checked */
  checked: ReadonlySet<string>;
  search: string;
  /** Index of the list item with the roving tab stop (0 = Select all) */
  focus: number;
}

/** Most values listed at once; the search box narrows the rest */
const MAX_VALUES = 500;

/**
 * The distinct displayed values of cells, in ascending sort order with
 * blanks last. A cell that holds several values lists each of them.
 */
export function distinctValues(
  cells: Iterable<{ key: string; cell: CellData | undefined }>,
  read: {
    locale: LocaleDefinition | null;
    /** What a cell is sorted by */
    sortValue(key: string, cell: CellData): SortValue;
    shownText(key: string, cell: CellData): string;
    order: TextOrder | undefined;
  }
): ColumnValues {
  const { locale } = read;
  // What the values show the reader; the values themselves (criteria) stay canonical
  const labels = new Map<string, string>();
  // One cell per distinct value, to sort the values by
  const found = new Map<string, SortValue>();
  for (const { key, cell } of cells) {
    if (cell?.array) {
      for (const item of arrayScalars(cell.array)) {
        const text = arrayItemText(item);
        if (found.has(text)) continue;
        if (locale) labels.set(text, localArrayItemText(item, locale));
        if (text === '') found.set(text, { kind: 'blank' });
        else if (typeof item === 'number') found.set(text, { kind: 'number', value: item });
        else if (typeof item === 'boolean') found.set(text, { kind: 'boolean', value: item });
        else found.set(text, { kind: 'text', value: text });
      }
      continue;
    }
    const value = cell?.displayValue ?? '';
    if (found.has(value)) continue;
    found.set(value, value === '' ? { kind: 'blank' } : read.sortValue(key, cell!));
    if (locale && cell && value !== '') labels.set(value, read.shownText(key, cell));
  }
  const values = [...found]
    .sort(
      ([a, sortA], [b, sortB]) => compareSortValues(sortA, sortB, 'ascending', read.order) || (a < b ? -1 : a > b ? 1 : 0)
    )
    .map(([value]) => value);
  return { values, labels };
}

/** The values checked at first: those the criteria keep, or all. */
function checkedValues(values: string[], criteria: ReadonlySet<string> | undefined): ReadonlySet<string> {
  return new Set(criteria ? values.filter((v) => criteria.has(v)) : values);
}

export class FilterMenu extends Popup<MenuState, FilterMenuHost> {
  constructor(host: FilterMenuHost) {
    super(host, '.ls-filter-menu');
  }

  /** Whether it is open for a column of a filter. */
  isOpenFor({ table }: FilterState, col: number): boolean {
    return this.state?.table === table && this._col === col;
  }

  /** The column it is open for, where it is now. */
  private get _col(): number {
    return this.about!.cell.col;
  }

  get isCurrent(): boolean {
    return this._filter !== undefined;
  }

  /** The filter it is open for, as it is now. */
  private get _filter(): FilterState | undefined {
    return this.state ? this._host.filterOf(this.state.table) : undefined;
  }

  async open(filter: FilterState, col: number): Promise<void> {
    const found = this._host.columnValues(filter, col);
    const checked = checkedValues(found.values, filter.criteria.get(col));
    const header = { row: filter.range.start.row, col };
    this._show({ ...found, table: filter.table, checked, search: '', focus: 0 }, { start: header, end: header });
    this._host.announce('');
    await this._focus('#filter-search');
  }

  private _change(changes: Partial<MenuState>): void {
    if (this.state) this._update({ ...this.state, ...changes });
  }

  /** The values that match the search text (case-insensitive). */
  private _matches({ values, labels }: ColumnValues, search: string): string[] {
    const { locale } = this._host;
    const lower = (text: string) => (locale ? text.toLocaleLowerCase(locale.tag) : text.toLowerCase());
    const needle = lower(search.trim());
    return needle ? values.filter((v) => lower(this._label(v, labels)).includes(needle)) : values;
  }

  private _label(value: string, labels: ColumnValues['labels']): string {
    return value === '' ? this._host.t('blanks') : labels.get(value) ?? value;
  }

  /** OK: filter the column to the checked values (with a search, only the checked matches). */
  private readonly _apply = (): void => {
    const menu = this.state;
    const filter = this._filter;
    if (!menu || !filter) return;
    const keep = this._matches(menu, menu.search).filter((v) => menu.checked.has(v));
    if (keep.length === 0) return;
    const all = !menu.search.trim() && keep.length === menu.values.length;
    const col = this._col;
    this.close(true);
    this._host.filterColumn(filter, col, all ? null : new Set(keep));
  };

  private readonly _clear = (): void => {
    const { state, _filter: filter } = this;
    if (!state || !filter) return;
    const col = this._col;
    this.close(true);
    this._host.filterColumn(filter, col, null);
  };

  private _sort(direction: SortDirection): void {
    const { state, _filter: filter } = this;
    if (!state || !filter || this._host.readOnly) return;
    const col = this._col;
    this.close(true);
    this._host.sortByColumn(filter, col, direction);
  }

  private readonly _handleSearch = (e: Event): void => {
    const menu = this.state;
    if (!menu) return;
    const search = (e.target as HTMLInputElement).value;
    // As in Excel: searching checks every match; clearing the search goes back to the criteria
    const checked = search.trim()
      ? new Set(this._matches(menu, search))
      : checkedValues(menu.values, this._filter?.criteria.get(this._col));
    this._change({ search, checked, focus: 0 });
  };

  private _toggle(value: string): void {
    const checked = new Set(this.state?.checked);
    if (!checked.delete(value)) checked.add(value);
    this._change({ checked });
  }

  private readonly _toggleAll = (): void => {
    const menu = this.state;
    if (!menu) return;
    const matches = this._matches(menu, menu.search);
    const all = matches.every((v) => menu.checked.has(v));
    const checked = new Set(menu.checked);
    for (const v of matches) {
      if (all) checked.delete(v);
      else checked.add(v);
    }
    this._change({ checked });
  };

  private readonly _handleKeydown = (e: KeyboardEvent): void => {
    const menu = this.state;
    if (!menu) return;
    // Keep keys from reaching the page while the menu has focus
    e.stopPropagation();
    if (e.key === 'Escape') {
      e.preventDefault();
      this.close(true);
      this._host.announce(this._host.t('filterMenuClosed'));
      return;
    }
    if (e.key === 'Tab') {
      trapTab(e, e.currentTarget as HTMLElement);
      return;
    }

    const target = e.target as HTMLElement;
    const last = Math.min(this._matches(menu, menu.search).length, MAX_VALUES);
    const fromSearch = target.id === 'filter-search' && e.key === 'ArrowDown';
    const inList = target.dataset.filterItem !== undefined;
    if (fromSearch || (inList && ['ArrowDown', 'ArrowUp', 'Home', 'End'].includes(e.key))) {
      e.preventDefault();
      let { focus } = menu;
      if (!fromSearch) {
        if (e.key === 'ArrowDown') focus = Math.min(last, focus + 1);
        else if (e.key === 'ArrowUp') focus = Math.max(0, focus - 1);
        else if (e.key === 'Home') focus = 0;
        else focus = last;
      }
      this._change({ focus });
      void this._focus(`[data-filter-item="${focus}"]`);
      return;
    }
    // Enter anywhere but on a button means OK, as in Excel
    if (e.key === 'Enter' && target.tagName !== 'BUTTON') {
      e.preventDefault();
      this._apply();
    }
  };

  render(): unknown {
    const { state: menu, _filter: filter } = this;
    const { t } = this._host;
    if (!menu || !filter) return nothing;
    const { _col: col } = this;
    const headerCell = { row: filter.range.start.row, col };
    const letter = colToLetter(col);
    const header = this._host.cellText(headerCell);
    const name = header ? t('filterColumnWithHeader', { col: letter, header }) : t('filterColumn', { col: letter });
    const matches = this._matches(menu, menu.search);
    const shown = matches.slice(0, MAX_VALUES);
    const checkedCount = matches.reduce((n, v) => n + (menu.checked.has(v) ? 1 : 0), 0);
    const allChecked = matches.length > 0 && checkedCount === matches.length;
    const searching = menu.search.trim() !== '';
    const tabStop = (index: number) => (menu.focus === index ? 0 : -1);
    return html`
      <div
        class="ls-filter-menu"
        role="dialog"
        aria-modal="true"
        aria-label="${t('filterMenuLabel', { column: name })}"
        style=${inlineStyle(this._host.popupStyle(headerCell))}
        @keydown="${this._handleKeydown}"
      >
        <div class="ls-filter-row">
          <button
            type="button"
            class="ls-filter-action"
            ?disabled=${this._host.readOnly}
            @click="${() => this._sort('ascending')}"
          >${t('sortAToZ')}</button>
          <button
            type="button"
            class="ls-filter-action"
            ?disabled=${this._host.readOnly}
            @click="${() => this._sort('descending')}"
          >${t('sortZToA')}</button>
        </div>
        <button
          type="button"
          class="ls-filter-action"
          ?disabled=${!filter.criteria.has(col)}
          @click="${this._clear}"
        >${t('clearColumnFilter', { col: letter })}</button>
        <input
          id="filter-search"
          class="ls-filter-search"
          type="search"
          aria-label="${t('searchValues')}"
          aria-describedby="filter-status"
          placeholder="${t('searchPlaceholder')}"
          autocomplete="off"
          spellcheck="false"
          .value="${menu.search}"
          @input="${this._handleSearch}"
        />
        <div class="ls-filter-list" role="group" aria-label="${t('valuesToShow')}">
          <label class="ls-filter-option">
            <input
              type="checkbox"
              data-filter-item="0"
              tabindex="${tabStop(0)}"
              .checked=${allChecked}
              .indeterminate=${checkedCount > 0 && !allChecked}
              ?disabled=${matches.length === 0}
              @change="${this._toggleAll}"
            />
            <span>${t(searching ? 'selectAllSearchResults' : 'selectAllValues')}</span>
          </label>
          ${repeat(
            shown,
            (value) => value,
            (value, i) => html`
              <label class="ls-filter-option">
                <input
                  type="checkbox"
                  data-filter-item="${i + 1}"
                  tabindex="${tabStop(i + 1)}"
                  .checked=${menu.checked.has(value)}
                  @change="${() => this._toggle(value)}"
                />
                <span>${this._label(value, menu.labels)}</span>
              </label>
            `
          )}
        </div>
        <div id="filter-status" class="ls-filter-note" role="status">${
          matches.length === 0
            ? t('noMatchingValues')
            : matches.length > shown.length
              ? t('valuesShownLimited', { shown: shown.length, total: matches.length })
              : t('valuesSelected', { checked: checkedCount, total: matches.length })
        }</div>
        <div class="ls-filter-row ls-filter-buttons">
          <button
            type="button"
            class="ls-filter-ok"
            ?disabled=${checkedCount === 0}
            @click="${this._apply}"
          >${t('ok')}</button>
          <button type="button" class="ls-filter-action" @click="${() => this.close(true)}"
            >${t('cancel')}</button
          >
        </div>
      </div>
    `;
  }
}
