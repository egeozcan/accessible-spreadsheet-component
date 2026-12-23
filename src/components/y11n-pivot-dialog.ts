import { css, html, nothing } from 'lit';
import type { PropertyValues, TemplateResult } from 'lit';
import { property, state } from 'lit/decorators.js';
import type { Message, MessageParams } from '../i18n/messages.js';
import type { PivotStrings } from '../i18n/ns/pivot.js';
import {
  type PivotField,
  type PivotFilter,
  type PivotGrouping,
  type PivotItem,
  type PivotModel,
  type PivotSummary,
  type PivotTotals,
  type PivotValue,
  type PivotValueSort,
  PIVOT_PERIODS,
  PIVOT_SHARES,
  PIVOT_SUMMARIES,
  PIVOT_TOTALS,
  isShare,
} from '../pivot/model.js';
import { ModalDialog } from './modal.js';

/** A pivot table as it is being filled in, and the detail of `pivot-save`. */
export interface PivotDraft {
  model: PivotModel;
  name: string;
  /** On a sheet of its own; otherwise in `cell` */
  newSheet: boolean;
  cell: string;
  styled: boolean;
}

export interface PivotSourceColumn {
  name: string;
  type: 'number' | 'date' | 'text';
}

/** What a draft gives, or what is wrong with it. */
export interface PivotDraftCheck {
  formula?: string;
  problem?: string;
  /** Rows and columns the sheet shown would need for it */
  space?: { rows: number; cols: number };
  /** The first rows and columns of the result, as text */
  preview?: { rows: string[][]; headerRows: number; labelCols: number; size: { rows: number; cols: number } };
}

/** What the dialog asks the grid; it computes nothing itself. */
export interface PivotTools {
  /** The columns of the data named, or what is wrong with the name */
  source(text: string): { name: string; columns: PivotSourceColumn[] } | string;
  /** The values in a column, in order; null for blank cells */
  items(source: string, field: string): Array<{ value: PivotItem | null; text: string }>;
  /** The caption a value field gets */
  caption(summary: PivotSummary, field: string): string;
  check(draft: PivotDraft): PivotDraftCheck;
}

type Area = 'rows' | 'columns' | 'values' | 'filters';
type AnyField = PivotField | PivotValue | PivotFilter;
type Text = Exclude<keyof PivotStrings, 'areas' | 'groupings' | 'summaries' | 'summaryOf' | 'totals' | 'shares' | 'problems'>;

const AREAS: readonly Area[] = ['rows', 'columns', 'values', 'filters'];
/** Values of a filter listed at a time */
const LISTED = 100;

/**
 * `<y11n-pivot-dialog>` -- Creates a pivot table, or changes one. Every
 * field has a select for where it goes; fields are put in order with
 * buttons, so nothing needs dragging.
 *
 * @fires pivot-save - What was filled in (`PivotDraft`)
 * @fires pivot-space - "Add them": the rows and columns that are missing
 * @fires dialog-close - It was dismissed
 */
export class Y11nPivotDialog extends ModalDialog {
  /** What it starts with */
  @property({ attribute: false }) start: PivotDraft | null = null;
  @property({ attribute: false }) tools: PivotTools | null = null;
  /** It changes a pivot table that is there */
  @property({ type: Boolean }) existing = false;
  /** The formula of a pivot table whose fields can't be shown */
  @property({ attribute: false }) handmade: string | null = null;

  @state() private _draft: PivotDraft = { model: { source: '', rows: [], values: [] }, name: '', newSheet: true, cell: '', styled: true };
  @state() private _columns: PivotSourceColumn[] = [];
  @state() private _sourceProblem = '';
  /** Field whose options are open: its area and place */
  @state() private _open: { area: Area; index: number } | null = null;
  @state() private _search = '';
  @state() private _startedAgain = false;
  @state() private _said = '';
  private _check: PivotDraftCheck = {};
  /** The grid's `status` was about a draft that has been changed since */
  private _statusOld = false;
  /** Values by field; read once, when a filter's options open */
  private _items = new Map<string, Array<{ value: PivotItem | null; text: string }>>();
  /** What to focus after the next update */
  private _focusNext: string | null = null;

  static styles = [
    ModalDialog.styles,
    css`
      :host { --_dialog-width: 720px; }

      .fields { display: grid; grid-template-columns: repeat(auto-fill, minmax(200px, 1fr)); gap: 6px 12px; }
      .areas { display: grid; grid-template-columns: repeat(auto-fit, minmax(280px, 1fr)); gap: 10px; }
      .use { display: flex; align-items: center; gap: 6px; }
      .use label { flex: 1 1 50%; min-width: 0; overflow-wrap: anywhere; }
      .use select { flex: 1 1 50%; }

      ol { margin: 0; padding: 0; list-style: none; display: flex; flex-direction: column; gap: 6px; }
      li { border: 1px solid var(--ls-border-color, #e0e0e0); border-radius: 3px; padding: 4px 6px; }
      .item { display: flex; align-items: center; gap: 4px; }
      .item .what { flex: 1; min-width: 0; overflow-wrap: anywhere; }
      .item button { padding: 2px 6px; }
      .options { display: flex; flex-direction: column; gap: 8px; padding: 8px 2px 4px; }

      .values { max-height: 180px; overflow: auto; border: 1px solid var(--ls-border-color, #e0e0e0); padding: 4px 6px; }

      .preview { overflow: auto; max-height: 240px; }
      table { border-collapse: collapse; }
      caption { text-align: start; font-weight: 600; padding-bottom: 4px; }
      th, td { border: 1px solid var(--ls-border-color, #e0e0e0); padding: 2px 6px; text-align: start; white-space: nowrap; }
      td { text-align: end; font-variant-numeric: tabular-nums; }
      th { background: var(--ls-header-bg, #f3f3f3); }
      code { overflow-wrap: anywhere; }
    `,
  ];

  private _t(key: Text, params?: MessageParams): string {
    return this.l10n.t(this.l10n.strings.pivot[key], params);
  }

  private _m(message: Message, params?: MessageParams): string {
    return this.l10n.t(message, params);
  }

  private get _model(): PivotModel {
    return this._draft.model;
  }

  protected willUpdate(changed: PropertyValues<this>): void {
    if (!this.hasUpdated && this.start) {
      this._draft = this.start;
      this._readSource(this._model.source);
    }
    const known = changed as Map<PropertyKey, unknown>;
    if (known.has('status')) this._statusOld = false;
    else if (known.has('_draft')) this._statusOld = true;
    if (known.has('_draft') || known.has('status') || known.has('_startedAgain')) {
      const empty = this._model.rows.length === 0 && this._model.values.length === 0;
      // Nothing chosen yet: no reason to complain
      this._check = this._sourceProblem || empty || !this.tools ? {} : this.tools.check(this._draft);
    }
  }

  protected updated(): void {
    if (!this._focusNext) return;
    const target = this.renderRoot.querySelector<HTMLElement>(this._focusNext);
    this._focusNext = null;
    target?.focus();
  }

  private _readSource(text: string): void {
    const found = this.tools?.source(text) ?? '';
    this._items.clear();
    this._sourceProblem = typeof found === 'string' ? found : '';
    this._columns = typeof found === 'string' ? [] : found.columns;
    if (typeof found === 'string') this._draft = { ...this._draft, model: { ...this._model, source: text } };
    else this._change({ source: found.name });
  }

  /** Change the model, and leave out what no longer fits it. */
  private _change(changes: Partial<PivotModel>): void {
    const model = { ...this._model, ...changes };
    const values = model.values.length;
    if (model.rowSort && model.rowSort.value >= values) delete model.rowSort;
    if (model.columnSort && model.columnSort.value >= values) delete model.columnSort;
    this._draft = { ...this._draft, model };
  }

  private _list(area: Area): AnyField[] {
    return this._model[area] ?? [];
  }

  private _areaName(area: Area | 'none'): string {
    return this._m(this.l10n.strings.pivot.areas[area]);
  }

  /** The area a field is in; the first, when it is in several. */
  private _areaOf(field: string): Area | 'none' {
    return AREAS.find((area) => this._list(area).some((f) => f.field === field)) ?? 'none';
  }

  private _newField(area: Area, { name, type }: PivotSourceColumn): AnyField {
    if (area === 'values') return this._value(name, type === 'number' ? 'sum' : 'count');
    if (area === 'filters') return { field: name, items: [], exclude: true };
    // Every day of its own is seldom what a pivot table is for
    if (type === 'date') return { field: name, by: 'year', caption: this._m(this.l10n.strings.pivot.groupings.year) };
    return { field: name };
  }

  private _value(field: string, summary: PivotSummary): PivotValue {
    return { field, summary, caption: this.tools?.caption(summary, field) };
  }

  private _put(column: PivotSourceColumn, area: Area | 'none'): void {
    const without = Object.fromEntries(AREAS.map((a) => [a, this._list(a).filter((f) => f.field !== column.name)]));
    if (area !== 'none') without[area].push(this._newField(area, column));
    this._open = null;
    this._change(without as Partial<PivotModel>);
    const count = area === 'none' ? 0 : without[area].length;
    this._said = area === 'none' ? this._t('unused', { field: column.name }) : this._t('placed', { field: column.name, area: this._areaName(area), position: count, count });
  }

  private _replace(area: Area, index: number, field: AnyField): void {
    this._change({ [area]: this._list(area).map((f, i) => (i === index ? field : f)) });
  }

  private _move(area: Area, index: number, by: -1 | 1): void {
    const list = [...this._list(area)];
    const to = index + by;
    if (to < 0 || to >= list.length) return;
    [list[index], list[to]] = [list[to], list[index]];
    const model: Partial<PivotModel> = { [area]: list };
    // An order by a value stays with its value
    if (area === 'values') {
      const follow = (sort: PivotValueSort | undefined) =>
        sort && { ...sort, value: sort.value === index ? to : sort.value === to ? index : sort.value };
      Object.assign(model, { rowSort: follow(this._model.rowSort), columnSort: follow(this._model.columnSort) });
    }
    if (this._open?.area === area) {
      const { index: open } = this._open;
      this._open = { area, index: open === index ? to : open === to ? index : open };
    }
    this._change(model);
    this._said = this._t('moved', { field: list[to].field, position: to + 1, count: list.length });
    const edge = to === (by < 0 ? 0 : list.length - 1);
    this._focusNext = `#${area}-${to}-${(by < 0) === edge ? 'down' : 'up'}`;
  }

  private _removeAt(area: Area, index: number): void {
    const list = this._list(area);
    const [removed, left] = [list[index], list.length - 1];
    this._open = null;
    this._change({ [area]: list.filter((_, i) => i !== index) });
    this._said = this._t('unused', { field: removed.field });
    this._focusNext = left > 0 ? `#${area}-${Math.min(index, left - 1)}-remove` : `#area-${area}`;
  }

  // ─── Rendering ────────────────────────────────────────

  private _select<T extends string>(id: string, label: string, options: ReadonlyArray<[T, string]>, chosen: T, change: (value: T) => void, invisible = false): TemplateResult {
    return html`<div class="field">
      <label for=${id} class=${invisible ? 'sr-only' : ''}>${label}</label>
      <select id=${id} ?disabled=${this.readOnly} @change=${(e: Event) => change((e.target as HTMLSelectElement).value as T)}>
        ${options.map(([value, text]) => html`<option value=${value} ?selected=${value === chosen} .selected=${value === chosen}>${text}</option>`)}
      </select>
    </div>`;
  }

  private _textField(id: string, label: string, value: string, change: (value: string) => void, hint?: string, error?: string): TemplateResult {
    const described = [error && `${id}-error`, hint && `${id}-hint`].filter(Boolean).join(' ');
    return html`<div class="field">
      <label for=${id}>${label}</label>
      <input
        id=${id}
        type="text"
        autocomplete="off"
        autocapitalize="off"
        spellcheck="false"
        aria-invalid=${error ? 'true' : 'false'}
        aria-describedby=${described || nothing}
        ?readonly=${this.readOnly}
        .value=${value}
        @change=${(e: Event) => change((e.target as HTMLInputElement).value)}
      />
      ${error ? html`<span id="${id}-error" class="status">${error}</span>` : nothing}
      ${hint ? html`<span class="hint" id="${id}-hint">${hint}</span>` : nothing}
    </div>`;
  }

  private _checkbox(id: string, label: string, checked: boolean, change: (on: boolean) => void): TemplateResult {
    return html`<label class="check"
      ><input type="checkbox" id=${id} .checked=${checked} ?disabled=${this.readOnly} @change=${(e: Event) => change((e.target as HTMLInputElement).checked)} />${label}</label
    >`;
  }

  private _renderPlace(): TemplateResult {
    const { newSheet, cell } = this._draft;
    const radio = (on: boolean, label: string) => html`<label class="radio"
      ><input
        type="radio"
        name="place"
        .checked=${newSheet === on}
        ?disabled=${this.readOnly}
        @change=${() => (this._draft = { ...this._draft, newSheet: on })}
      />${label}</label
    >`;
    return html`<fieldset>
      <legend>${this._t('place')}</legend>
      <div class="row">${radio(true, this._t('newSheet'))}${radio(false, this._t('inCell'))}</div>
      ${newSheet ? nothing : this._textField('pivot-cell', this._t('cell'), cell, (text) => (this._draft = { ...this._draft, cell: text }), this._t('cellHint'))}
    </fieldset>`;
  }

  private _renderFields(): TemplateResult {
    const areas = this.l10n.strings.pivot.areas;
    const options = (['none', ...AREAS] as const).map((a): [Area | 'none', string] => [a, this._m(areas[a])]);
    return html`<fieldset>
      <legend>${this._t('fields')}</legend>
      <span class="hint" id="fields-hint">${this._t('fieldsHint')}</span>
      <div class="fields">
        ${this._columns.map((column, i) => {
          const at = this._areaOf(column.name);
          return html`<div class="use">
            <label for="use-${i}"><span class="sr-only">${this._t('useField', { field: column.name })}</span><span aria-hidden="true">${column.name}</span></label>
            <select
              id="use-${i}"
              ?disabled=${this.readOnly}
              @change=${(e: Event) => this._put(column, (e.target as HTMLSelectElement).value as Area | 'none')}
            >
              ${options.map(([value, text]) => html`<option value=${value} .selected=${value === at}>${text}</option>`)}
            </select>
          </div>`;
        })}
      </div>
    </fieldset>`;
  }

  private _titleOf(area: Area, field: AnyField): string {
    if (area === 'values') return (field as PivotValue).caption || field.field;
    const caption = area === 'filters' ? undefined : (field as PivotField).caption;
    return caption && caption !== field.field ? `${field.field} (${caption})` : field.field;
  }

  private _renderArea(area: Area): TemplateResult {
    const list = this._list(area);
    const name = this._areaName(area);
    const last = list.length - 1;
    const act = (id: string, label: string, sign: string, disabled: boolean, run: () => void, expanded?: boolean) => html`<button
      type="button"
      id=${id}
      aria-label=${label}
      title=${label}
      aria-expanded=${expanded === undefined ? nothing : String(expanded)}
      aria-disabled=${String(disabled)}
      @click=${() => !disabled && run()}
    >${sign}</button>`;
    return html`<fieldset id="area-${area}" tabindex="-1">
      <legend>${name}</legend>
      ${list.length === 0
        ? html`<span class="hint">${this._t('areaEmpty')}</span>`
        : html`<ol>
            ${list.map((field, i) => {
              const title = this._titleOf(area, field);
              const open = this._open?.area === area && this._open.index === i;
              return html`<li>
                <div class="item">
                  <span class="what">${title}</span>
                  ${this.readOnly
                    ? nothing
                    : html`${act(`${area}-${i}-up`, this._t('moveUp', { field: title }), '↑', i === 0, () => this._move(area, i, -1))}
                      ${act(`${area}-${i}-down`, this._t('moveDown', { field: title }), '↓', i === last, () => this._move(area, i, 1))}
                      ${act(`${area}-${i}-options`, this._t('fieldOptions', { field: title }), '⋯', false, () => this._toggle(area, i), open)}
                      ${act(`${area}-${i}-remove`, this._t('removeField', { field: title }), '×', false, () => this._removeAt(area, i))}`}
                </div>
                ${open ? html`<div class="options">${this._renderOptions(area, field, i)}</div>` : nothing}
              </li>`;
            })}
          </ol>`}
      ${area === 'values' && list.length > 0 && !this.readOnly
        ? html`<div class="buttons">
            <button type="button" id="add-value" @click=${this._addValue}>${this._t('addValue')}</button>
          </div>`
        : nothing}
    </fieldset>`;
  }

  /** Another summary of the last value field: a field can be in Values more than once. */
  private _addValue = (): void => {
    const { values } = this._model;
    const { field } = values[values.length - 1];
    const used = new Set(values.filter((v) => v.field === field).map((v) => v.summary));
    const summary = PIVOT_SUMMARIES.find((s) => !used.has(s)) ?? 'sum';
    this._change({ values: [...values, this._value(field, summary)] });
    this._open = { area: 'values', index: values.length };
    this._said = this._t('placed', { field, area: this._areaName('values'), position: values.length + 1, count: values.length + 1 });
    this._focusNext = '#option-summary';
  };

  private _toggle(area: Area, index: number): void {
    const open = this._open?.area === area && this._open.index === index;
    this._open = open ? null : { area, index };
    this._search = '';
  }

  private _renderOptions(area: Area, field: AnyField, index: number): TemplateResult {
    const set = (next: AnyField) => this._replace(area, index, next);
    const { strings } = this.l10n;
    if (area === 'values') {
      const value = field as PivotValue;
      const options = PIVOT_SUMMARIES.map((s): [PivotSummary, string] => [s, this._m(strings.pivot.summaries[s])]);
      const own = value.caption === this.tools?.caption(value.summary, value.field);
      return html`${this._select('option-field', this._t('field'), this._columns.map((c): [string, string] => [c.name, c.name]), value.field, (name) =>
          set({ ...value, field: name, caption: own ? this.tools?.caption(value.summary, name) : value.caption })
        )}
        ${this._select('option-summary', this._t('summarizeBy'), options, value.summary, (summary) =>
          set({ ...value, summary, caption: own ? this.tools?.caption(summary, value.field) : value.caption })
        )}
        ${this._textField('option-caption', this._t('caption'), value.caption ?? '', (caption) =>
          set({ ...value, caption: caption.trim() || this.tools?.caption(value.summary, value.field) })
        )}`;
    }
    if (area === 'filters') return this._renderFilter(field as PivotFilter, set);
    const group = field as PivotField;
    const groupings = strings.pivot.groupings;
    const by = typeof group.by === 'object' ? 'size' : (group.by ?? 'none');
    const own = !group.caption || (by !== 'none' && group.caption === this._m(groupings[by]));
    const regroup = (next: 'none' | 'size' | (typeof PIVOT_PERIODS)[number]) => {
      const { by: _by, caption, ...rest } = group;
      const grouping: PivotGrouping | undefined = next === 'none' ? undefined : next === 'size' ? { size: 10 } : next;
      const title = own ? (next === 'none' ? undefined : next === 'size' ? group.field : this._m(groupings[next])) : caption;
      set({ ...rest, ...(grouping ? { by: grouping } : {}), ...(title ? { caption: title } : {}) });
    };
    const sorted = area === 'rows' ? this._model.rowSort : this._model.columnSort;
    return html`${this._select('option-by', this._t('groupBy'), (['none', ...PIVOT_PERIODS, 'size'] as const).map((g) => [g, this._m(groupings[g])]), by, regroup)}
      ${typeof group.by === 'object'
        ? this._textField('option-size', this._t('size'), String(group.by.size), (text) => set({ ...group, by: { size: Number(text.replace(',', '.')) } }))
        : nothing}
      ${this._textField('option-caption', this._t('caption'), group.caption ?? group.field, (text) => {
        const { caption: _caption, ...rest } = group;
        const caption = text.trim();
        set(caption && (caption !== group.field || group.by !== undefined) ? { ...rest, caption } : rest);
      })}
      ${sorted ? nothing : this._checkbox('option-descending', this._t('descending'), group.descending ?? false, (on) => set({ ...group, descending: on }))}`;
  }

  private _renderFilter(filter: PivotFilter, set: (next: PivotFilter) => void): TemplateResult {
    let items = this._items.get(filter.field);
    if (!items) this._items.set(filter.field, (items = this.tools?.items(this._model.source, filter.field) ?? []));
    const text = (item: { value: PivotItem | null; text: string }) => (item.value === null ? this._t('blanks') : item.text);
    const wanted = this._search.trim().toLowerCase();
    const found = wanted ? items.filter((item) => text(item).toLowerCase().includes(wanted)) : items;
    const listed = found.slice(0, LISTED);
    const has = (item: { value: PivotItem | null }) => (item.value === null ? filter.blanks === true : filter.items.includes(item.value));
    const pick = (chosen: typeof listed, on: boolean) => {
      const values = new Set(filter.items);
      let blanks = filter.blanks ?? false;
      for (const { value } of chosen) {
        if (value === null) blanks = on;
        else if (on) values.add(value);
        else values.delete(value);
      }
      set({ ...filter, items: [...values], blanks });
    };
    return html`${this._select('option-exclude', this._areaName('filters'), [['exclude', this._t('leaveOut')], ['keep', this._t('keep')]], filter.exclude ? 'exclude' : 'keep', (v) =>
        set({ ...filter, exclude: v === 'exclude' })
      , true)}
      <div class="field">
        <label for="option-search">${this._t('filterSearch', { field: filter.field })}</label>
        <input id="option-search" type="search" autocomplete="off" .value=${this._search} @input=${(e: Event) => (this._search = (e.target as HTMLInputElement).value)} />
      </div>
      <div role="group" aria-label=${this._t('filterItems', { field: filter.field })} class="values">
        ${listed.length === 0 ? html`<span class="hint">${this._t('noItems')}</span>` : this._checkbox('option-all', this._t('all'), listed.every(has), (on) => pick(listed, on))}
        ${listed.map((item, i) => this._checkbox(`option-item-${i}`, text(item), has(item), (on) => pick([item], on)))}
      </div>
      ${found.length > listed.length ? html`<span class="hint">${this._t('tooManyItems', { shown: listed.length, count: found.length })}</span>` : nothing}`;
  }

  private _renderLayout(): TemplateResult {
    const model = this._model;
    const { strings } = this.l10n;
    const totals = (depth: number) =>
      PIVOT_TOTALS.filter((t) => depth > 1 || !t.startsWith('all')).map((t): [PivotTotals, string] => [t, this._m(strings.pivot.totals[t])]);
    const chosen = (value: PivotTotals | undefined, depth: number): PivotTotals =>
      depth > 1 ? (value ?? 'all') : value === undefined || value === 'all' ? 'grand' : value === 'allFirst' ? 'grandFirst' : value;
    const orders: Array<[string, string]> = [
      ['', this._t('byLabels')],
      ...model.values.flatMap((v, i): Array<[string, string]> => {
        const value = v.caption || v.field;
        return [
          [`-${i}`, this._t('byValueDown', { value })],
          [`+${i}`, this._t('byValueUp', { value })],
        ];
      }),
    ];
    const order = (sort: PivotValueSort | undefined) => (sort ? `${sort.descending ? '-' : '+'}${sort.value}` : '');
    const read = (text: string): PivotValueSort | undefined => (text ? { value: Number(text.slice(1)), ...(text[0] === '-' ? { descending: true } : {}) } : undefined);
    const columns = model.columns ?? [];
    return html`<fieldset>
      <legend>${this._t('layout')}</legend>
      <div class="fields">
        ${this._select('row-totals', this._t('rowTotals'), totals(model.rows.length), chosen(model.rowTotals, model.rows.length), (rowTotals) => this._change({ rowTotals }))}
        ${this._select('row-sort', this._t('sortRows'), orders, order(model.rowSort), (text) => this._change({ rowSort: read(text) }))}
        ${columns.length === 0
          ? nothing
          : html`${this._select('column-totals', this._t('columnTotals'), totals(columns.length), chosen(model.columnTotals, columns.length), (columnTotals) => this._change({ columnTotals }))}
            ${this._select('column-sort', this._t('sortColumns'), orders, order(model.columnSort), (text) => this._change({ columnSort: read(text) }))}`}
        ${columns.length > 0 && model.values.some((v) => isShare(v.summary))
          ? this._select('share-of', this._t('shareOf'), PIVOT_SHARES.map((s) => [s, this._m(strings.pivot.shares[s])]), model.shareOf ?? 'column', (shareOf) => this._change({ shareOf }))
          : nothing}
      </div>
      ${this._checkbox('pivot-styled', this._t('styled'), this._draft.styled, (styled) => (this._draft = { ...this._draft, styled }))}
    </fieldset>`;
  }

  private _renderPreview(): TemplateResult | typeof nothing {
    const { preview } = this._check;
    if (!preview) return nothing;
    const { rows, headerRows, labelCols } = preview;
    return html`<div class="preview" tabindex="0" role="region" aria-labelledby="preview-title">
      <table>
        <caption id="preview-title">${this._t('preview')}</caption>
        <thead>
          ${rows.slice(0, headerRows).map((row) => html`<tr>${row.map((text) => (text ? html`<th scope="col">${text}</th>` : html`<td></td>`))}</tr>`)}
        </thead>
        <tbody>
          ${rows.slice(headerRows).map((row) => html`<tr>${row.map((text, i) => (i < labelCols && text ? html`<th scope="row">${text}</th>` : html`<td>${text}</td>`))}</tr>`)}
        </tbody>
      </table>
    </div>`;
  }

  /** What is wrong, or how large the result is; said when it changes. */
  private _statusText(): string {
    if (this.status && !this._statusOld) return this.status;
    const { problem, preview } = this._check;
    const said = this._said ? `${this._said}. ` : '';
    if (problem) return said + problem;
    if (!preview) return this._said;
    const { size, rows } = preview;
    const params = { rows: this._t('rowCount', { count: size.rows }), columns: this._t('columnCount', { count: size.cols }) };
    const part = rows.length < size.rows || (rows[0]?.length ?? 0) < size.cols;
    return `${said}${this._t('preview')}: ${this._t(part ? 'previewPart' : 'previewSize', params)}`;
  }

  private _save = (e: Event): void => {
    e.preventDefault();
    if (this.readOnly || (this.handmade !== null && !this._startedAgain)) return;
    if (this._sourceProblem) {
      this.renderRoot.querySelector<HTMLElement>('#pivot-source')?.focus();
      return;
    }
    this._emit<PivotDraft>('pivot-save', this._draft);
  };

  protected render(): TemplateResult {
    const handmade = this.handmade !== null && !this._startedAgain;
    const { space } = this._check;
    const save = this.existing ? this._t('save') : this._t('create');
    return this._dialog(
      this.existing ? this._t('editTitle', { name: this._draft.name }) : this._t('createTitle'),
      html`<form novalidate @submit=${this._save}>
        ${handmade
          ? html`<p>${this._t('handmade')}</p>
              <code>${this.handmade}</code>
              ${this.readOnly
                ? nothing
                : html`<div class="buttons">
                    <button
                      type="button"
                      id="start-again"
                      @click=${() => {
                        this._startedAgain = true;
                        this._focusNext = '#pivot-source';
                      }}
                    >
                      ${this._t('startAgain')}
                    </button>
                  </div>`}`
          : html`${this._textField('pivot-source', this._t('source'), this._model.source, (text) => this._readSource(text), this._t('sourceHint'), this._sourceProblem)}
              ${this.existing ? nothing : this._renderPlace()}
              ${this._textField('pivot-name', this._t('name'), this._draft.name, (name) => (this._draft = { ...this._draft, name }))}
              ${this._columns.length === 0
                ? nothing
                : html`${this._renderFields()}
                    <div class="areas">${AREAS.map((area) => this._renderArea(area))}</div>
                    ${this._model.values.length > 0 ? this._renderLayout() : nothing} ${this._renderPreview()}`}`}
        <div class="status" role="status">${this._statusText()}</div>
        <div class="buttons">
          ${space && !this.readOnly ? html`<button type="button" id="pivot-space" @click=${() => this._emit('pivot-space', space)}>${this._t('addSpaceNow')}</button>` : nothing}
          ${this.readOnly || handmade ? nothing : html`<button id="pivot-save" type="submit" class="primary">${save}</button>`}
          <button id="pivot-close" type="button" @click=${this._close}>${this._t(this.readOnly ? 'close' : 'cancel')}</button>
        </div>
      </form>`
    );
  }
}

if (!customElements.get('y11n-pivot-dialog')) customElements.define('y11n-pivot-dialog', Y11nPivotDialog);

declare global {
  interface HTMLElementTagNameMap {
    'y11n-pivot-dialog': Y11nPivotDialog;
  }
}
