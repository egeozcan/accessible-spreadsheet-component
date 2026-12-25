import { css, html, nothing, svg } from 'lit';
import type { PropertyValues, TemplateResult } from 'lit';
import { property, state } from 'lit/decorators.js';
import type { ChartAxis, ChartSeriesOptions, ChartType, SheetChart } from '../types.js';
import type { ChartData } from '../charts/data.js';
import { CHART_TYPES, LEGEND_POSITIONS } from '../charts/chart.js';
import { describeChart } from '../charts/describe.js';
import { valueText } from '../charts/format.js';
import { seriesKind } from '../charts/geometry.js';
import { SERIES_COLORS } from '../charts/palette.js';
import type { MessageParams } from '../i18n/messages.js';
import type { ChartsStrings } from '../i18n/ns/charts.js';
import { parseLocalInput } from '../utils/input-parse.js';
import type { MoveText } from './follow.js';
import { ModalDialog } from './modal.js';
import './y11n-chart.js';

/** A chart as it is filled in: what is stored, with its data and place as text. */
export interface ChartDraft extends Omit<SheetChart, 'id' | 'anchor'> {
  /** Without its `=`, in the reader's formula syntax */
  source: string;
  cell: string;
  width: number;
  height: number;
}

/** What the grid makes of a draft. */
export interface ChartDraftCheck {
  data: ChartData | null;
  left?: { series: number; points: number };
  problem?: string;
  field?: 'source' | 'place';
}

type Text = Exclude<keyof ChartsStrings, 'types' | 'typesShort' | 'stackedTypes' | 'legends'>;
type AxisKey = 'category' | 'value' | 'secondary';
type Section = 'axes' | 'series' | 'place';

const TYPE_ICONS: Record<ChartType, string> = {
  column: 'M4 20V10h5v10zM11 20V4h5v16zM18 20v-7h5v7z',
  bar: 'M4 4h10v5H4zM4 11h18v5H4zM4 18h7v4H4z',
  line: 'M3 18l6-7 6 4 8-10',
  area: 'M3 21v-6l6-6 6 4 8-7v15z',
  pie: 'M13 3a10 10 0 1 0 10 10H13zM16 2v8h8a9 9 0 0 0-8-8z',
  doughnut: 'M13 3a10 10 0 1 0 10 10h-5a5 5 0 1 1-5-5zM16 3v5l4 3h4a10 10 0 0 0-8-8z',
  scatter: 'M5 18h.01M9 12h.01M13 15h.01M16 8h.01M21 5h.01',
  combo: 'M4 21v-7h4v7zM11 21V11h4v10zM18 21v-5h4v5zM3 9l7-5 6 3 7-4',
};
const DRAWN: ReadonlySet<ChartType> = new Set(['line', 'scatter']);
const STACKABLE: ReadonlySet<ChartType> = new Set(['column', 'bar', 'line', 'area', 'combo']);
const ROUND: ReadonlySet<ChartType> = new Set(['pie', 'doughnut']);
const HEADERS = { auto: 'auto', both: { row: true, col: true }, row: { row: true, col: false }, col: { row: false, col: true }, none: { row: false, col: false } } as const;

/**
 * `<y11n-chart-dialog>` -- Creates a chart, or changes one, with a preview.
 * It holds no chart: the grid passes it in, reads its data (`check`) and
 * applies what is saved.
 *
 * @fires chart-save - What was filled in (`ChartDraft`)
 * @fires chart-remove - "Delete"
 * @fires dialog-close - It was dismissed
 */
export class Y11nChartDialog extends ModalDialog {
  /** What it starts with */
  @property({ attribute: false }) start: ChartDraft | null = null;
  /** Reads the data of a draft */
  @property({ attribute: false }) check: ((draft: ChartDraft) => ChartDraftCheck) | null = null;
  @property({ type: Boolean }) existing = false;

  @state() private _draft: ChartDraft | null = null;
  @state() private _open: ReadonlySet<Section> = new Set();
  /** Numbers as typed, by field, until they are saved */
  @state() private _typed: Record<string, string> = {};
  /** Said a moment after the last change, so that typing isn't talked over */
  @state() private _described = '';
  /** Problems are pointed out from the first try to save on */
  @state() private _tried = false;
  private _result: ChartDraftCheck = { data: null };
  private _timer: ReturnType<typeof setTimeout> | undefined;

  static styles = [
    ModalDialog.styles,
    css`
      :host { --_dialog-width: 760px; }

      .columns {
        display: grid;
        grid-template-columns: minmax(0, 1fr);
        gap: 12px;
      }

      .fields {
        display: flex;
        flex-direction: column;
        gap: 10px;
        min-width: 0;
      }

      .pair {
        display: grid;
        grid-template-columns: repeat(auto-fit, minmax(130px, 1fr));
        gap: 8px;
      }

      .types {
        display: grid;
        grid-template-columns: repeat(auto-fill, minmax(76px, 1fr));
        gap: 6px;
      }

      .type {
        position: relative;
        display: flex;
        flex-direction: column;
        align-items: center;
        gap: 2px;
        min-height: 56px;
        padding: 6px 2px;
        border: 1px solid var(--ls-dialog-control-border, currentColor);
        border-radius: 4px;
        cursor: pointer;
      }

      .type input {
        position: absolute;
        inset: 0;
        width: 100%;
        height: 100%;
        opacity: 0;
        cursor: inherit;
      }

      .type svg { width: 26px; height: 24px; fill: currentColor; }
      .type svg.drawn { fill: none; stroke: currentColor; stroke-width: 2.5; stroke-linecap: round; stroke-linejoin: round; }

      .type:has(input:checked) {
        border-width: 3px;
        padding: 4px 0;
        font-weight: 600;
      }

      .type:has(input:focus-visible) {
        outline: var(--ls-focus-ring, 2px solid #1a73e8);
        outline-offset: 2px;
      }

      .section > button {
        display: flex;
        align-items: center;
        gap: 8px;
        width: 100%;
        text-align: start;
        font-weight: 600;
      }

      .section svg { width: 10px; height: 10px; fill: none; stroke: currentColor; stroke-width: 2; }
      .section button[aria-expanded='true'] svg { transform: rotate(90deg); }

      .section > div:not([hidden]) {
        display: flex;
        flex-direction: column;
        gap: 10px;
        padding: 10px 2px 2px;
      }

      input[type='color'] {
        width: 44px;
        height: 28px;
        padding: 2px;
        border: 1px solid var(--ls-dialog-control-border, currentColor);
        border-radius: 3px;
        background: var(--ls-editor-bg, #fff);
      }

      .preview y11n-chart {
        height: 230px;
        border: 1px solid var(--ls-border-color, #e0e0e0);
        border-radius: 4px;
      }

      .preview h3 { margin-bottom: 4px; }

      /* Where there is room, the preview stays beside the fields */
      @container (min-width: 640px) {
        .columns { grid-template-columns: minmax(0, 1fr) minmax(0, 1fr); align-items: start; }
        .preview { position: sticky; top: 0; }
      }

      .dialog { container-type: inline-size; }

      @media (forced-colors: active) {
        .type:has(input:checked) { border-color: Highlight; }
      }
    `,
  ];

  private _t(key: Text, params?: MessageParams): string {
    return this.l10n.t(this.l10n.strings.charts[key], params);
  }

  disconnectedCallback(): void {
    super.disconnectedCallback();
    clearTimeout(this._timer);
  }

  protected willUpdate(changed: PropertyValues<this>): void {
    if (!this._draft && this.start) {
      this._draft = this.start;
      const number = (v: number | undefined) => (v === undefined ? '' : valueText(v, null, this.l10n.explicit ? this.l10n.locale : null));
      const { axes } = this.start;
      this._typed = {
        width: String(this.start.width),
        height: String(this.start.height),
        'value-min': number(axes?.value?.min),
        'value-max': number(axes?.value?.max),
        'secondary-min': number(axes?.secondary?.min),
        'secondary-max': number(axes?.secondary?.max),
        'category-min': number(axes?.category?.min),
        'category-max': number(axes?.category?.max),
      };
    }
    const known = changed as Map<PropertyKey, unknown>;
    // The section the field to correct is in
    const section = known.has('problem') && /^chart-(?:(series)|category|value|secondary)-/.exec(this.problem?.field ?? '');
    if (section) this._open = new Set([...this._open, section[1] ? 'series' : 'axes']);
    if (this._draft && this.check && (known.has('_draft') || known.has('_typed'))) {
      this._result = this.check(this._filled());
      clearTimeout(this._timer);
      this._timer = setTimeout(() => (this._described = this._describe()), this._described ? 700 : 0);
    }
  }

  private _describe(): string {
    const { data, left, problem } = this._result;
    if (!data) return problem ?? this._t('noData');
    return describeChart(data, this._filled(), this.l10n, left);
  }

  protected _follow(move: MoveText): void {
    const { _draft: draft } = this;
    if (draft) this._set({ source: move(draft.source, 'cells'), cell: move(draft.cell, 'cells') });
  }

  private _set(changes: Partial<ChartDraft>): void {
    this._draft = { ...this._draft!, ...changes };
  }

  /** A number as typed in the reader's language; undefined for nothing, NaN for anything else. */
  private _number(field: string): number | undefined {
    const text = (this._typed[field] ?? '').trim();
    if (!text) return undefined;
    const { value } = parseLocalInput(text, this.l10n.locale) ?? { value: text };
    return /^[-+]?(\d|\.\d)/.test(String(value)) ? Number(value) : NaN;
  }

  /** The draft with the numbers that are typed; those that are none are left out. */
  private _filled(): ChartDraft {
    const draft = this._draft!;
    const axes: Partial<Record<AxisKey, ChartAxis>> = {};
    for (const key of ['category', 'value', 'secondary'] as const) {
      const axis: ChartAxis = {};
      const title = draft.axes?.[key]?.title;
      if (title) axis.title = title;
      const [min, max] = [this._number(`${key}-min`), this._number(`${key}-max`)];
      if (!this._axisProblem(key)) {
        if (min !== undefined) axis.min = min;
        if (max !== undefined) axis.max = max;
      }
      if (Object.keys(axis).length > 0) axes[key] = axis;
    }
    const { axes: _axes, ...rest } = draft;
    return {
      ...rest,
      width: this._number('width') ?? NaN,
      height: this._number('height') ?? NaN,
      ...(Object.keys(axes).length > 0 ? { axes } : {}),
    };
  }

  private _axisProblem(key: AxisKey): boolean {
    const [min, max] = [this._number(`${key}-min`), this._number(`${key}-max`)];
    return Number.isNaN(min) || Number.isNaN(max) || (min !== undefined && max !== undefined && min >= max);
  }

  private _axisKeys(): AxisKey[] {
    const { type } = this._draft!;
    if (ROUND.has(type)) return [];
    return type === 'combo' ? ['category', 'value', 'secondary'] : ['category', 'value'];
  }

  private _save(e: Event): void {
    e.preventDefault();
    if (this.readOnly) return;
    this._tried = true;
    const wrong = this._axisKeys().find((key) => this._axisProblem(key));
    const { problem, field } = this._result;
    const at = problem && field !== 'place' ? 'chart-source' : wrong ? `chart-${wrong}-min` : problem ? 'chart-cell' : null;
    if (!at) {
      const { stacking, axes, ...rest } = this._filled();
      this._emit<ChartDraft>('chart-save', {
        ...rest,
        ...(stacking && STACKABLE.has(rest.type) ? { stacking } : {}),
        ...(axes ? { axes } : {}),
      });
      return;
    }
    if (at === 'chart-cell') this._open = new Set([...this._open, 'place']);
    else if (at !== 'chart-source') this._open = new Set([...this._open, 'axes']);
    this.problem = { field: at, text: problem && !at.endsWith('-min') ? problem : this._t('axisProblem') };
  }

  private _section(id: Section, label: string, content: () => unknown): TemplateResult {
    const open = this._open.has(id);
    return html`<div class="section">
      <button
        type="button"
        id="chart-${id}"
        aria-expanded="${open ? 'true' : 'false'}"
        aria-controls="chart-${id}-content"
        @click="${() => {
          const next = new Set(this._open);
          if (!next.delete(id)) next.add(id);
          this._open = next;
        }}"
      >
        <svg viewBox="0 0 10 10" aria-hidden="true"><path d="M3 1l4 4-4 4"></path></svg>${label}
      </button>
      <div id="chart-${id}-content" ?hidden=${!open}>${open ? content() : nothing}</div>
    </div>`;
  }

  private _typedField(id: string, label: string, error?: string): TemplateResult {
    return this._textField(`chart-${id}`, label, this._typed[id] ?? '', (value) => (this._typed = { ...this._typed, [id]: value }), { number: true, error });
  }

  private _renderAxis(key: AxisKey): TemplateResult {
    const label = this._t(key === 'category' ? 'axisCategory' : key === 'value' ? 'axisValue' : 'axisSecondary');
    const axis = this._draft!.axes?.[key];
    // Categories have no lowest and highest, but the across of a scatter chart has
    const bounds = key !== 'category' || this._draft!.type === 'scatter';
    const error = this._axisProblem(key) ? this._t('axisProblem') : undefined;
    return html`<fieldset>
      <legend>${label}</legend>
      ${this._textField(`chart-${key}-title`, this._t('axisTitle'), axis?.title ?? '', (title) =>
        this._set({ axes: { ...this._draft!.axes, [key]: { ...axis, title } } })
      )}
      ${bounds
        ? html`<div class="pair">${this._typedField(`${key}-min`, this._t('axisMin'), error)}${this._typedField(`${key}-max`, this._t('axisMax'))}</div>`
        : nothing}
    </fieldset>`;
  }

  private _setSeries(index: number, change: Partial<ChartSeriesOptions>): void {
    const list = [...(this._draft!.series ?? [])];
    while (list.length <= index) list.push(null);
    const next = { ...list[index], ...change };
    for (const key of Object.keys(next) as Array<keyof ChartSeriesOptions>) if (!next[key]) delete next[key];
    list[index] = Object.keys(next).length > 0 ? next : null;
    this._set({ series: list.some(Boolean) ? list : undefined });
  }

  private _renderSeries(data: ChartData, index: number): TemplateResult {
    const { type, stacking } = this._draft!;
    const options = this._draft!.series?.[index] ?? {};
    const { name } = data.series[index];
    const id = `chart-series-${index}`;
    return html`<fieldset>
      <legend>${this._t('seriesNumber', { number: index + 1, name })}</legend>
      ${this._textField(`${id}-name`, this._t('seriesName'), options.name ?? '', (value) => this._setSeries(index, { name: value }))}
      ${type === 'combo'
        ? html`<div class="pair">
            ${this._selectField(
              `${id}-type`,
              this._t('seriesType'),
              (['column', 'line', 'area'] as const).map((t) => [t, this.l10n.t(this.l10n.strings.charts.typesShort[t])] as const),
              seriesKind(this._draft!, index, data.series.length),
              (value) => this._setSeries(index, { type: value })
            )}
            ${this._selectField(
              `${id}-axis`,
              this._t('seriesAxis'),
              [['primary', this._t('primary')], ['secondary', this._t('secondary')]],
              options.axis ?? 'primary',
              (value) => this._setSeries(index, { axis: value === 'primary' ? undefined : value })
            )}
          </div>`
        : nothing}
      <div class="row">
        ${ROUND.has(type)
          ? nothing
          : html`${this._checkField(`${id}-own`, this._t('ownColor'), options.color !== undefined, (on) =>
              this._setSeries(index, { color: on ? SERIES_COLORS[index % SERIES_COLORS.length] : undefined })
            )}
            ${options.color !== undefined
              ? html`<label class="check"
                  >${this._t('color')}<input
                    type="color"
                    id="${id}-color"
                    ?disabled=${this.readOnly}
                    .value="${/^#[0-9a-f]{6}$/i.test(options.color) ? options.color : '#000000'}"
                    @input="${(e: Event) => this._setSeries(index, { color: (e.target as HTMLInputElement).value })}"
                /></label>`
              : nothing}
            ${stacking && type !== 'scatter' ? nothing : this._checkField(`${id}-trend`, this._t('trendline'), options.trendline === true, (on) => this._setSeries(index, { trendline: on || undefined }))}`}
      </div>
    </fieldset>`;
  }

  private _renderFields(draft: ChartDraft): TemplateResult {
    const { data, problem, field } = this._result;
    const { charts } = this.l10n.strings;
    const headers = draft.headers === 'auto' ? 'auto' : draft.headers.row ? (draft.headers.col ? 'both' : 'row') : draft.headers.col ? 'col' : 'none';
    const axes = this._axisKeys();
    return html`<div class="fields">
      <fieldset>
        <legend>${this._t('type')}</legend>
        <div class="types">
          ${CHART_TYPES.map(
            (type) => html`<label class="type">
              <input
                type="radio"
                name="chart-type"
                value="${type}"
                ?data-initial=${type === draft.type}
                .checked=${type === draft.type}
                ?disabled=${this.readOnly}
                @change="${() => this._set({ type })}"
              />
              <svg viewBox="0 0 26 24" class="${DRAWN.has(type) ? 'drawn' : ''}" aria-hidden="true">${svg`<path d=${TYPE_ICONS[type]}></path>`}</svg>
              ${this.l10n.t(charts.typesShort[type])}
            </label>`
          )}
        </div>
      </fieldset>
      ${STACKABLE.has(draft.type)
        ? this._selectField(
            'chart-stacking',
            this._t('stacking'),
            [['none', this._t('stackNone')], ['stacked', this._t('stackStacked')], ['percent', this._t('stackPercent')]],
            draft.stacking ?? 'none',
            (value) => this._set({ stacking: value === 'none' ? undefined : value })
          )
        : nothing}
      ${this._textField('chart-source', this._t('source'), draft.source, (source) => this._set({ source }), {
        hint: this._t('sourceHint'),
        error: this._tried && field === 'source' ? problem : undefined,
      })}
      <div class="pair">
        ${this._selectField(
          'chart-series-in',
          this._t('seriesIn'),
          [['auto', this._t('seriesAuto')], ['columns', this._t('seriesColumns')], ['rows', this._t('seriesRows')]],
          draft.seriesIn,
          (seriesIn) => this._set({ seriesIn })
        )}
        ${this._selectField(
          'chart-headers',
          this._t('headers'),
          [['auto', this._t('headersAuto')], ['both', this._t('headersBoth')], ['row', this._t('headersRow')], ['col', this._t('headersCol')], ['none', this._t('headersNone')]],
          headers,
          (value) => this._set({ headers: value === 'auto' ? 'auto' : { ...HEADERS[value] } })
        )}
      </div>
      ${this._textField('chart-title', this._t('title'), draft.title ?? '', (title) => this._set({ title: title || undefined }))}
      ${this._textField('chart-alt', this._t('alt'), draft.alt ?? '', (alt) => this._set({ alt: alt || undefined }), { lines: 2, hint: this._t('altHint') })}
      ${this._selectField(
        'chart-legend',
        this._t('legend'),
        LEGEND_POSITIONS.map((p) => [p, this.l10n.t(charts.legends[p])] as const),
        draft.legend,
        (legend) => this._set({ legend })
      )}
      ${this._checkField('chart-labels', this._t('dataLabels'), draft.dataLabels, (dataLabels) => this._set({ dataLabels }))}
      ${axes.length > 0 ? this._section('axes', this._t('axes'), () => axes.map((key) => this._renderAxis(key))) : nothing}
      ${data && data.series.length > 0
        ? this._section('series', this._t('seriesOptions'), () => (draft.type === 'pie' ? [0] : [...data.series.keys()]).map((i) => this._renderSeries(data, i)))
        : nothing}
      ${this._section(
        'place',
        this._t('place'),
        () => html`${this._textField('chart-cell', this._t('cell'), draft.cell, (cell) => this._set({ cell }), { error: field === 'place' ? problem : undefined })}
          <div class="pair">${this._typedField('width', this._t('width'))}${this._typedField('height', this._t('height'))}</div>`
      )}
    </div>`;
  }

  protected render(): TemplateResult | typeof nothing {
    const draft = this._draft;
    if (!draft) return nothing;
    const { data, left, problem, field } = this._result;
    return this._dialog(
      this._t(this.existing ? 'editTitle' : 'createTitle'),
      html`<form novalidate @submit="${this._save}">
        <div class="columns">
          ${this._renderFields(draft)}
          <div class="preview">
            <h3>${this._t('preview')}</h3>
            <y11n-chart inert .l10n=${this.l10n} .data=${data} .options=${this._filled()} .left=${left ?? null} .problem=${data ? '' : field === 'source' ? (problem ?? '') : ''}></y11n-chart>
            <p class="hint" role="status">${this._described}</p>
          </div>
        </div>
        ${this._statusLine()}
        <div class="buttons">
          ${this.readOnly ? nothing : html`<button id="chart-save" type="submit" class="primary">${this._t(this.existing ? 'save' : 'create')}</button>`}
          <button id="chart-close" type="button" @click="${this._close}">${this._t(this.readOnly ? 'close' : 'cancel')}</button>
          ${this.existing && !this.readOnly
            ? html`<button id="chart-remove" type="button" class="apart" @click="${() => this._emit('chart-remove')}">${this._t('remove')}</button>`
            : nothing}
        </div>
      </form>`
    );
  }
}

if (!customElements.get('y11n-chart-dialog')) customElements.define('y11n-chart-dialog', Y11nChartDialog);

declare global {
  interface HTMLElementTagNameMap {
    'y11n-chart-dialog': Y11nChartDialog;
  }
}
