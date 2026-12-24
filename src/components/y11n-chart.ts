import { LitElement, css, html, nothing, svg } from 'lit';
import type { PropertyValues, SVGTemplateResult, TemplateResult } from 'lit';
import { property, state } from 'lit/decorators.js';
import type { ChartData } from '../charts/data.js';
import { categoryText, chartTitle, describeChart, describePoint, pointValue, shareText } from '../charts/describe.js';
import { type ChartGeometry, type ChartMark, type ChartOptions, layoutChart, markerPath, seriesName } from '../charts/geometry.js';
import { type PointAt, movePoint } from '../charts/navigate.js';
import { DASHES, PATTERNS, SERIES_COLORS, lookOf } from '../charts/palette.js';
import { inlineStyle } from '../directives/inline-style.js';
import { type ChartLocalization, chartLocalizer } from '../i18n/chart-messages.js';
import type { Message, MessageParams } from '../i18n/localize.js';
import type { ChartsStrings } from '../i18n/ns/charts.js';
import type { SpreadsheetStringsOverride } from '../i18n/strings.js';

/** A point of a chart: the detail of `chart-point-select`. */
export type ChartPointDetail = PointAt;

/** A button beside the title, for what a host does with the chart. */
export interface ChartAction {
  id: string;
  label: string;
  /** SVG path data in a box of 16 by 16, stroked */
  icon: string;
}

type Text = Exclude<keyof ChartsStrings, 'types' | 'typesShort' | 'stackedTypes' | 'legends'>;

/** Rows of the table at a time. */
const PAGE = 1000;
const LEGEND_MAX = 16;
const TOOLTIP_MAX = 10;
const TABLE_ICON = 'M2 3h12v10H2zM2 6.5h12M2 10h12M6.5 6.5V13';
const CHART_ICON = 'M2 2v12h12M5 11V8M8.5 11V4M12 11V6.5';

let ids = 0;

/**
 * `<y11n-chart>` -- A chart that can be read without seeing it: a figure with
 * a title, a description in words, the values as a table, and points that the
 * keyboard moves through.
 *
 * @fires chart-point-select - Enter on a point, with `pointSelect` on (`ChartPointDetail`)
 * @fires chart-action - A button of `actions` was used (`{ id }`)
 * @fires chart-leave - Escape in the plot or the table
 *
 * @cssprop --ls-chart-1 - Colour of the first series, up to `--ls-chart-8`
 * @cssprop --ls-chart-pattern - Colour of the pattern lines on bars and slices
 */
export class Y11nChart extends LitElement {
  /** What to draw */
  @property({ attribute: false }) data: ChartData | null = null;
  /** How to draw it */
  @property({ attribute: false }) options: ChartOptions = { type: 'column' };
  /** Language and number separators, as a BCP 47 tag */
  @property({ type: String }) locale = '';
  /** Texts in place of the built-in ones */
  @property({ attribute: false }) strings: SpreadsheetStringsOverride | null = null;
  /** Level of the title as a heading */
  @property({ type: Number, attribute: 'heading-level' }) headingLevel = 3;
  /** Show the description to everyone, not only to screen readers */
  @property({ type: Boolean, attribute: 'show-description' }) showDescription = false;
  /** The drawing, or the same values as a table */
  @property({ type: String, reflect: true }) view: 'chart' | 'table' = 'chart';
  /** Enter on a point does something: `chart-point-select` is fired */
  @property({ type: Boolean, attribute: 'point-select' }) pointSelect = false;
  @property({ attribute: false }) actions: readonly ChartAction[] = [];
  /** Said and shown in place of the drawing: why there is none */
  @property({ type: String }) problem = '';
  /** What the data has beyond what is in `data` */
  @property({ attribute: false }) left: { series: number; points: number } | null = null;
  /** Out of sight: nothing is drawn until it isn't */
  @property({ type: Boolean }) idle = false;
  /** The grid's own localization; `locale` and `strings` are for pages */
  @property({ attribute: false }) l10n: ChartLocalization | null = null;

  @state() private _size = { width: 480, height: 240 };
  /** The point the keyboard is on */
  @state() private _at: PointAt | null = null;
  @state() private _hover: PointAt | null = null;
  @state() private _page = 0;
  /** Which of the two elements that stand for points has the focus */
  @state() private _proxy = 0;
  @state() private _plotFocused = false;
  private _focusNext: 'point' | 'plot' | 'table' | null = null;
  /** What had the focus before an update, which can take it away: the data of a chart may go at any time */
  private _held: Element | null = null;
  private _observer: ResizeObserver | null = null;
  private _observed: Element | null = null;
  private _drawn: ChartGeometry | null = null;
  private _own: ChartLocalization | null = null;
  private readonly _uid = `ls-chart-${++ids}`;

  static styles = css`
    :host {
      display: block;
      box-sizing: border-box;
      min-width: 0;
      height: 320px;
      container-type: inline-size;
      color: var(--ls-text-color, #333);
      background: var(--ls-cell-bg, #fff);
      font-family: var(--ls-font-family, system-ui, -apple-system, sans-serif);
      font-size: 13px;
      --_surface: var(--ls-cell-bg, #fff);
      --_text: var(--ls-text-color, #333);
      --_muted: color-mix(in srgb, var(--_text) 80%, var(--_surface));
      --_line: var(--ls-border-color, #e0e0e0);
      --_ink: var(--ls-chart-pattern, #fff);
    }

    * {
      box-sizing: border-box;
    }

    figure {
      display: flex;
      flex-direction: column;
      gap: 4px;
      height: 100%;
      margin: 0;
      padding: 8px;
    }

    .head {
      display: flex;
      align-items: flex-start;
      gap: 6px;
      flex: none;
    }

    .title {
      flex: 1;
      min-width: 0;
      padding: 2px 0;
      font-weight: 600;
      font-size: 14px;
      overflow-wrap: anywhere;
    }

    .buttons {
      display: flex;
      flex: none;
      gap: 2px;
    }

    /* Little room: the title takes it, and the buttons come over it when they are wanted */
    @container (max-width: 300px) {
      .head {
        position: relative;
      }

      .title {
        overflow: hidden;
        text-overflow: ellipsis;
        white-space: nowrap;
      }

      @media (hover: hover) {
        .buttons {
          position: absolute;
          inset-inline-end: 0;
          z-index: 1;
          background: var(--_surface);
          opacity: 0;
        }

        figure:hover .buttons,
        figure:focus-within .buttons {
          opacity: 1;
        }
      }
    }

    button {
      min-width: 24px;
      min-height: 24px;
      padding: 3px;
      font: inherit;
      color: inherit;
      background: transparent;
      border: 1px solid transparent;
      border-radius: 3px;
      cursor: pointer;
    }

    button:hover {
      background: var(--ls-header-bg, #f3f3f3);
      border-color: var(--_line);
    }

    button:disabled {
      opacity: 0.5;
      cursor: default;
    }

    button:focus-visible,
    .plot:focus-visible,
    .table:focus-visible {
      outline: var(--ls-focus-ring, 2px solid #1a73e8);
      outline-offset: 1px;
    }

    button svg {
      display: block;
      width: 16px;
      height: 16px;
      fill: none;
      stroke: currentColor;
      stroke-width: 1.5;
    }

    .description {
      flex: none;
      margin: 0;
      line-height: 1.45;
    }

    .body {
      display: flex;
      flex-direction: column;
      flex: 1;
      gap: 4px;
      min-height: 0;
      min-width: 0;
    }

    .body.right {
      flex-direction: row;
      align-items: center;
    }

    .body.top {
      flex-direction: column-reverse;
    }

    .plot {
      position: relative;
      flex: 1;
      align-self: stretch;
      min-width: 0;
      min-height: 0;
      border-radius: 2px;
      touch-action: pan-x pan-y;
    }

    .plot > svg {
      position: absolute;
      inset: 0;
      display: block;
      overflow: visible;
    }

    text {
      fill: var(--_muted);
      font-size: 12px;
    }

    text.label,
    text.name {
      fill: var(--_text);
      stroke: var(--_surface);
      stroke-width: 3px;
      stroke-linejoin: round;
      paint-order: stroke;
    }

    text.title,
    text.name {
      font-weight: 600;
    }

    text.title {
      fill: var(--_muted);
      font-size: 12px;
    }

    .legend {
      display: flex;
      flex-wrap: wrap;
      flex: none;
      gap: 2px 12px;
      max-height: 40%;
      margin: 0;
      padding: 0 4px;
      overflow: hidden;
      list-style: none;
    }

    .right > .legend {
      flex-direction: column;
      flex-wrap: nowrap;
      max-width: 35%;
      max-height: 100%;
    }

    /* Beside a round chart where there is room for it: asked of the chart, since the legend changes the size of the plot */
    @container (min-width: 270px) {
      .body.side {
        flex-direction: row;
        align-items: center;
      }

      .side > .legend {
        flex-direction: column;
        flex-wrap: nowrap;
        max-width: 35%;
        max-height: 100%;
      }
    }

    .legend li {
      display: flex;
      align-items: center;
      gap: 5px;
      min-width: 0;
      max-width: 100%;
    }

    .legend span,
    .tip span {
      overflow: hidden;
      text-overflow: ellipsis;
      white-space: nowrap;
    }

    .legend svg,
    .tip svg {
      flex: none;
      width: 20px;
      height: 12px;
    }

    /* Two rings, so that one of them shows on any colour */
    .point {
      position: absolute;
      width: 24px;
      height: 24px;
      margin: -12px 0 0 -12px;
      border-radius: 50%;
      outline: none;
      pointer-events: none;
    }

    .point:focus {
      border: 2px solid var(--_text);
      box-shadow:
        0 0 0 2px var(--_surface),
        inset 0 0 0 2px var(--_surface);
    }

    .tip {
      position: absolute;
      z-index: 1;
      max-width: min(260px, 90%);
      padding: 6px 8px;
      color: var(--_text);
      background: var(--ls-filter-menu-bg, var(--_surface));
      border: 1px solid var(--_line);
      border-radius: 4px;
      box-shadow: var(--ls-editor-shadow, 0 2px 6px rgba(0, 0, 0, 0.2));
      font-size: 12px;
      line-height: 1.5;
    }

    .tip div {
      display: flex;
      align-items: center;
      gap: 6px;
    }

    .tip .current span {
      text-decoration: underline;
    }

    .hint {
      position: absolute;
      inset: auto 0 0;
      padding: 3px 6px;
      font-size: 12px;
      color: var(--_text);
      background: var(--ls-header-bg, #f3f3f3);
      border: 1px solid var(--_line);
      border-radius: 3px;
    }

    .problem {
      display: grid;
      flex: 1;
      place-items: center;
      padding: 12px;
      text-align: center;
    }

    .table {
      flex: 1;
      min-height: 0;
      overflow: auto;
    }

    table {
      border-collapse: collapse;
    }

    caption {
      text-align: start;
    }

    th,
    td {
      padding: 3px 8px;
      border: 1px solid var(--_line);
      text-align: start;
    }

    th {
      background: var(--ls-header-bg, #f3f3f3);
      font-weight: 600;
    }

    thead th {
      position: sticky;
      top: 0;
    }

    td {
      text-align: end;
      font-variant-numeric: tabular-nums;
      white-space: nowrap;
    }

    .pages {
      display: flex;
      align-items: center;
      gap: 8px;
      flex: none;
    }

    .pages button {
      padding: 3px 8px;
      border-color: currentColor;
    }

    .sr-only {
      position: absolute;
      width: 1px;
      height: 1px;
      margin: -1px;
      padding: 0;
      overflow: hidden;
      clip-path: inset(50%);
      white-space: nowrap;
      border: 0;
    }

    @media (forced-colors: active) {
      :host {
        --_surface: Canvas;
        --_text: CanvasText;
        --_muted: CanvasText;
        --_line: GrayText;
        --_ink: Canvas;
      }

      /* What is drawn says its colors itself; the icons of buttons follow their button */
      .plot svg,
      .legend svg,
      .tip svg {
        forced-color-adjust: none;
      }

      .fill {
        fill: CanvasText;
      }

      .stroke {
        stroke: CanvasText;
      }

      .point:focus {
        outline: 3px solid Highlight;
      }

      button {
        border-color: ButtonText;
      }
    }
  `;

  private get _l(): ChartLocalization {
    return this.l10n ?? (this._own ??= chartLocalizer.resolve(this.locale, this.strings));
  }

  private _t(key: Text, params?: MessageParams): string {
    return this._l.t(this._l.strings.charts[key] as Message, params);
  }

  private get _locale() {
    return this._l.explicit ? this._l.locale : null;
  }

  /** Focus the plot, or the first control when there is none. */
  focus(options?: FocusOptions): void {
    const target = this.renderRoot.querySelector<HTMLElement>('.plot') ?? this.renderRoot.querySelector<HTMLElement>('.table, button');
    target?.focus(options);
  }

  /** Put the focus on one of the buttons of `actions`. */
  focusAction(id: string): void {
    this.renderRoot.querySelector<HTMLElement>(`[data-action="${id}"]`)?.focus();
  }

  connectedCallback(): void {
    super.connectedCallback();
    if (typeof ResizeObserver !== 'undefined') {
      this._observer = new ResizeObserver(() => this._measure());
      if (this._observed) this._observer.observe(this._observed);
    }
  }

  disconnectedCallback(): void {
    super.disconnectedCallback();
    this._observer?.disconnect();
    this._observer = null;
    window.removeEventListener('keydown', this._dismissTip, true);
  }

  private _measure(): void {
    const { clientWidth: width, clientHeight: height } = this._observed ?? { clientWidth: 0, clientHeight: 0 };
    if (width > 0 && height > 0 && (width !== this._size.width || height !== this._size.height)) this._size = { width, height };
  }

  protected willUpdate(changed: PropertyValues<this>): void {
    this._held = this.hasUpdated ? (this.shadowRoot?.activeElement ?? null) : null;
    if (changed.has('locale') || changed.has('strings')) this._own = null;
    const known = changed as Map<PropertyKey, unknown>;
    if (known.has('data') || known.has('options')) {
      this._hover = null;
      const count = this.data?.categories.length ?? 0;
      const series = this.data?.series.length ?? 0;
      if (this._at && (this._at.point >= count || this._at.series >= series)) this._at = null;
      if (this._page * PAGE >= count) this._page = 0;
    }
    const empty = !this.data || this.data.categories.length === 0 || !this.data.series.some((s) => s.values.some((v) => v !== null));
    if (empty || this.problem || this.view === 'table' || (this.idle && !this._drawn)) this._drawn = null;
    else if (!this._drawn || known.has('data') || known.has('options') || known.has('_size') || known.has('l10n') || known.has('locale')) {
      this._drawn = layoutChart(this.data!, this.options, this._size, this._locale);
    }
  }

  protected updated(): void {
    const plot = this.renderRoot.querySelector('.plot');
    if (plot !== this._observed) {
      if (this._observed) this._observer?.unobserve(this._observed);
      this._observed = plot;
      if (plot) {
        // Its first call comes before the first paint, so it is never seen at another size
        this._observer?.observe(plot);
      }
    }
    const next = this._focusNext;
    this._focusNext = null;
    if (!next) {
      if (this._held && !this._held.isConnected) this._focusLeft();
      return;
    }
    // Focusing changes what is drawn (the hint, the values): once this update is over
    queueMicrotask(() => {
      if (next === 'point') this.renderRoot.querySelectorAll<HTMLElement>('.point')[this._proxy]?.focus();
      else if (next === 'plot') this.focus();
      else this.renderRoot.querySelector<HTMLElement>('.table')?.focus();
    });
  }

  /** The element with the focus is gone: go to what is left, or out of the chart. */
  private _focusLeft(): void {
    this._plotFocused = false;
    this.focus();
    if (!this.shadowRoot?.activeElement) this._fire('chart-leave');
  }

  private _fire(name: string, detail?: unknown): void {
    this.dispatchEvent(new CustomEvent(name, { detail, bubbles: true, composed: true }));
  }

  // ─── Keyboard ─────────────────────────────────────────

  private _goTo(at: PointAt): void {
    this._at = at;
    this._hover = null;
    // The other of the two takes the focus: a move is then a focus change, which every screen reader reads
    this._proxy = 1 - this._proxy;
    this._focusNext = 'point';
  }

  private _handleKeydown = (e: KeyboardEvent): void => {
    if (e.ctrlKey || e.metaKey || e.altKey || !this._drawn || !this.data) return;
    const onPoint = (e.target as HTMLElement).classList.contains('point');
    const { series } = this._drawn;
    let handled = true;
    if (e.key === 'Escape') {
      if (onPoint) this._focusNext = 'plot';
      else this._fire('chart-leave');
      this.requestUpdate();
    } else if (e.key === 't' || e.key === 'T') {
      this.view = 'table';
      this._focusNext = 'table';
    } else if (e.key === 'Enter' && onPoint && this._at && this.pointSelect) {
      this._fire('chart-point-select', { ...this._at });
    } else {
      const from = this._at ?? { series: series[0] ?? 0, point: 0 };
      const to = movePoint(from, e.key, this.data, series);
      // The first arrow key from the plot goes to the point that was left, or the first
      const first = !onPoint && e.key.startsWith('Arrow');
      if (to) this._goTo(first ? from : to);
      else handled = false;
    }
    if (handled) {
      e.preventDefault();
      e.stopPropagation();
    }
  };

  // ─── Pointer ──────────────────────────────────────────

  private _pointAt(e: PointerEvent | MouseEvent): PointAt | null {
    const box = this._observed?.getBoundingClientRect();
    if (!box || !this._drawn) return null;
    // The grid may be scaled
    const scale = box.width > 0 ? this._size.width / box.width : 1;
    return this._drawn.nearest((e.clientX - box.left) * scale, (e.clientY - box.top) * scale);
  }

  private _handleMove = (e: PointerEvent): void => {
    // The pointer may go onto the values it brought up
    if ((e.target as Element).closest?.('.tip')) return;
    const at = this._pointAt(e);
    if (at?.series === this._hover?.series && at?.point === this._hover?.point) return;
    if (at && !this._hover) window.addEventListener('keydown', this._dismissTip, true);
    this._setHover(at);
  };

  private _handleOut = (): void => this._setHover(null);

  private _setHover(at: PointAt | null): void {
    this._hover = at;
    if (!at) window.removeEventListener('keydown', this._dismissTip, true);
  }

  private _dismissTip = (e: KeyboardEvent): void => {
    if (e.key === 'Escape') this._setHover(null);
  };

  private _handleClick = (e: MouseEvent): void => {
    const at = this._pointAt(e);
    if (at) this._goTo(at);
  };

  // ─── Rendering ────────────────────────────────────────

  private _color(look: number, slice: boolean): string {
    const { color } = lookOf(look);
    return (!slice && this.options.series?.[look]?.color) || `var(--ls-chart-${color + 1}, ${SERIES_COLORS[color]})`;
  }

  /** The tile a bar or slice is filled with; its plain colour for the first. */
  private _patterns(looks: number[], slices: boolean): SVGTemplateResult {
    return svg`<defs>${looks.map((look) => {
      const lines = PATTERNS[lookOf(look).pattern];
      return svg`<pattern id="${this._uid}-${look}" width="8" height="8" patternUnits="userSpaceOnUse">
        <rect class="fill" width="8" height="8" fill=${this._color(look, slices)}></rect>
        ${lines ? svg`<path d=${lines} fill="none" stroke="var(--_ink)" stroke-width="1.5" stroke-opacity="0.7"></path>` : nothing}
      </pattern>`;
    })}</defs>`;
  }

  private _mark(mark: ChartMark): SVGTemplateResult {
    const { kind, look, d } = mark;
    const slice = kind === 'slice';
    const color = this._color(look, slice);
    switch (kind) {
      case 'bar':
      case 'slice': {
        const on = this._hover && mark.point === this._hover.point && mark.series === this._hover.series;
        return svg`<path d=${d} fill="url(#${this._uid}-${look})" stroke=${on ? 'var(--_text)' : slice ? 'var(--_surface)' : 'none'} stroke-width=${on ? 1.5 : 2} stroke-linejoin="round"></path>`;
      }
      case 'area':
        return svg`<path d=${d} fill="url(#${this._uid}-${look})" fill-opacity=${this.options.stacking ? 0.75 : 0.3}></path>`;
      case 'marker':
        return svg`<path class="fill" d=${d} fill=${color} stroke="var(--_surface)" stroke-width="1.5" paint-order="stroke"></path>`;
      case 'trend':
        return svg`<path class="stroke" d=${d} fill="none" stroke=${color} stroke-width="1.5" stroke-dasharray="6 4" stroke-opacity="0.85"></path>`;
      default:
        return svg`<path class="stroke" d=${d} fill="none" stroke=${color} stroke-width="2" stroke-linejoin="round" stroke-dasharray=${DASHES[lookOf(look).pattern] || nothing}></path>`;
    }
  }

  /** A sample of how a series is drawn, for the legend and the values at the pointer. */
  private _key(look: number, kind: ChartMark['kind']): TemplateResult {
    const color = this._color(look, kind === 'slice');
    const line = kind === 'line' || kind === 'trend';
    return html`<svg viewBox="0 0 20 12" aria-hidden="true">
      ${line || kind === 'marker'
        ? svg`${line ? svg`<path class="stroke" d="M0 6H20" stroke=${color} stroke-width="2" stroke-dasharray=${DASHES[lookOf(look).pattern] || nothing}></path>` : nothing}
            <path class="fill" d=${markerPath({ x: 10, y: 6 }, look)} fill=${color}></path>`
        : svg`<rect x="2" width="16" height="12" rx="2" fill="url(#${this._uid}-${look})"></rect>`}
    </svg>`;
  }

  private _kindOf(series: number, point: number): { look: number; kind: ChartMark['kind'] } {
    const kinds = new Set(this._drawn!.marks.filter((m) => m.series === series).map((m) => m.kind));
    if (kinds.has('slice')) return { look: point, kind: 'slice' };
    return { look: series, kind: kinds.has('bar') ? 'bar' : kinds.has('line') ? 'line' : 'marker' };
  }

  private _renderTip(at: PointAt, drawn: ChartGeometry): TemplateResult {
    const data = this.data!;
    const p = this._placeOf(at, drawn);
    const all = drawn.byCategory ? drawn.series : [at.series];
    // Around the point it is of, and never off the chart
    const listed = all.length <= TOOLTIP_MAX ? all : [...new Set([at.series, ...all])].slice(0, TOOLTIP_MAX);
    const toLeft = p.x > drawn.width / 2;
    const below = p.y < drawn.height / 2;
    return html`<div
      class="tip"
      aria-hidden="true"
      style=${inlineStyle({
        [toLeft ? 'right' : 'left']: `${Math.max(0, (toLeft ? drawn.width - p.x : p.x) + 16)}px`,
        [below ? 'top' : 'bottom']: `${Math.max(0, below ? p.y - 12 : drawn.height - p.y - 12)}px`,
      })}
    >
      ${categoryText(data, at.point, this._l)}
      ${listed.map((s) => {
        const { look, kind } = this._kindOf(s, at.point);
        const share = shareText(data, this.options, s, at.point, this._l);
        return html`<div class=${s === at.series && listed.length > 1 ? 'current' : ''}>
          ${this._key(look, kind)}<strong>${pointValue(data, s, at.point, this._l)}</strong>${share ? html`<span>${share}</span>` : nothing}<span>${seriesName(data, this.options, s)}</span>
        </div>`;
      })}
    </div>`;
  }

  /** Where a point is; for a gap, where it would be as near as can be told. */
  private _placeOf(at: PointAt, drawn: ChartGeometry): { x: number; y: number } {
    const own = drawn.locate(at.series, at.point);
    if (own) return own;
    for (const s of drawn.series) {
      const other = drawn.locate(s, at.point);
      if (other) return other;
    }
    const { left, right, top, bottom } = drawn.plot;
    const count = this.data!.categories.length;
    const along = (at.point + 0.5) / Math.max(1, count);
    return this.options.type === 'bar' ? { x: left, y: top + along * (bottom - top) } : { x: left + along * (right - left), y: bottom };
  }

  private _renderPlot(drawn: ChartGeometry, title: string): TemplateResult {
    const data = this.data!;
    const at = this._at;
    const place = at && this._placeOf(at, drawn);
    const looks = [...new Set(drawn.marks.filter((m) => m.kind === 'bar' || m.kind === 'slice' || m.kind === 'area').map((m) => m.look))];
    const onPoint = this._plotFocused && this.renderRoot instanceof ShadowRoot && this.renderRoot.activeElement?.classList.contains('point');
    const tip = this._hover ?? (onPoint || this._focusNext === 'point' ? at : null);
    const cross = this._hover && drawn.byCategory && drawn.marks.some((m) => m.kind === 'line') && drawn.locate(this._hover.series, this._hover.point);
    return html`<div
      class="plot"
      role="application"
      aria-roledescription=${this._t('roleDescription')}
      aria-label=${title}
      aria-describedby="hint"
      tabindex=${onPoint || this._focusNext === 'point' ? -1 : 0}
      @keydown=${this._handleKeydown}
      @focusin=${() => (this._plotFocused = true)}
      @focusout=${(e: FocusEvent) => {
        if (!(e.currentTarget as Element).contains(e.relatedTarget as Node | null)) this._plotFocused = false;
        this.requestUpdate();
      }}
      @pointermove=${this._handleMove}
      @pointerleave=${this._handleOut}
      @click=${this._handleClick}
    >
      <svg width=${drawn.width} height=${drawn.height} viewBox="0 0 ${drawn.width} ${drawn.height}" aria-hidden="true">
        ${this._patterns(looks, drawn.marks[0]?.kind === 'slice')}
        <path d=${drawn.grid} fill="none" stroke="var(--_line)" stroke-width="1"></path>
        ${drawn.marks.map((mark) => this._mark(mark))}
        <path d=${drawn.base} fill="none" stroke="var(--_muted)" stroke-width="1"></path>
        ${cross ? svg`<path d="M${cross.x} ${drawn.plot.top}V${drawn.plot.bottom}" stroke="var(--_muted)" stroke-width="1"></path>` : nothing}
        ${drawn.texts.map(
          (t) =>
            svg`<text class=${t.kind} x=${t.x} y=${t.y} text-anchor=${t.anchor} transform=${t.turned ? `rotate(-90 ${t.x} ${t.y})` : nothing}>${t.text}</text>`
        )}
      </svg>
      ${[0, 1].map(
        (i) => html`<div
          class="point"
          role="img"
          tabindex="-1"
          aria-label=${at && i === this._proxy ? describePoint(data, this.options, at.series, at.point, this._l) : nothing}
          aria-hidden=${at && i === this._proxy ? nothing : 'true'}
          style=${inlineStyle(place ? { left: `${place.x}px`, top: `${place.y}px` } : {})}
        ></div>`
      )}
      ${tip ? this._renderTip(tip, drawn) : nothing}
      <div id="hint" class=${this._plotFocused && !onPoint && this._focusNext !== 'point' && this._byKeyboard() ? 'hint' : 'sr-only'}>
        ${this._t(this.pointSelect ? 'keyHintGoTo' : 'keyHint')}
      </div>
    </div>`;
  }

  /** Whether the plot shows its focus: with the pointer it doesn't, and needs no keys explained. */
  private _byKeyboard(): boolean {
    try {
      return this._observed?.matches(':focus-visible') ?? false;
    } catch {
      return true;
    }
  }

  private _renderLegend(drawn: ChartGeometry): TemplateResult | typeof nothing {
    const { legend } = drawn;
    if (legend.length === 0) return nothing;
    const shown = legend.slice(0, LEGEND_MAX);
    // The names are in the description and the table: here they would be read once more
    return html`<ul class="legend" aria-hidden="true">
      ${shown.map((item) => html`<li>${this._key(item.look, item.kind)}<span>${item.name}</span></li>`)}
      ${legend.length > shown.length ? html`<li>+${legend.length - shown.length}</li>` : nothing}
    </ul>`;
  }

  private _legendPlace(drawn: ChartGeometry): string {
    const wanted = this.options.legend ?? 'auto';
    if (wanted !== 'auto') return wanted;
    return drawn.marks[0]?.kind === 'slice' ? 'side' : 'bottom';
  }

  private _renderTable(title: string): TemplateResult {
    const data = this.data;
    const count = data?.categories.length ?? 0;
    const from = this._page * PAGE;
    const to = Math.min(count, from + PAGE);
    const series = data?.series ?? [];
    const points = Array.from({ length: to - from }, (_, i) => from + i);
    return html`<div
        class="table"
        role="region"
        tabindex="0"
        aria-label=${this._t('tableRegion', { title })}
        @keydown=${(e: KeyboardEvent) => {
          if (e.key !== 'Escape') return;
          e.stopPropagation();
          this._fire('chart-leave');
        }}
      >
        <table>
          <caption class="sr-only">${title}</caption>
          <thead>
            <tr>
              <th scope="col">${this.options.axes?.category?.title ?? data?.categoryName ?? this._t('category')}</th>
              ${series.map((_, s) => html`<th scope="col">${seriesName(data!, this.options, s)}</th>`)}
            </tr>
          </thead>
          <tbody>
            ${points.map(
              (p) => html`<tr>
                <th scope="row">${categoryText(data!, p, this._l)}</th>
                ${series.map((_, s) => html`<td>${pointValue(data!, s, p, this._l)}</td>`)}
              </tr>`
            )}
          </tbody>
        </table>
      </div>
      ${count > PAGE
        ? html`<div class="pages">
            <button type="button" ?disabled=${from === 0} @click=${() => this._page--}>${this._t('previousPage')}</button>
            <span role="status">${this._t('tablePage', { from: from + 1, to, count })}</span>
            <button type="button" ?disabled=${to === count} @click=${() => this._page++}>${this._t('nextPage')}</button>
          </div>`
        : nothing}`;
  }

  private _button(id: string, label: string, icon: string, run: () => void): TemplateResult {
    return html`<button type="button" data-action=${id} aria-label=${label} title=${label} @click=${run}>
      <svg viewBox="0 0 16 16" aria-hidden="true"><path d=${icon}></path></svg>
    </button>`;
  }

  protected render(): TemplateResult {
    const { data, options } = this;
    const title = chartTitle(data, options, this._l);
    const table = this.view === 'table';
    const described = this.problem || (data ? describeChart(data, options, this._l, this.left ?? undefined) : this._t('noData'));
    const drawn = this._drawn;
    return html`<figure aria-labelledby="title" lang=${this._l.explicit ? this._l.tag : nothing}>
      <div class="head" part="head">
        <div id="title" class="title" role="heading" aria-level=${this.headingLevel}>${title}</div>
        <div class="buttons">
          ${data && !this.problem
            ? this._button('view', this._t(table ? 'showChart' : 'showTable'), table ? CHART_ICON : TABLE_ICON, () => (this.view = table ? 'chart' : 'table'))
            : nothing}
          ${this.actions.map(({ id, label, icon }) => this._button(id, label, icon, () => this._fire('chart-action', { id })))}
        </div>
      </div>
      <div class="description ${this.showDescription ? '' : 'sr-only'}">
        ${options.alt ? html`<p class="description">${options.alt}</p>` : nothing}
        <p class="description">${described}</p>
      </div>
      ${table && data && !this.problem
        ? this._renderTable(title)
        : drawn
          ? html`<div class="body ${this._legendPlace(drawn)}">${this._renderPlot(drawn, title)}${this._renderLegend(drawn)}</div>`
          : this.idle && !this.problem && data
            ? nothing
            : html`<div class="problem" aria-hidden="true">${this.problem || this._t('noData')}</div>`}
    </figure>`;
  }
}

// The grid and a page may both load it, from different files
if (!customElements.get('y11n-chart')) customElements.define('y11n-chart', Y11nChart);

declare global {
  interface HTMLElementTagNameMap {
    'y11n-chart': Y11nChart;
  }
}
