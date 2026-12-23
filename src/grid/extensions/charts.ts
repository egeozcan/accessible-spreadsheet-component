/** Charts and sparklines in the grid: the layer over the cells, moving and sizing, commands, dialogs and what is said. */
import { css, html, nothing, svg } from 'lit';
import type { TemplateResult } from 'lit';
import { ref } from 'lit/directives/ref.js';
import { repeat } from 'lit/directives/repeat.js';
import {
  type AddChartOptions,
  type AddSparklinesOptions,
  type BeforeChartChangeDetail,
  type CellCoord,
  type ChartAnchor,
  type ChartChanges,
  type NumberFormatOptions,
  type SelectionRange,
  type SheetChart,
  type SheetSparkline,
  coordToRef,
} from '../../types.js';
import type { ChartAction, ChartPointDetail } from '../../components/y11n-chart.js';
import type { FormProblem } from '../../components/modal.js';
import type { ChartDraft, ChartDraftCheck } from '../../components/y11n-chart-dialog.js';
import type { SparklineDraft } from '../../components/y11n-sparkline-dialog.js';
import { CHARTS, DEFAULT_CHART_SIZE, MAX_CHART_SIZE, MIN_CHART_SIZE } from '../../charts/chart.js';
import { addChart, changeChart, putSparklines, removeChart, removeSparklines } from '../../charts/commands.js';
import { chartTitle, describeSparkline } from '../../charts/describe.js';
import { valueText } from '../../charts/format.js';
import { type SourcedChart, sourceChart } from '../../charts/source.js';
import { SPARKLINES } from '../../charts/sparkline.js';
import { SPARK_BOX, sparkRange, sparkline } from '../../charts/spark-geometry.js';
import { inlineStyle } from '../../directives/inline-style.js';
import { MAX_FORMULA_LENGTH, parseFormula, sheetPrefix } from '../../engine/parser.js';
import { DEFAULT_WORKBOOK_LIMITS, workbookValidators } from '../../engine/workbook.js';
import type { MessageParams } from '../../i18n/messages.js';
import type { ChartsStrings } from '../../i18n/ns/charts.js';
import { findObject, inRange, rangesOverlap } from '../../objects/collection.js';
import type { SheetView } from '../../objects/command.js';
import type { ObjectKind } from '../../objects/kind.js';
import type { Operation } from '../../collab/operation-types.js';
import { filledBlock } from '../../objects/region.js';
import { parseA1Range, rangeToA1 } from '../../utils/conditional-format.js';
import { canonicalizeFormula, localizeFormula } from '../../utils/formula-locale.js';
import { jsonClone, jsonEqual } from '../../utils/json.js';
import { shiftFormulaReferences } from '../../utils/references.js';
import type { CellDecoration, GridExtension, MenuEntry, ObjectsHost } from '../objects-host.js';

type Text = Exclude<keyof ChartsStrings, 'types' | 'typesShort' | 'stackedTypes' | 'legends'>;
type Action = BeforeChartChangeDetail['action'];

/** A chart in px from the first cell. */
interface Box {
  left: number;
  top: number;
  width: number;
  height: number;
}

/** What a chart shows, kept until something it may be made of changes. */
interface Read {
  chart: SheetChart;
  revision: number;
  l10n: ObjectsHost['l10n'];
  result: SourcedChart | string;
}

/** A chart being moved or sized: with the pointer, or with the arrow keys. */
interface Drag {
  id: string;
  kind: 'move' | 'size';
  from: Box;
  now: Box;
  /** Where the pointer went down; null for the keyboard */
  pointer: { x: number; y: number } | null;
  /** The pointer went far enough to mean it */
  begun: boolean;
}

const ICONS: Record<'edit' | 'move' | 'size' | 'delete', string> = {
  edit: 'M3 13l.7-3L11 2.7l2.3 2.3L6 12.3zM9.5 4.2l2.3 2.3',
  move: 'M8 2v12M2 8h12M6 4l2-2 2 2M6 12l2 2 2-2M4 6L2 8l2 2M12 6l2 2-2 2',
  size: 'M3 3l10 10M3 7V3h4M13 9v4H9',
  delete: 'M3 4.5h10M6 4.5V3h4v1.5M4.5 4.5l.5 9h6l.5-9M7 7v4M9 7v4',
};
/** Pointer travel in px before a press on a title is a move. */
const THRESHOLD = 4;
/** Cells whose sparklines get one scale. */
const MAX_GROUP = 10_000;
const KEPT = 2000;

const overlaps = (a: Box, b: Box) => a.left < b.left + b.width && b.left < a.left + a.width && a.top < b.top + b.height && b.top < a.top + a.height;

export class ChartsExtension implements GridExtension {
  private readonly _reads = new Map<string, Read>();
  private _sparks = { revision: -1, lists: null as unknown, cells: new Map<string, { values: Array<number | null>; format: NumberFormatOptions | null }>(), ranges: new Map<string, ReturnType<typeof sparkRange>>() };
  private _loading: Promise<unknown> | null = null;
  private _loaded = false;
  private _drag: Drag | null = null;
  /** The chart the focus is in, or was in last: Alt+Shift+J goes to the one after it */
  private _last: string | null = null;
  private _inside: string | null = null;

  constructor(
    private readonly _host: ObjectsHost,
    /** The element the charts are drawn in */
    private readonly _root: () => ParentNode | null
  ) {}

  // ─── Reading ──────────────────────────────────────────

  private _t(key: Text, params?: MessageParams): string {
    const { l10n } = this._host;
    return l10n.t(l10n.strings.charts[key], params);
  }

  private get _sheet(): SheetView {
    return this._host.view.sheet(this._host.selection.sheet)!;
  }

  private get _locale() {
    return this._host.l10n.explicit ? this._host.l10n.locale : null;
  }

  private readonly _names = { series: (number: number) => this._t('defaultSeries', { number }) };

  private _read(chart: SheetChart, sheet = this._sheet): SourcedChart | string {
    const { revision } = this._host.viewport;
    const was = this._reads.get(chart.id);
    if (was && was.revision === revision && was.chart === chart && was.l10n === this._host.l10n) return was.result;
    let result = sourceChart(chart, this._host.chartCells(sheet), this._names);
    // The same data again: the drawing stays as it is
    if (was && typeof was.result === 'object' && typeof result === 'object' && result.data.categories.length <= KEPT && jsonEqual(was.result.data, result.data)) {
      result = { ...result, data: was.result.data };
    }
    this._reads.set(chart.id, { chart, revision, l10n: this._host.l10n, result });
    return result;
  }

  private _title(chart: SheetChart, sheet = this._sheet): string {
    if (chart.title) return chart.title;
    const read = this._read(chart, sheet);
    return chartTitle(typeof read === 'string' ? null : read.data, chart, this._host.l10n);
  }

  // ─── Where charts are ─────────────────────────────────

  private _box({ row, col, dx, dy, width, height }: ChartAnchor): Box {
    const { viewport } = this._host;
    return { left: viewport.left(col) + dx, top: viewport.top(row) + dy, width, height };
  }

  private _anchor({ left, top, width, height }: Box): ChartAnchor {
    const { viewport } = this._host;
    const [x, y] = [Math.max(0, left), Math.max(0, top)];
    const col = viewport.colAt(x);
    const row = viewport.rowAt(y);
    const clamp = (size: number) => Math.round(Math.max(MIN_CHART_SIZE, Math.min(MAX_CHART_SIZE, size)));
    return { row, col, dx: Math.round(x - viewport.left(col)), dy: Math.round(y - viewport.top(row)), width: clamp(width), height: clamp(height) };
  }

  private _boxNow(chart: SheetChart): Box {
    return this._drag?.id === chart.id ? this._drag.now : this._box(chart.anchor);
  }

  /** The charts of the sheet shown from top to bottom, as the keyboard reaches them. */
  private _inOrder(): SheetChart[] {
    return [...this._sheet.objects().charts].sort((a, b) => a.anchor.row - b.anchor.row || a.anchor.col - b.anchor.col || a.anchor.dy - b.anchor.dy || a.anchor.dx - b.anchor.dx);
  }

  /** The chart over a cell. */
  private _over({ row, col }: CellCoord): SheetChart | undefined {
    const { charts } = this._sheet.objects();
    if (charts.length === 0) return undefined;
    const { viewport } = this._host;
    const [left, top] = [viewport.left(col), viewport.top(row)];
    const cell = { left, top, width: viewport.left(col + 1) - left, height: viewport.rowHeight };
    return charts.find((chart) => overlaps(this._boxNow(chart), cell));
  }

  // ─── What the grid shows and says ─────────────────────

  cell(cell: CellCoord): CellDecoration | null {
    const group = this._sparklineAt(cell);
    if (!group) return null;
    const { values } = this._sparkData(group, cell);
    const range = group.axis === 'group' ? this._groupRange(group) : undefined;
    const drawing = sparkline(values, group.type, group.markers, range);
    const { width, height } = SPARK_BOX;
    const color = group.color ?? 'var(--ls-chart-1, #2f82dc)';
    const graphic = svg`<svg class="ls-sparkline" viewBox="0 0 ${width} ${height}" preserveAspectRatio="none" aria-hidden="true">
      ${
        group.type === 'line'
          ? svg`<path d=${drawing.d} fill="none" stroke=${color} stroke-width="1.75" stroke-linejoin="round" vector-effect="non-scaling-stroke"></path>
            ${drawing.points.map(({ x, y }) => svg`<path d="M${x} ${y}h0" stroke=${color} stroke-width="5" stroke-linecap="round" vector-effect="non-scaling-stroke"></path>`)}`
          : svg`<path d=${drawing.d} fill=${color} stroke=${color} stroke-width="1" vector-effect="non-scaling-stroke"></path>
            <path d=${drawing.negative} fill="none" stroke=${color} stroke-width="1.25" vector-effect="non-scaling-stroke"></path>`
      }
    </svg>`;
    return { classes: 'ls-has-sparkline', graphic, label: this._describe(group, cell) };
  }

  announce(cell: CellCoord): { after?: string } | null {
    const group = this._sparklineAt(cell);
    const chart = this._over(cell);
    const after = [group && this._describe(group, cell), chart && this._t('behind', { title: this._title(chart) })].filter(Boolean).join(', ');
    return after ? { after } : null;
  }

  names(ops: readonly Operation[]): string | null {
    const names = ops.flatMap((op) => {
      if (op.type !== 'setObject' && op.type !== 'removeObject') return [];
      if (op.list === 'sparklines') return this._t('sparklines');
      if (op.list !== 'charts') return [];
      const chart = op.type === 'setObject' ? (op.object as SheetChart) : null;
      return chart ? this._t('named', { title: this._title(chart, this._host.view.sheet(op.sheet) ?? undefined) }) : this._t('menuLabel');
    });
    return [...new Set(names)].join(', ') || null;
  }

  holdsFocus(): boolean {
    return this._inside !== null;
  }

  sheetShown(): string | null {
    const count = this._sheet.objects().charts.length;
    return count > 0 ? this._t('onSheet', { count }) : null;
  }

  viewChanged(): void {
    if (this._sheet.objects().charts.length > 0) this._host.requestUpdate();
  }

  insert(): MenuEntry[] {
    const { locked } = this._host;
    return [
      { id: 'chart', label: this._t('insert'), disabled: locked, run: () => void this.openDialog(null) },
      { id: 'sparklines', label: this._t('insertSparklines'), disabled: locked, run: () => void this.openSparklineDialog() },
      ...this._inOrder().map((chart, i) => ({
        id: `chart-${chart.id}`,
        label: this._t('goTo', { title: this._title(chart) }),
        separate: i === 0,
        run: () => this.focusChart(chart.id),
      })),
    ];
  }

  menu(cell: CellCoord): { label: string; entries: MenuEntry[] } | null {
    const group = this._sparklineAt(cell);
    if (!group) return null;
    const { locked } = this._host;
    return {
      label: this._t('menuLabel'),
      entries: [
        { id: 'sparkline-edit', label: this._t('sparklineEdit'), run: () => void this.openSparklineDialog() },
        { id: 'sparkline-remove', label: this._t('sparklineRemove'), disabled: locked, run: () => void this.removeSparklinesAsUser(cell) },
      ],
    };
  }

  key(e: KeyboardEvent): boolean {
    if (!e.altKey || !e.shiftKey || e.ctrlKey || e.metaKey || e.code !== 'KeyJ') return false;
    const charts = this._inOrder();
    if (charts.length === 0) this._host.announce(this._t('noCharts'));
    else this.focusChart(charts[(charts.findIndex((c) => c.id === this._last) + 1) % charts.length].id);
    return true;
  }

  // ─── The layer ────────────────────────────────────────

  private _load(): boolean {
    if (!this._loading) {
      this._loading = import('../../components/y11n-chart.js').then(
        () => {
          this._loaded = true;
          this._host.requestUpdate();
        },
        () => (this._loading = null)
      );
    }
    return this._loaded;
  }

  layer(): TemplateResult | null {
    const charts = this._inOrder();
    if (this._inside !== null && !charts.some((c) => c.id === this._inside)) {
      // Someone else deleted the chart the focus was in, or another sheet is shown
      this._inside = null;
      this._drag = null;
      this._host.focusCells();
    }
    if (charts.length === 0) return null;
    this._load();
    const { viewport } = this._host;
    const { headers, frozen } = viewport;
    const active = viewport.focused && this._inside === null ? this._over(this._host.selection.active) : undefined;
    // A chart that starts in the frozen rows or columns stays with them; the others are cut off below them
    return html`${[true, false].flatMap((rowFrozen) =>
      [true, false].map((colFrozen) => {
        const own = charts.filter((c) => c.anchor.row < frozen.rows === rowFrozen && c.anchor.col < frozen.cols === colFrozen);
        if (own.length === 0) return nothing;
        const x = colFrozen ? 0 : frozen.width;
        const y = rowFrozen ? 0 : frozen.height;
        const view = {
          left: x + (colFrozen ? 0 : viewport.scrollLeft),
          top: y + (rowFrozen ? 0 : viewport.scrollTop),
          width: viewport.width > 0 ? viewport.width - headers.width - x : 1e6,
          height: viewport.height > 0 ? viewport.height - headers.height - y : 1e6,
        };
        return html`<div
          class="ls-charts ${rowFrozen || colFrozen ? 'ls-charts-frozen' : ''}"
          style=${inlineStyle({
            left: `${headers.width + x}px`,
            top: `${headers.height + y}px`,
            width: viewport.width > 0 ? `${Math.max(0, view.width)}px` : '100%',
            height: viewport.height > 0 ? `${Math.max(0, view.height)}px` : '100%',
          })}
          @scroll=${(e: Event) => Object.assign(e.currentTarget as HTMLElement, { scrollTop: 0, scrollLeft: 0 })}
        >
          ${repeat(own, (c) => c.id, (c) => this._renderChart(c, view, c === active))}
        </div>`;
      })
    )}`;
  }

  private _renderChart(chart: SheetChart, view: Box, behind: boolean): TemplateResult {
    const box = this._boxNow(chart);
    const read = this._read(chart);
    const data = typeof read === 'string' ? null : read.data;
    const { l10n, locked, viewport } = this._host;
    const dragged = this._drag?.id === chart.id && this._drag.begun;
    const actions: ChartAction[] = locked ? [] : (['edit', 'move', 'size', 'delete'] as const).map((id) => ({ id, label: this._t(id), icon: ICONS[id] }));
    const near = { left: view.left - 200, top: view.top - 200, width: view.width + 400, height: view.height + 400 };
    // On a narrow screen or zoomed in, no wider than what can be seen at once
    const width = viewport.width > 0 ? Math.min(box.width, Math.max(MIN_CHART_SIZE, viewport.width - viewport.headers.width - 8)) : box.width;
    return html`<div
      class="ls-chart ${dragged ? 'ls-chart-dragged' : ''} ${behind ? 'ls-chart-behind' : ''} ${locked ? 'ls-chart-locked' : ''}"
      data-chart=${chart.id}
      style=${inlineStyle({ left: `${box.left - view.left}px`, top: `${box.top - view.top}px`, width: `${width}px`, height: `${box.height}px` })}
      @keydown=${{ capture: true, handleEvent: (e: KeyboardEvent) => this._handleKeydown(e, chart) }}
      @focusin=${(e: FocusEvent) => this._handleFocusIn(e, chart)}
      @focusout=${(e: FocusEvent) => this._handleFocusOut(e)}
      @wheel=${(e: WheelEvent) => this._handleWheel(e)}
      @pointerdown=${(e: PointerEvent) => this._handlePointerDown(e, chart)}
      @pointermove=${(e: PointerEvent) => this._handlePointerMove(e)}
      @pointerup=${(e: PointerEvent) => this._handlePointerUp(e)}
      @pointercancel=${() => this._cancelDrag(false)}
    >
      ${behind ? html`<div class="ls-chart-name" aria-hidden="true" style=${inlineStyle({ top: `${Math.max(0, view.top - box.top)}px` })}>${this._title(chart)}</div>` : nothing}
      ${this._loaded
        ? html`<y11n-chart
            .l10n=${l10n}
            .data=${data}
            .options=${chart}
            .left=${typeof read === 'string' ? null : read.left}
            .problem=${typeof read === 'string' ? this._t('sourceError', { error: read }) : ''}
            .actions=${actions}
            .headingLevel=${2}
            .idle=${!overlaps(box, near)}
            point-select
            @chart-point-select=${(e: CustomEvent<ChartPointDetail>) => this._goToCell(chart, e.detail)}
            @chart-action=${(e: CustomEvent<{ id: string }>) => this._act(chart, e.detail.id)}
            @chart-leave=${() => this._host.focusCells()}
          ></y11n-chart>`
        : nothing}
      ${dragged && !this._drag!.pointer
        ? html`<div class="ls-chart-mode" role="application" tabindex="-1" aria-label=${this._modeText(chart)} ${ref(this._focusMode)}>${this._modeText(chart)}</div>`
        : nothing}
      ${locked ? nothing : html`<div class="ls-chart-corner" aria-hidden="true" title=${this._t('size')}></div>`}
    </div>`;
  }

  private _elementOf(id: string): HTMLElement | null {
    return this._root()?.querySelector<HTMLElement>(`[data-chart="${id}"]`) ?? null;
  }

  /** Put the focus on a chart's points, loading the element first when it isn't there yet. */
  focusChart(id: string): boolean {
    if (!findObject(this._sheet.objects().charts, id)) return false;
    this._load();
    this._last = id;
    void this._loading?.then(async () => {
      // Drawn by now, whether or not it was in view
      for (let i = 0; i < 5; i++) {
        // After a menu or dialog that is closing gave its focus back
        await new Promise((resolve) => setTimeout(resolve));
        const chart = this._elementOf(id)?.querySelector('y11n-chart');
        if (chart) {
          this._reveal(this._elementOf(id)!);
          chart.idle = false;
          await chart.updateComplete;
          chart.focus();
          return;
        }
        this._host.requestUpdate();
      }
    });
    return true;
  }

  private _goToCell(chart: SheetChart, at: ChartPointDetail): void {
    const read = this._read(chart);
    const cell = typeof read === 'string' ? null : read.cellOf(at.series, at.point);
    const sheet = cell && this._host.view.sheets().find((s) => s.name === cell.sheet);
    if (sheet) this._host.select(sheet.id, { start: { row: cell.row, col: cell.col }, end: { row: cell.row, col: cell.col } });
    this._host.focusCells();
  }

  private _act(chart: SheetChart, action: string): void {
    if (action === 'edit') void this.openDialog(chart.id);
    else if (action === 'delete') this.removeAsUser(chart.id);
    else if (action === 'move' || action === 'size') this._startKeys(chart, action);
  }

  // ─── Focus and scrolling ──────────────────────────────

  private _handleFocusIn(e: FocusEvent, chart: SheetChart): void {
    this._last = chart.id;
    if (this._inside !== chart.id) {
      this._inside = chart.id;
      this._host.requestUpdate();
    }
    const target = e.composedPath()[0] as HTMLElement;
    const box = e.currentTarget as HTMLElement;
    requestAnimationFrame(() => this._reveal(box, target));
  }

  private _handleFocusOut(e: FocusEvent): void {
    if ((e.currentTarget as Element).contains(e.relatedTarget as Node | null)) return;
    this._inside = null;
    // Leaving with the arrow keys still in use keeps where it is
    if (this._drag && !this._drag.pointer) this._keep(false);
    this._host.requestUpdate();
  }

  /** Scroll until a chart, or what has the focus in it when it is larger than the view, is clear of headers and frozen panes. */
  private _reveal(chart: HTMLElement, target?: HTMLElement): void {
    const pane = chart.parentElement?.getBoundingClientRect();
    if (!pane || pane.width === 0) return;
    const distance = (box: DOMRect, from: 'left' | 'top', to: 'right' | 'bottom') => {
      if (box[from] < pane[from]) return box[from] - pane[from] - 4;
      if (box[to] > pane[to]) return Math.min(box[to] - pane[to] + 4, box[from] - pane[from]);
      return 0;
    };
    const { viewport } = this._host;
    // By whole rows, since it stops at rows
    const scroll = (x: number, y: number) => viewport.scrollBy(x, Math.sign(y) * Math.ceil(Math.abs(y) / viewport.rowHeight) * viewport.rowHeight);
    const whole = chart.getBoundingClientRect();
    const x = distance(whole, 'left', 'right');
    const y = distance(whole, 'top', 'bottom');
    if (x || y) scroll(x, y);
    if (!target?.isConnected || target === chart) return;
    const own = target.getBoundingClientRect();
    // A point's ring, or a control: the plot itself is as large as the chart
    if (own.width === 0 || own.width > pane.width || own.height > pane.height) return;
    const moved = chart.getBoundingClientRect();
    const [dx, dy] = [moved.left - whole.left, moved.top - whole.top];
    const place = DOMRect.fromRect({ x: own.x + dx - (moved.left === whole.left && x ? x : 0), y: own.y + dy - (moved.top === whole.top && y ? y : 0), width: own.width, height: own.height });
    const [tx, ty] = [distance(place, 'left', 'right'), distance(place, 'top', 'bottom')];
    if (tx || ty) scroll(tx, ty);
  }

  /** Over a chart the wheel scrolls the grid, unless the chart's table can scroll that way. */
  private _handleWheel(e: WheelEvent): void {
    if (e.ctrlKey) return;
    const table = e.composedPath().find((el): el is HTMLElement => el instanceof HTMLElement && el.classList.contains('table'));
    if (table) {
      const room = (at: number, view: number, all: number, by: number) => (by < 0 ? at > 0 : by > 0 && at + view < all - 1);
      if (room(table.scrollTop, table.clientHeight, table.scrollHeight, e.deltaY) || room(table.scrollLeft, table.clientWidth, table.scrollWidth, e.deltaX)) return;
    }
    const line = e.deltaMode === 1 ? this._host.viewport.rowHeight : 1;
    const [x, y] = e.shiftKey && !e.deltaX ? [e.deltaY, 0] : [e.deltaX, e.deltaY];
    if (this._host.viewport.scrollBy(x * line, y * line)) e.preventDefault();
  }

  // ─── Moving and sizing ────────────────────────────────

  private _pan: { id: number; x: number; y: number } | null = null;

  private _handlePointerDown(e: PointerEvent, chart: SheetChart): void {
    const path = e.composedPath() as Element[];
    const on = (name: string) => path.some((el) => el.classList?.contains(name));
    if (e.pointerType === 'touch' && !on('ls-chart-corner')) {
      // A drag that starts on a chart scrolls the grid, as beside it
      if (!on('table')) this._pan = { id: e.pointerId, x: e.clientX, y: e.clientY };
      return;
    }
    const kind = on('ls-chart-corner') ? 'size' : on('head') && !path.some((el) => el.tagName === 'BUTTON') ? 'move' : null;
    if (!kind || e.button !== 0 || this._host.locked) return;
    const from = this._box(chart.anchor);
    this._drag = { id: chart.id, kind, from, now: from, pointer: { x: e.clientX, y: e.clientY }, begun: false };
    (e.currentTarget as HTMLElement).setPointerCapture?.(e.pointerId);
    e.preventDefault();
  }

  private _handlePointerMove(e: PointerEvent): void {
    if (this._pan && this._pan.id === e.pointerId) {
      this._host.viewport.scrollBy(this._pan.x - e.clientX, this._pan.y - e.clientY);
      this._pan = { id: e.pointerId, x: e.clientX, y: e.clientY };
      return;
    }
    const drag = this._drag;
    if (!drag?.pointer) return;
    const [x, y] = [e.clientX - drag.pointer.x, e.clientY - drag.pointer.y];
    if (!drag.begun && Math.hypot(x, y) < THRESHOLD) return;
    drag.begun = true;
    drag.now = this._bounded(drag.kind === 'move' ? { ...drag.from, left: drag.from.left + x, top: drag.from.top + y } : { ...drag.from, width: drag.from.width + x, height: drag.from.height + y });
    this._host.requestUpdate();
  }

  private _handlePointerUp(e: PointerEvent): void {
    if (this._pan?.id === e.pointerId) this._pan = null;
    if (!this._drag?.pointer) return;
    if (this._drag.begun) this._keep();
    else this._drag = null;
  }

  private _bounded(box: Box): Box {
    const { viewport } = this._host;
    const sheet = this._sheet;
    const clamp = (v: number, low: number, high: number) => Math.max(low, Math.min(high, v));
    return {
      left: clamp(box.left, 0, viewport.left(sheet.cols) - 20),
      top: clamp(box.top, 0, viewport.top(sheet.rows) - 10),
      width: clamp(box.width, MIN_CHART_SIZE, MAX_CHART_SIZE),
      height: clamp(box.height, MIN_CHART_SIZE, MAX_CHART_SIZE),
    };
  }

  private _modeText(chart: SheetChart): string {
    return this._t(this._drag?.kind === 'size' ? 'sizing' : 'moving', { title: this._title(chart) });
  }

  /** What takes the arrow keys while a chart is moved or sized: a screen reader passes them on to an `application` only */
  private readonly _focusMode = (el?: Element): void => {
    if (el) queueMicrotask(() => (el as HTMLElement).focus({ preventScroll: true }));
  };

  /** Moving or sizing with the keys ends: the focus goes back to the button it began with. */
  private _leaveMode(drag: Drag): void {
    if (!drag.pointer) this._elementOf(drag.id)?.querySelector('y11n-chart')?.focusAction(drag.kind);
  }

  private _startKeys(chart: SheetChart, kind: Drag['kind']): void {
    if (this._host.refuse()) return;
    const from = this._box(chart.anchor);
    this._drag = { id: chart.id, kind, from, now: from, pointer: null, begun: true };
    this._host.requestUpdate();
  }

  private _handleKeydown(e: KeyboardEvent, chart: SheetChart): void {
    const drag = this._drag;
    if (drag?.id !== chart.id) {
      const step = (e.ctrlKey || e.metaKey) && !e.altKey ? (e.key.toLowerCase() === 'y' || (e.shiftKey && e.key.toLowerCase() === 'z') ? 'redo' : e.key.toLowerCase() === 'z' ? 'undo' : null) : null;
      if (step) this._host.history(step);
      // In the plot and the table Escape is the chart's
      else if (e.key === 'Escape' && (e.composedPath()[0] as Element).tagName === 'BUTTON') this._host.focusCells();
      else if (!this.key(e)) return;
    } else if (e.key === 'Escape') this._cancelDrag(true);
    else if (e.key === 'Enter' || (e.key === ' ' && !drag.pointer)) this._keep();
    else if (drag.pointer || !e.key.startsWith('Arrow') || e.ctrlKey || e.metaKey || e.altKey) return;
    else this._step(drag, e.key);
    e.preventDefault();
    e.stopPropagation();
  }

  /** Move by a cell, or grow and shrink by the size of one. */
  private _step(drag: Drag, key: string): void {
    const { viewport } = this._host;
    const [x, y] = [key === 'ArrowRight' ? 1 : key === 'ArrowLeft' ? -1 : 0, key === 'ArrowDown' ? 1 : key === 'ArrowUp' ? -1 : 0];
    const { left, top, width, height } = drag.now;
    if (drag.kind === 'size') {
      const step = viewport.rowHeight;
      drag.now = this._bounded({ ...drag.now, width: width + x * step, height: height + y * step });
      this._host.announce(this._t('sizedTo', { width: Math.round(drag.now.width), height: Math.round(drag.now.height) }));
    } else {
      const [col, row] = [viewport.colAt(left), viewport.rowAt(top)];
      const atCol = x === 0 ? left : x > 0 ? viewport.left(col + 1) : left > viewport.left(col) ? viewport.left(col) : viewport.left(Math.max(0, viewport.colAt(left - 1)));
      const atRow = y === 0 ? top : y > 0 ? viewport.top(viewport.rowAt(viewport.top(row) + viewport.rowHeight)) : top > viewport.top(row) ? viewport.top(row) : Math.max(0, top - viewport.rowHeight);
      drag.now = this._bounded({ ...drag.now, left: atCol, top: atRow });
      const at = this._anchor(drag.now);
      this._host.announce(this._t('movedTo', { ref: coordToRef(at) }));
    }
    this._host.requestUpdate();
    requestAnimationFrame(() => {
      const el = this._elementOf(drag.id);
      if (el) this._reveal(el);
    });
  }

  private _keep(focus = true): void {
    const drag = this._drag;
    this._drag = null;
    if (drag && focus) this._leaveMode(drag);
    const chart = drag && findObject(this._sheet.objects().charts, drag.id);
    if (!drag || !chart) return;
    const next = this._anchor(drag.now);
    const anchor = drag.kind === 'move' ? { ...chart.anchor, row: next.row, col: next.col, dx: next.dx, dy: next.dy } : { ...chart.anchor, width: next.width, height: next.height };
    this._host.requestUpdate();
    if (jsonEqual(anchor, chart.anchor)) return void this._host.announce(this._t('notChanged'));
    if (this._host.refuse() || !this._allowed('move', 'charts', chart.id)) return;
    const said = drag.kind === 'move' ? this._t('movedKept', { ref: coordToRef(anchor) }) : this._t('sizedKept', { width: anchor.width, height: anchor.height });
    this._host.run(
      changeChart(this._sheet.id, chart.id, (c) => ({
        ...c,
        // Where rows or columns came in meanwhile, only what was changed is replaced
        anchor: drag.kind === 'move' ? { ...c.anchor, row: anchor.row, col: anchor.col, dx: anchor.dx, dy: anchor.dy } : { ...c.anchor, width: anchor.width, height: anchor.height },
      })),
      { announce: said }
    );
  }

  private _cancelDrag(say: boolean): void {
    if (this._pan) this._pan = null;
    if (!this._drag) return;
    const drag = this._drag;
    this._drag = null;
    if (say) {
      this._leaveMode(drag);
      this._host.announce(this._t('cancelled'));
    }
    this._host.requestUpdate();
  }

  // ─── Charts: commands and API ─────────────────────────

  private _allowed(action: Action, list: BeforeChartChangeDetail['list'], id: string, sheet = this._sheet): boolean {
    return this._host.allowed('before-chart-change', { action, list, sheet: sheet.name, id } satisfies BeforeChartChangeDetail);
  }

  /** A stored object from what an API call gave, checked as a loaded one is. */
  private _checked<T extends { id: string }>(kind: ObjectKind<T>, input: unknown, sheet: SheetView, method: string): T {
    const problems: string[] = [];
    const problem = (path: string, message: string) => void problems.push(`${path} ${message}`);
    const check = workbookValidators(DEFAULT_WORKBOOK_LIMITS, problem);
    const object = kind.normalize(input, { path: method, rows: sheet.rows, cols: sheet.cols, formulaLength: MAX_FORMULA_LENGTH, problem, check });
    if (!object || problems.length > 0) throw new RangeError(problems[0] ?? `${method}: not valid`);
    return object;
  }

  /** A source as typed, as it is stored: a formula in canonical syntax. Null when it can't be read. */
  private _sourceFrom(text: string): string | null {
    const typed = text.trim();
    if (!typed) return null;
    const locale = this._locale;
    const formula = typed.startsWith('=') ? typed : `=${typed}`;
    try {
      const canonical = locale ? canonicalizeFormula(formula, locale).text : formula;
      const node = parseFormula(canonical.slice(1));
      return node.t === 'err' || node.t === 'num' || node.t === 'str' || node.t === 'bool' ? null : canonical;
    } catch {
      return null;
    }
  }

  private _sourceText(source: string): string {
    return (this._locale ? localizeFormula(source, this._locale) : source).replace(/^=/, '');
  }

  /** The data around the selection: a table, a pivot table or a block of cells, and where it is. */
  private _around(sheet: SheetView): { source: string; range: SelectionRange } {
    const { selection, computed } = this._host;
    const shown = sheet.id === selection.sheet;
    const { active, range } = shown ? selection : { active: { row: 0, col: 0 }, range: { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } } };
    const single = range.start.row === range.end.row && range.start.col === range.end.col;
    if (single) {
      const table = sheet.objects().tables.find((t) => inRange(t.range, active.row, active.col));
      if (table) return { source: `=${table.name}`, range: table.range };
      const pivot = computed.arrayLayout(`${active.row}:${active.col}`, sheet.name);
      if (pivot) {
        const [row, col] = pivot.anchor.split(':').map(Number);
        const { layout } = pivot;
        const end = { row: row + layout.headerRows + layout.rows.length - 1, col: col + layout.labelCols + layout.cols.length - 1 };
        return { source: `=${sheetPrefix(sheet.name)}${this._absolute({ row, col })}#`, range: { start: { row, col }, end } };
      }
    }
    const cells = single ? filledBlock(sheet, active) : range;
    const from = this._absolute(cells.start);
    const to = this._absolute(cells.end);
    return { source: `=${sheetPrefix(sheet.name)}${from === to ? from : `${from}:${to}`}`, range: cells };
  }

  private _absolute(cell: CellCoord): string {
    return coordToRef(cell).replace(/^([A-Z]+)(\d+)$/, '$$$1$$$2');
  }

  /** A place for a new chart: right of its data where the sheet has room, else below it. */
  private _placeFor(sheet: SheetView, data: SelectionRange | null): ChartAnchor {
    const { viewport } = this._host;
    const right = data ? data.end.col + 2 : 1;
    const roomy = right < sheet.cols - 1 && (sheet.id !== this._sheet.id || viewport.left(sheet.cols) - viewport.left(right) >= DEFAULT_CHART_SIZE.width * 0.75);
    const start = roomy ? { row: data?.start.row ?? 1, col: right } : { row: Math.min(sheet.rows - 1, (data?.end.row ?? 0) + 2), col: data?.start.col ?? 0 };
    let anchor: ChartAnchor = { ...start, dx: 0, dy: 0, ...DEFAULT_CHART_SIZE };
    if (sheet.id !== this._sheet.id) return anchor;
    // Not on top of another chart
    for (let i = 0; i < 20; i++) {
      const under = sheet.objects().charts.find((c) => overlaps(this._box(c.anchor), this._box(anchor)));
      if (!under) break;
      const box = this._box(under.anchor);
      const row = viewport.rowAt(box.top + box.height + viewport.rowHeight);
      if (row <= anchor.row) break;
      anchor = { ...anchor, row };
    }
    return anchor;
  }

  private _dataRange(sheet: SheetView, source: string): SelectionRange | null {
    const ref = this._host.chartCells(sheet).referenceOf(source);
    return ref && ref.sheet === sheet.name ? { start: ref.start, end: ref.end } : null;
  }

  add(sheet: SheetView, options: AddChartOptions): string {
    const { source: given, cell, width, height, sheet: _sheet, ...rest } = options;
    const source = given === undefined ? this._around(sheet).source : `=${given.replace(/^=/, '')}`;
    const place = { ...(cell ? { ...DEFAULT_CHART_SIZE, dx: 0, dy: 0, ...cell } : this._placeFor(sheet, this._dataRange(sheet, source))) };
    const anchor = { ...place, width: width ?? place.width, height: height ?? place.height };
    const chart = this._checked(CHARTS, { type: 'column', ...rest, id: this._host.newId(), source, anchor }, sheet, 'addChart');
    if (!this._host.run(addChart(this._host.view, sheet.id, chart), { source: 'programmatic' })) {
      throw new RangeError(`addChart: the sheet "${sheet.name}" has as many charts as it can have`);
    }
    return chart.id;
  }

  list(sheet: SheetView): SheetChart[] {
    return jsonClone([...sheet.objects().charts]);
  }

  private _find(id: string): { sheet: SheetView; chart: SheetChart } | null {
    for (const sheet of this._host.view.sheets()) {
      const chart = findObject(sheet.objects().charts, id);
      if (chart) return { sheet, chart };
    }
    return null;
  }

  update(id: string, changes: ChartChanges): boolean {
    const found = this._find(id);
    if (!found) return false;
    const { sheet, chart } = found;
    const { source, cell, width, height, ...rest } = changes;
    const anchor = { ...chart.anchor, ...(cell ? { ...cell, dx: 0, dy: 0 } : {}), ...(width !== undefined ? { width } : {}), ...(height !== undefined ? { height } : {}) };
    const next = this._checked(CHARTS, { ...chart, ...rest, ...(source !== undefined ? { source: `=${source.replace(/^=/, '')}` } : {}), anchor }, sheet, 'updateChart');
    if (!jsonEqual(next, chart)) this._host.run(changeChart(sheet.id, id, () => next), { source: 'programmatic' });
    return true;
  }

  remove(id: string): boolean {
    const found = this._find(id);
    return !!found && this._host.run(removeChart(found.sheet.id, id), { source: 'programmatic' });
  }

  removeAsUser(id: string): boolean {
    const chart = findObject(this._sheet.objects().charts, id);
    if (!chart || this._host.refuse() || !this._allowed('remove', 'charts', id)) return false;
    const title = this._title(chart);
    this._inside = null;
    const done = this._host.run(removeChart(this._sheet.id, id), { announce: this._t('deleted', { title }) });
    if (done) this._host.focusCells();
    return done;
  }

  // ─── The chart dialog ─────────────────────────────────

  private _draftOf(chart: SheetChart): ChartDraft {
    const { id: _id, anchor, source, ...rest } = jsonClone(chart);
    return { ...rest, source: this._sourceText(source), cell: coordToRef(anchor), width: anchor.width, height: anchor.height };
  }

  private _check(draft: ChartDraft): ChartDraftCheck {
    const source = this._sourceFrom(draft.source);
    if (!source) return { problem: this._t('sourceProblem'), field: 'source', data: null };
    const read = sourceChart({ ...draft, source }, this._host.chartCells(this._sheet), this._names);
    if (typeof read === 'string') return { problem: this._t('sourceError', { error: read }), field: 'source', data: null };
    const cell = parseA1Range(draft.cell.trim());
    const sheet = this._sheet;
    const sized = (v: number) => Number.isFinite(v) && v >= MIN_CHART_SIZE && v <= MAX_CHART_SIZE;
    if (!cell || cell.start.row >= sheet.rows || cell.start.col >= sheet.cols || !sized(draft.width) || !sized(draft.height)) {
      return { problem: this._t('placeProblem', { min: MIN_CHART_SIZE, max: MAX_CHART_SIZE }), field: 'place', data: read.data, left: read.left };
    }
    return { data: read.data, left: read.left };
  }

  /** The dialog for a chart, or to create one from the data around the selection. */
  openDialog(id: string | null): Promise<boolean> {
    const existing = id === null ? null : findObject(this._sheet.objects().charts, id);
    if (id !== null && !existing) return Promise.resolve(false);
    if (!existing && this._host.refuse()) return Promise.resolve(false);
    if (!existing && this._sheet.objects().charts.length >= CHARTS.limit) {
      this._host.announce(this._t('tooMany'));
      return Promise.resolve(false);
    }
    let start: ChartDraft;
    if (existing) start = this._draftOf(existing);
    else {
      const { source, range } = this._around(this._sheet);
      const place = this._placeFor(this._sheet, range);
      start = { type: 'column', seriesIn: 'auto', headers: 'auto', legend: 'auto', dataLabels: false, source: this._sourceText(source), cell: coordToRef(place), width: place.width, height: place.height };
    }
    let problem: FormProblem | null = null;
    return this._host.openDialog({
      selector: 'y11n-chart-dialog',
      load: () => import('../../components/y11n-chart-dialog.js'),
      render: () => html`<y11n-chart-dialog
        .l10n=${this._host.l10n}
        .start=${start}
        .check=${(draft: ChartDraft) => this._check(draft)}
        .existing=${existing !== null}
        .readOnly=${this._host.locked}
        .problem=${problem}
        @chart-save=${(e: CustomEvent<ChartDraft>) => {
          const text = this._save(existing?.id ?? null, e.detail);
          problem = text === null ? null : { text };
          if (problem) this._host.requestUpdate();
        }}
        @chart-remove=${() => {
          this._host.closeDialog(false);
          if (existing) this.removeAsUser(existing.id);
        }}
        @dialog-close=${() => {
          this._host.closeDialog(!existing);
          if (existing) this.focusChart(existing.id);
        }}
      ></y11n-chart-dialog>`,
    });
  }

  /** Save what the dialog holds; what is wrong with it, or null. */
  private _save(id: string | null, draft: ChartDraft): string | null {
    const sheet = this._sheet;
    const { problem } = this._check(draft);
    if (problem) return problem;
    const { cell, width, height, source, ...rest } = draft;
    const { row, col } = parseA1Range(cell.trim())!.start;
    const was = id === null ? null : findObject(sheet.objects().charts, id);
    if (id !== null && !was) return this._t('notChanged');
    const kept = was && was.anchor.row === row && was.anchor.col === col ? { dx: was.anchor.dx, dy: was.anchor.dy } : { dx: 0, dy: 0 };
    let chart: SheetChart;
    try {
      chart = this._checked(CHARTS, { ...rest, id: id ?? this._host.newId(), source: this._sourceFrom(source), anchor: { row, col, ...kept, width, height } }, sheet, 'chart');
    } catch {
      return this._t('notChanged');
    }
    if (was && jsonEqual(was, chart)) {
      this._host.closeDialog(false);
      this.focusChart(chart.id);
      return null;
    }
    if (this._host.refuse() || !this._allowed(was ? 'change' : 'create', 'charts', chart.id)) return this._t('notChanged');
    const title = this._title(chart);
    const command = was ? changeChart(sheet.id, chart.id, () => chart) : addChart(this._host.view, sheet.id, chart);
    const announce = was ? this._t('changed', { title }) : this._t('created', { title, ref: coordToRef(chart.anchor) });
    if (!this._host.run(command, { announce })) return this._t('notChanged');
    this._host.closeDialog(false);
    this.focusChart(chart.id);
    return null;
  }

  // ─── Sparklines ───────────────────────────────────────

  private _sparklineAt({ row, col }: CellCoord): SheetSparkline | undefined {
    const { sparklines } = this._sheet.objects();
    return sparklines.length === 0 ? undefined : sparklines.find((s) => inRange(s.range, row, col));
  }

  private _sparkCache() {
    const { revision } = this._host.viewport;
    const lists = this._sheet.objects().sparklines;
    if (this._sparks.revision !== revision || this._sparks.lists !== lists) this._sparks = { revision, lists, cells: new Map(), ranges: new Map() };
    return this._sparks;
  }

  private _sparkData(group: SheetSparkline, { row, col }: CellCoord): { values: Array<number | null>; format: NumberFormatOptions | null } {
    const cache = this._sparkCache().cells;
    const key = `${row}:${col}`;
    let found = cache.get(key);
    if (!found) {
      const cells = this._host.chartCells(this._sheet);
      const formula = shiftFormulaReferences(group.source, row - group.range.start.row, col - group.range.start.col);
      const array = cells.evaluate(formula);
      const values = typeof array === 'string' ? [] : array.values.slice(0, KEPT).map((v) => (typeof v === 'number' ? v : null));
      const ref = values.length > 0 ? cells.referenceOf(formula) : null;
      const first = values.findIndex((v) => v !== null);
      const format = ref && first >= 0 && typeof array === 'object' ? cells.format(ref.sheet, ref.start.row + Math.floor(first / array.cols), ref.start.col + (first % array.cols)) : null;
      cache.set(key, (found = { values, format }));
    }
    return found;
  }

  private _groupRange(group: SheetSparkline): ReturnType<typeof sparkRange> {
    const { ranges } = this._sparkCache();
    if (!ranges.has(group.id)) {
      const { start, end } = group.range;
      const rows: Array<Array<number | null>> = [];
      for (let row = start.row; row <= end.row; row++) {
        for (let col = start.col; col <= end.col && rows.length < MAX_GROUP; col++) rows.push(this._sparkData(group, { row, col }).values);
      }
      ranges.set(group.id, sparkRange(rows));
    }
    return ranges.get(group.id)!;
  }

  private _describe(group: SheetSparkline, cell: CellCoord): string {
    const { values, format } = this._sparkData(group, cell);
    return describeSparkline(values, group.type, (v) => valueText(v, format, this._locale), this._host.l10n);
  }

  addSparklines(sheet: SheetView, options: AddSparklinesOptions): string {
    const { sheet: _sheet, source, ...rest } = options;
    const group = this._checked(SPARKLINES, { ...rest, id: this._host.newId(), source: `=${source.replace(/^=/, '')}` }, sheet, 'addSparklines');
    if (!this._host.run(putSparklines(this._host.view, sheet.id, group, () => this._host.newId()), { source: 'programmatic' })) {
      throw new RangeError(`addSparklines: the sheet "${sheet.name}" has as many sparklines as it can have`);
    }
    return group.id;
  }

  listSparklines(sheet: SheetView): SheetSparkline[] {
    return jsonClone([...sheet.objects().sparklines]);
  }

  removeSparklines(sheet: SheetView, range: SelectionRange): boolean {
    return this._host.run(removeSparklines(sheet.id, range, () => this._host.newId()), { source: 'programmatic' });
  }

  removeSparklinesAsUser(cell: CellCoord): boolean {
    const group = this._sparklineAt(cell);
    if (!group || this._host.refuse() || !this._allowed('remove', 'sparklines', group.id)) return false;
    // All of the group, or those selected of it
    const { range } = this._host.selection;
    const several = range.start.row !== range.end.row || range.start.col !== range.end.col;
    const target = several && inRange(range, cell.row, cell.col) && rangesOverlap(range, group.range) ? range : group.range;
    return this._host.run(removeSparklines(this._sheet.id, target, () => this._host.newId()), { announce: this._t('sparklinesRemoved', { ref: rangeToA1(target) }) });
  }

  /** Where new sparklines go: beside the numbers that are selected, one for each row. */
  private _sparklineStart(): SparklineDraft {
    const { range, active } = this._host.selection;
    const sheet = this._sheet;
    const base = { type: 'line' as const, markers: false, color: undefined, axis: 'own' as const };
    const single = range.start.row === range.end.row && range.start.col === range.end.col;
    const data = single ? null : range;
    if (!data) return { ...base, range: coordToRef(active), source: '' };
    const numeric = (col: number) => {
      const value = this._host.view.shown(sheet.id, { row: data.end.row, col });
      return value?.type === 'number';
    };
    let { row } = data.start;
    // Not the names above and beside the numbers
    let from = data.start.col;
    while (from < data.end.col && !numeric(from)) from++;
    if (row < data.end.row && this._host.view.shown(sheet.id, { row, col: data.end.col })?.type === 'text') row++;
    const col = Math.min(data.end.col + 1, sheet.cols - 1);
    return {
      ...base,
      range: rangeToA1({ start: { row, col }, end: { row: data.end.row, col } }),
      source: rangeToA1({ start: { row, col: from }, end: { row, col: data.end.col } }),
    };
  }

  /** The dialog for the sparklines the active cell is in, or to add some. */
  openSparklineDialog(): Promise<boolean> {
    const existing = this._sparklineAt(this._host.selection.active) ?? null;
    if (!existing && this._host.refuse()) return Promise.resolve(false);
    const start: SparklineDraft = existing
      ? { type: existing.type, markers: existing.markers, color: existing.color, axis: existing.axis, range: rangeToA1(existing.range), source: this._sourceText(existing.source) }
      : this._sparklineStart();
    let problem: FormProblem | null = null;
    return this._host.openDialog({
      selector: 'y11n-sparkline-dialog',
      load: () => import('../../components/y11n-sparkline-dialog.js'),
      render: () => html`<y11n-sparkline-dialog
        .l10n=${this._host.l10n}
        .start=${start}
        .existing=${existing !== null}
        .readOnly=${this._host.locked}
        .problem=${problem}
        @sparkline-save=${(e: CustomEvent<SparklineDraft>) => {
          problem = this._saveSparklines(existing, e.detail);
          if (problem) this._host.requestUpdate();
          else this._host.closeDialog();
        }}
        @sparkline-remove=${() => {
          this._host.closeDialog();
          if (existing) this.removeSparklinesAsUser(existing.range.start);
        }}
        @dialog-close=${() => this._host.closeDialog()}
      ></y11n-sparkline-dialog>`,
    });
  }

  private _saveSparklines(existing: SheetSparkline | null, draft: SparklineDraft): FormProblem | null {
    const sheet = this._sheet;
    const failed = { text: this._t('sparklinesNotChanged') };
    const range = parseA1Range(draft.range.trim());
    if (!range || range.end.row >= sheet.rows || range.end.col >= sheet.cols) return { field: 'sparkline-range', text: this._t('sparklineRangeProblem') };
    const source = this._sourceFrom(draft.source);
    if (!source) return { field: 'sparkline-source', text: this._t('sourceProblem') };
    let group: SheetSparkline;
    try {
      group = this._checked(SPARKLINES, { ...draft, range, source, id: existing?.id ?? this._host.newId() }, sheet, 'sparklines');
    } catch {
      return failed;
    }
    if (existing && jsonEqual(existing, group)) return null;
    if (this._host.refuse() || !this._allowed(existing ? 'change' : 'create', 'sparklines', group.id)) return failed;
    const announce = this._t(existing ? 'sparklinesChanged' : 'sparklinesAdded', { ref: rangeToA1(range) });
    return this._host.run(putSparklines(this._host.view, sheet.id, group, () => this._host.newId()), { announce }) ? null : failed;
  }
}

export const chartStyles = css`
  .ls-charts {
    position: absolute;
    z-index: 8;
    overflow: hidden;
    overflow: clip;
    pointer-events: none;
  }

  .ls-charts-frozen { z-index: 9; }

  .ls-chart {
    position: absolute;
    box-sizing: border-box;
    pointer-events: auto;
    touch-action: pinch-zoom;
    background: var(--ls-cell-bg, #fff);
    border: 1px solid var(--ls-chart-border, #767676);
    border-radius: 4px;
  }

  .ls-chart:focus-within,
  .ls-chart-dragged {
    border-color: var(--ls-chart-accent, #1a73e8);
    box-shadow: 0 0 0 1px var(--ls-chart-accent, #1a73e8);
  }

  .ls-chart-dragged y11n-chart { opacity: 0.85; }

  .ls-chart-mode {
    position: absolute;
    inset: auto 0 0 0;
    padding: 4px 8px;
    border-top: 1px solid var(--ls-chart-accent, #1a73e8);
    background: var(--ls-cell-bg, #fff);
    color: var(--ls-text-color, #333);
    outline: none;
  }

  .ls-chart y11n-chart {
    height: 100%;
    border-radius: 3px;
    overflow: hidden;
  }

  .ls-chart y11n-chart::part(head) { cursor: move; }
  .ls-chart-locked y11n-chart::part(head) { cursor: auto; }

  .ls-chart-corner {
    position: absolute;
    right: 0;
    bottom: 0;
    width: 24px;
    height: 24px;
    cursor: nwse-resize;
    background: linear-gradient(135deg, transparent 72%, var(--ls-chart-accent, #1a73e8) 72% 78%, transparent 78% 86%, var(--ls-chart-accent, #1a73e8) 86% 92%, transparent 92%);
    opacity: 0;
  }

  .ls-chart:hover .ls-chart-corner,
  .ls-chart:focus-within .ls-chart-corner { opacity: 1; }

  /* The active cell is under it: the cells show, with an outline where the chart is */
  .ls-chart-behind {
    background: transparent;
    border-style: dashed;
    pointer-events: none;
  }

  .ls-chart-behind y11n-chart,
  .ls-chart-behind .ls-chart-corner { opacity: 0; }

  .ls-chart-name {
    position: absolute;
    right: 0;
    top: 0;
    max-width: 60%;
    padding: 1px 6px;
    overflow: hidden;
    text-overflow: ellipsis;
    white-space: nowrap;
    font-size: 11px;
    color: var(--ls-text-color, #333);
    background: var(--ls-header-bg, #f3f3f3);
  }

  .ls-sparkline {
    position: absolute;
    inset: 2px;
    width: calc(100% - 4px);
    height: calc(100% - 4px);
    overflow: visible;
    pointer-events: none;
  }

  /* A number over its sparkline stays readable */
  .ls-has-sparkline .cell-text:not(:empty) {
    position: relative;
    padding: 0 3px;
    border-radius: 2px;
    background: var(--_cell-bg);
  }

  @media (hover: none) {
    .ls-chart-corner { opacity: 1; }
  }

  @media (forced-colors: active) {
    .ls-chart { border-color: CanvasText; }
    .ls-chart:focus-within { outline: 2px solid Highlight; }
    .ls-sparkline { forced-color-adjust: none; }
    .ls-sparkline path { stroke: CanvasText; }
    .ls-sparkline path[fill]:not([fill='none']) { fill: CanvasText; }
  }
`;
