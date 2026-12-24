/** Charts and sparklines in the grid: what is drawn, commands, dialogs and what is said. Charts lie on the grid's floating layer. */
import { css, html, svg } from 'lit';
import type { TemplateResult } from 'lit';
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
import { CHARTS, DEFAULT_CHART_SIZE, MAX_CHART_ALT, MAX_CHART_SIZE, MAX_CHART_TITLE, MIN_CHART_SIZE } from '../../charts/chart.js';
import { addChart, changeChart, putSparklines, removeChart, removeSparklines } from '../../charts/commands.js';
import { chartTitle, describeSparkline } from '../../charts/describe.js';
import { valueText } from '../../charts/format.js';
import { type SourcedChart, sourceChart } from '../../charts/source.js';
import { SPARKLINES } from '../../charts/sparkline.js';
import { SPARK_BOX, sparkRange, sparkline } from '../../charts/spark-geometry.js';
import type { BoxAnchor, FloatingKind, FloatingLayer } from '../../controllers/floating-layer.js';
import { parseFormula, sheetPrefix } from '../../engine/parser.js';
import type { MessageParams } from '../../i18n/messages.js';
import type { ChartsStrings } from '../../i18n/ns/charts.js';
import { findObject, inRange, rangesOverlap } from '../../objects/collection.js';
import type { SheetView } from '../../objects/command.js';
import type { Operation } from '../../collab/operation-types.js';
import { filledBlock } from '../../objects/region.js';
import { parseA1Range, rangeToA1 } from '../../utils/conditional-format.js';
import { canonicalizeFormula, localizeFormula } from '../../utils/formula-locale.js';
import { jsonClone, jsonEqual } from '../../utils/json.js';
import { shiftFormulaReferences } from '../../utils/references.js';
import { type CellDecoration, type GridExtension, type MenuEntry, type ObjectsHost, checkedObject, tooLongText } from '../objects-host.js';

type Text = Exclude<keyof ChartsStrings, 'types' | 'typesShort' | 'stackedTypes' | 'legends'>;
type Action = BeforeChartChangeDetail['action'];

/** What a chart shows, kept until something it may be made of changes. */
interface Read {
  chart: SheetChart;
  revision: number;
  l10n: ObjectsHost['l10n'];
  result: SourcedChart | string;
}

const ICONS: Record<'edit' | 'move' | 'size' | 'delete', string> = {
  edit: 'M3 13l.7-3L11 2.7l2.3 2.3L6 12.3zM9.5 4.2l2.3 2.3',
  move: 'M8 2v12M2 8h12M6 4l2-2 2 2M6 12l2 2 2-2M4 6L2 8l2 2M12 6l2 2-2 2',
  size: 'M3 3l10 10M3 7V3h4M13 9v4H9',
  delete: 'M3 4.5h10M6 4.5V3h4v1.5M4.5 4.5l.5 9h6l.5-9M7 7v4M9 7v4',
};
/** Cells whose sparklines get one scale. */
const MAX_GROUP = 10_000;
const KEPT = 2000;

export class ChartsExtension implements GridExtension {
  private readonly _reads = new Map<string, Read>();
  private _sparks = { revision: -1, lists: null as unknown, cells: new Map<string, { values: Array<number | null>; format: NumberFormatOptions | null }>(), ranges: new Map<string, ReturnType<typeof sparkRange>>() };

  constructor(
    private readonly _host: ObjectsHost,
    /** Where charts float over the cells, with whatever else does */
    private readonly _layer: FloatingLayer
  ) {
    _layer.add(this._floating);
  }

  // ─── Reading ──────────────────────────────────────────

  private _t(key: Text, params?: MessageParams): string {
    const { l10n } = this._host;
    return l10n.t(l10n.strings.charts[key], params);
  }

  private get _sheet(): SheetView {
    return this._host.sheet;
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

  // ─── On the floating layer ────────────────────────────

  private readonly _floating: FloatingKind<SheetChart> = {
    name: 'chart',
    tag: 'y11n-chart',
    min: { width: MIN_CHART_SIZE, height: MIN_CHART_SIZE },
    max: { width: MAX_CHART_SIZE, height: MAX_CHART_SIZE },
    handle: '.head',
    scroller: '.table',
    items: () => this._sheet.objects().charts,
    title: (chart) => this._title(chart),
    say: (text, params) => this._t(text, params),
    load: () => import('../../components/y11n-chart.js'),
    render: (chart, idle) => this._renderChart(chart, idle),
    // In the plot and the table it is the chart's
    ownsEscape: (target) => target.tagName !== 'BUTTON',
    place: (chart, change, said) => this._place(chart, change, said),
  };

  private _renderChart(chart: SheetChart, idle: boolean): TemplateResult {
    const read = this._read(chart);
    const [data, left, problem] = typeof read === 'string' ? [null, null, this._t('sourceError', { error: read })] : [read.data, read.left, ''];
    const actions: ChartAction[] = this._host.locked ? [] : (['edit', 'move', 'size', 'delete'] as const).map((id) => ({ id, label: this._t(id), icon: ICONS[id] }));
    return html`<y11n-chart
      .l10n=${this._host.l10n}
      .data=${data}
      .options=${chart}
      .left=${left}
      .problem=${problem}
      .actions=${actions}
      .headingLevel=${2}
      .idle=${idle}
      point-select
      @chart-point-select=${(e: CustomEvent<ChartPointDetail>) => this._goToCell(chart, e.detail)}
      @chart-action=${(e: CustomEvent<{ id: string }>) => this._act(chart, e.detail.id)}
      @chart-leave=${() => this._host.focusCells()}
    ></y11n-chart>`;
  }

  /** Put the focus on a chart's points. */
  focusChart(id: string): boolean {
    return this._layer.focus('chart', id);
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
    else if (action === 'move' || action === 'size') this._layer.startKeys('chart', chart.id, action);
  }

  private _place(chart: SheetChart, change: (anchor: BoxAnchor) => BoxAnchor, said: string): void {
    if (!this._allowed('move', 'charts', chart.id)) return;
    this._host.run(changeChart(this._sheet.id, chart.id, (c) => ({ ...c, anchor: change(c.anchor) })), { announce: said });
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
    return group ? { after: this._describe(group, cell) } : null;
  }

  names(ops: readonly Operation[]): string | null {
    const names = ops.flatMap((op) => {
      if (op.type !== 'setObject' && op.type !== 'removeObject') return [];
      if (op.list === 'sparklines') return this._t('sparklines');
      if (op.list !== 'charts') return [];
      const chart = op.type === 'setObject' ? (op.object as SheetChart) : null;
      if (!chart) return this._t('menuLabel');
      const title = this._title(chart, this._host.view.sheet(op.sheet) ?? undefined);
      // Named by its type ("Column chart"), it says already that it is a chart
      const { l10n } = this._host;
      return title === l10n.t(l10n.strings.charts.types[chart.type]) ? title : this._t('named', { title });
    });
    return [...new Set(names)].join(', ') || null;
  }

  sheetShown(): string | null {
    const count = this._sheet.objects().charts.length;
    return count > 0 ? this._t('onSheet', { count }) : null;
  }

  insert(): MenuEntry[] {
    const { locked } = this._host;
    return [
      { id: 'chart', label: this._t('insert'), disabled: locked, run: () => void this.openDialog(null) },
      { id: 'sparklines', label: this._t('insertSparklines'), disabled: locked, run: () => void this.openSparklineDialog() },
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

  // ─── Charts: commands and API ─────────────────────────

  private _allowed(action: Action, list: BeforeChartChangeDetail['list'], id: string, sheet = this._sheet): boolean {
    return this._host.allowed('before-chart-change', { action, list, sheet: sheet.name, id } satisfies BeforeChartChangeDetail);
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
    const anchor: ChartAnchor = { ...start, dx: 0, dy: 0, ...DEFAULT_CHART_SIZE };
    return sheet.id === this._sheet.id ? this._layer.freePlace(anchor) : anchor;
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
    const chart = checkedObject(CHARTS, { type: 'column', ...rest, id: this._host.newId(), source, anchor }, sheet, 'addChart');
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
    const next = checkedObject(CHARTS, { ...chart, ...rest, ...(source !== undefined ? { source: `=${source.replace(/^=/, '')}` } : {}), anchor }, sheet, 'updateChart');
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
    this._layer.release();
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
          problem = this._save(existing?.id ?? null, e.detail);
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
  private _save(id: string | null, draft: ChartDraft): FormProblem | null {
    const notChanged = { text: this._t('notChanged') };
    const sheet = this._sheet;
    const { problem } = this._check(draft);
    if (problem) return { text: problem };
    // Those the dialog shows: a pie has no axes and one series
    const round = draft.type === 'pie' || draft.type === 'doughnut';
    const series = (draft.series ?? []).slice(0, draft.type === 'pie' ? 1 : undefined);
    const tooLong = tooLongText(
      this._host.l10n,
      ['chart-title', draft.title, MAX_CHART_TITLE],
      ['chart-alt', draft.alt, MAX_CHART_ALT],
      ...(round ? [] : (['category', 'value', 'secondary'] as const)).map((key) => [`chart-${key}-title`, draft.axes?.[key]?.title, MAX_CHART_TITLE] as const),
      ...series.map((one, i) => [`chart-series-${i}-name`, one?.name, MAX_CHART_TITLE] as const)
    );
    if (tooLong) return tooLong;
    const { cell, width, height, source, ...rest } = draft;
    const { row, col } = parseA1Range(cell.trim())!.start;
    const was = id === null ? null : findObject(sheet.objects().charts, id);
    if (id !== null && !was) return notChanged;
    const kept = was && was.anchor.row === row && was.anchor.col === col ? { dx: was.anchor.dx, dy: was.anchor.dy } : { dx: 0, dy: 0 };
    let chart: SheetChart;
    try {
      chart = checkedObject(CHARTS, { ...rest, id: id ?? this._host.newId(), source: this._sourceFrom(source), anchor: { row, col, ...kept, width, height } }, sheet, 'chart');
    } catch {
      return notChanged;
    }
    if (was && jsonEqual(was, chart)) {
      this._host.closeDialog(false);
      this.focusChart(chart.id);
      return null;
    }
    if (this._host.refuse() || !this._allowed(was ? 'change' : 'create', 'charts', chart.id)) return notChanged;
    const title = this._title(chart);
    const command = was ? changeChart(sheet.id, chart.id, () => chart) : addChart(this._host.view, sheet.id, chart);
    const announce = was ? this._t('changed', { title }) : this._t('created', { title, ref: coordToRef(chart.anchor) });
    if (!this._host.run(command, { announce })) return notChanged;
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
    const group = checkedObject(SPARKLINES, { ...rest, id: this._host.newId(), source: `=${source.replace(/^=/, '')}` }, sheet, 'addSparklines');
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
    /** As it is now */
    const current = () => (existing && findObject(this._sheet.objects().sparklines, existing.id)) ?? null;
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
          problem = this._saveSparklines(current(), e.detail);
          if (problem) this._host.requestUpdate();
          else this._host.closeDialog();
        }}
        @sparkline-remove=${() => {
          this._host.closeDialog();
          const group = current();
          if (group) this.removeSparklinesAsUser(group.range.start);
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
      group = checkedObject(SPARKLINES, { ...draft, range, source, id: existing?.id ?? this._host.newId() }, sheet, 'sparklines');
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
  .ls-chart y11n-chart {
    height: 100%;
    border-radius: 3px;
    overflow: hidden;
  }

  .ls-chart y11n-chart::part(head) { cursor: move; }
  .ls-chart.ls-float-locked y11n-chart::part(head) { cursor: auto; }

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

  @media (forced-colors: active) {
    .ls-sparkline { forced-color-adjust: none; }
    .ls-sparkline path { stroke: CanvasText; }
    .ls-sparkline path[fill]:not([fill='none']) { fill: CanvasText; }
  }
`;
