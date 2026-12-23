/** Charts as stored: checking them, and what rows, columns and renamed things do to them. */
import type { ChartAnchor, ChartAxis, ChartSeriesOptions, ChartType, SheetChart } from '../types.js';
import { field, isRecord } from '../objects/collection.js';
import { fieldReader } from '../objects/fields.js';
import type { NormalizeContext, ObjectKind } from '../objects/kind.js';
import { type StructureChange, adjustFormulaForStructureChange, shiftIndex } from '../utils/references.js';

export const CHART_TYPES: readonly ChartType[] = ['column', 'bar', 'line', 'area', 'pie', 'doughnut', 'scatter', 'combo'];
export const LEGEND_POSITIONS: ReadonlyArray<SheetChart['legend']> = ['auto', 'none', 'top', 'right', 'bottom'];
/** Smallest and largest size of a chart, in px. */
export const MIN_CHART_SIZE = 120;
export const MAX_CHART_SIZE = 4000;
export const DEFAULT_CHART_SIZE = { width: 480, height: 288 };
export const MAX_CHART_SERIES = 64;
const MAX_TITLE = 255;
const MAX_ALT = 2000;

function axis(value: unknown, path: string, ctx: NormalizeContext): ChartAxis | undefined {
  if (value === undefined) return undefined;
  if (!isRecord(value)) return ctx.problem(path, 'must be an object'), undefined;
  const read = fieldReader(value, ctx, path);
  const out: ChartAxis = {};
  const title = read.text('title', MAX_TITLE);
  if (title) out.title = title;
  const min = read.number('min', -1e300, 1e300, true);
  const max = read.number('max', -1e300, 1e300, true);
  if (min !== undefined && max !== undefined && min >= max) ctx.problem(path, 'min must be less than max');
  if (min !== undefined) out.min = min;
  if (max !== undefined) out.max = max;
  return Object.keys(out).length > 0 ? out : undefined;
}

function series(value: unknown, path: string, ctx: NormalizeContext): ChartSeriesOptions | null {
  if (value === null) return null;
  if (!isRecord(value)) return ctx.problem(path, 'must be an object or null'), null;
  const read = fieldReader(value, ctx, path);
  const out: ChartSeriesOptions = {};
  const name = read.text('name', MAX_TITLE);
  if (name) out.name = name;
  if (field(value, 'type') !== undefined) out.type = read.oneOf('type', ['column', 'line', 'area']);
  if (field(value, 'axis') !== undefined) out.axis = read.oneOf('axis', ['primary', 'secondary']);
  const color = read.color('color');
  if (color !== undefined) out.color = color;
  if (read.flag('trendline')) out.trendline = true;
  return Object.values(out).some((v) => v !== undefined) ? out : null;
}

function anchorOf(value: unknown, path: string, ctx: NormalizeContext): ChartAnchor | undefined {
  if (!isRecord(value)) return ctx.problem(path, 'must be an object'), undefined;
  const read = fieldReader(value, ctx, path);
  const row = read.number('row', 0, ctx.rows - 1);
  const col = read.number('col', 0, ctx.cols - 1);
  const dx = read.number('dx', 0, 100_000, true) ?? 0;
  const dy = read.number('dy', 0, 100_000, true) ?? 0;
  const width = read.number('width', MIN_CHART_SIZE, MAX_CHART_SIZE);
  const height = read.number('height', MIN_CHART_SIZE, MAX_CHART_SIZE);
  if (row === undefined || col === undefined || width === undefined || height === undefined) return undefined;
  if (!Number.isInteger(row) || !Number.isInteger(col)) return ctx.problem(path, 'must be at a cell of the sheet'), undefined;
  return { row, col, dx, dy, width, height };
}

function normalize(input: unknown, ctx: NormalizeContext): SheetChart | null {
  const { path, problem } = ctx;
  if (!isRecord(input)) return problem(path, 'must be an object'), null;
  const read = fieldReader(input, ctx);
  const id = read.id();
  const type = read.oneOf('type', CHART_TYPES);
  const source = read.formula('source');
  const seriesIn = read.oneOf('seriesIn', ['auto', 'columns', 'rows'] as const, 'auto');
  const legend = read.oneOf('legend', LEGEND_POSITIONS, 'auto');
  const anchor = anchorOf(field(input, 'anchor'), `${path}.anchor`, ctx);
  if (id === undefined || type === undefined || source === undefined || seriesIn === undefined || legend === undefined || !anchor) return null;
  const given = field(input, 'headers') ?? 'auto';
  let headers: SheetChart['headers'] = 'auto';
  if (given !== 'auto') {
    if (!isRecord(given)) return problem(`${path}.headers`, 'must be "auto" or an object'), null;
    const h = fieldReader(given, ctx, `${path}.headers`);
    headers = { row: h.flag('row') ?? false, col: h.flag('col') ?? false };
  }
  const out: SheetChart = { id, type, source, seriesIn, headers, legend, dataLabels: read.flag('dataLabels') ?? false, anchor };
  if (field(input, 'stacking') !== undefined) {
    const stacking = read.oneOf('stacking', ['stacked', 'percent'] as const);
    if (stacking) out.stacking = stacking;
  }
  const title = read.text('title', MAX_TITLE);
  if (title) out.title = title;
  const alt = read.text('alt', MAX_ALT);
  if (alt) out.alt = alt;
  const axes = field(input, 'axes');
  if (axes !== undefined) {
    if (!isRecord(axes)) return problem(`${path}.axes`, 'must be an object'), null;
    const kept: NonNullable<SheetChart['axes']> = {};
    for (const key of ['category', 'value', 'secondary'] as const) {
      const a = axis(field(axes, key), `${path}.axes.${key}`, ctx);
      if (a) kept[key] = a;
    }
    if (Object.keys(kept).length > 0) out.axes = kept;
  }
  const list = field(input, 'series');
  if (list !== undefined) {
    if (!Array.isArray(list) || list.length > MAX_CHART_SERIES) {
      return problem(`${path}.series`, `must be a list of at most ${MAX_CHART_SERIES} entries`), null;
    }
    const kept = list.map((s, i) => series(s, `${path}.series[${i}]`, ctx));
    if (kept.some((s) => s !== null)) out.series = kept;
  }
  return out;
}

/** A chart stays when its cell is deleted (its data may be elsewhere): it moves to the first cell left. */
function adjust(chart: SheetChart, change: StructureChange, sheet: string): SheetChart {
  const { anchor } = chart;
  const isRow = change.axis === 'row';
  const from = isRow ? anchor.row : anchor.col;
  const moved = shiftIndex(from, change);
  const to = moved ?? Math.max(0, change.index - 1);
  const source = adjustFormulaForStructureChange(chart.source, change, { formulaSheet: sheet });
  if (to === from && source === chart.source && moved !== null) return chart;
  const next = { ...anchor, [isRow ? 'row' : 'col']: to };
  if (moved === null) next[isRow ? 'dy' : 'dx'] = 0;
  return { ...chart, source, anchor: next };
}

export const CHARTS: ObjectKind<SheetChart> = {
  key: 'charts',
  limit: 128,
  lastWriterWins: true,
  normalize,
  adjust,
  // A chart is not on cells: when its corner is outside, it moves to the last row or column
  fit(chart, rows, cols) {
    const { anchor } = chart;
    if (anchor.row < rows && anchor.col < cols) return chart;
    return { ...chart, anchor: { ...anchor, row: Math.min(anchor.row, rows - 1), col: Math.min(anchor.col, cols - 1), dx: 0, dy: 0 } };
  },
  mapFormulas(chart, map) {
    const source = map(chart.source);
    return source === chart.source ? chart : { ...chart, source };
  },
};
