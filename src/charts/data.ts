/** From the cells of a chart's source to its series and categories. */
import { numberFormatKind } from '../formats/options.js';
import type { NumberFormatOptions, SheetChart } from '../types.js';
import { isErrorCode } from '../engine/values.js';
import { MAX_CHART_SERIES } from './chart.js';

/** One series. `values` are in the order of the categories; null is a gap. */
export interface ChartSeriesData {
  name: string;
  values: ReadonlyArray<number | null>;
  /** How its values are written; plain numbers without it */
  format?: NumberFormatOptions | null;
  /** The points that are errors in the source, by index (`#DIV/0!`); gaps in `values` */
  errors?: Readonly<Record<number, string>>;
}

/** What a chart shows: the `data` of `<y11n-chart>`. */
export interface ChartData {
  /** A label per point */
  categories: readonly string[];
  /** What the categories are (`Month`) */
  categoryName?: string;
  /** Scatter charts: where each point is on the horizontal axis; 1, 2, 3 without it */
  x?: ReadonlyArray<number | null>;
  xFormat?: NumberFormatOptions | null;
  series: readonly ChartSeriesData[];
}

/** The rows and columns a chart is made from, however they were computed. */
export interface ChartSource {
  readonly rows: number;
  readonly cols: number;
  /** Undefined for a blank cell; an error is its code */
  value(row: number, col: number): unknown;
  /** As the reader sees it */
  text(row: number, col: number): string;
  format(row: number, col: number): NumberFormatOptions | null;
  /** Whether a row is hidden, by a filter or by hand */
  hidden?(row: number): boolean;
  hiddenCol?(col: number): boolean;
  /** Rows and columns that are totals, and what each is named, when the source is a pivot table */
  readonly groups?: ChartGroups;
}

/** The parts of a pivot table a chart shows. */
export interface ChartGroups {
  categoryName: string;
  rows: ReadonlyArray<{ at: number; name: string }>;
  columns: ReadonlyArray<{ at: number; name: string }>;
}

export interface ReadChart {
  data: ChartData;
  /** The place of a point's value in the source */
  at(series: number, point: number): { row: number; col: number } | null;
  /** Series and points in the source that are not in the chart, as there are too many */
  left: { series: number; points: number };
}

/** Points a series can have. */
export const MAX_CHART_POINTS = 100_000;

const isBlank = (v: unknown) => v === undefined || v === '';
const isText = (v: unknown) => typeof v === 'string' && v !== '' && !isErrorCode(v);

/** How many of the first columns are text next to columns of numbers: `Region`, `City` beside `Sales`. */
function labelColumns(source: ChartSource, from: number): number {
  const { rows, cols } = source;
  let count = 0;
  while (count < cols - 1) {
    let texts = 0;
    for (let r = from; r < Math.min(rows, 1000); r++) {
      const v = source.value(r, count);
      if (typeof v === 'number') return Math.max(1, count);
      if (isText(v)) texts++;
    }
    if (texts === 0) break;
    count++;
  }
  return Math.max(1, count);
}

/** Whether a source starts with a row and a column of names, as Excel reads it. */
export function guessHeaders(source: ChartSource): { row: boolean; col: boolean } {
  const { rows, cols } = source;
  // An empty corner: what is beside and below it are names, even numbers (years)
  if (rows > 1 && cols > 1 && isBlank(source.value(0, 0))) return { row: true, col: true };
  const named = (count: number, value: (i: number) => unknown, date: (i: number) => boolean) => {
    let found = false;
    for (let i = 0; i < Math.min(count, 1000); i++) {
      const v = value(i);
      if (isBlank(v)) continue;
      if (!isText(v) && !date(i)) return false;
      found = true;
    }
    return found;
  };
  const isDate = (r: number, c: number) => typeof source.value(r, c) === 'number' && numberFormatKind(source.format(r, c)) === 'date';
  let col = cols > 1 && named(rows - 1, (i) => source.value(i + 1, 0), (i) => isDate(i + 1, 0));
  const from = col ? 1 : 0;
  const row = rows > 1 && named(cols - from, (i) => source.value(0, i + from), (i) => isDate(0, i + from));
  // One row of numbers after a name
  if (!col && rows === 1 && cols > 1) col = isText(source.value(0, 0));
  return { row, col };
}

/** Read a chart's series. Hidden rows and columns and a pivot table's totals are left out; anything but a number is a gap. */
export function readChart(source: ChartSource, chart: Pick<SheetChart, 'type' | 'seriesIn' | 'headers'>, names: { series(n: number): string }): ReadChart {
  const { groups } = source;
  const headers = groups ? { row: true, col: true } : chart.headers === 'auto' ? guessHeaders(source) : chart.headers;
  const first = { row: headers.row && source.rows > 1 ? 1 : 0, col: headers.col && source.cols > 1 ? 1 : 0 };
  // Several columns of text are the names of the points together, where nobody said how many there are
  if (chart.headers === 'auto' && first.col === 1) first.col = labelColumns(source, first.row);
  const lines = (from: number, count: number, keep: (i: number) => boolean) =>
    Array.from({ length: Math.max(0, count - from) }, (_, i) => i + from).filter(keep);
  const rows = groups ? groups.rows.map((r) => r.at) : lines(first.row, source.rows, (r) => !source.hidden?.(r));
  const cols = groups ? groups.columns.map((c) => c.at) : lines(first.col, source.cols, (c) => !source.hiddenCol?.(c));
  const across = chart.seriesIn === 'rows' || (chart.seriesIn === 'auto' && !groups && cols.length > rows.length);

  let series = across ? rows : cols;
  let points = across ? cols : rows;
  const cell = (s: number, p: number) => (across ? { row: s, col: p } : { row: p, col: s });
  const value = (s: number, p: number) => source.value(cell(s, p).row, cell(s, p).col);
  const hasNames = across ? headers.col : headers.row;
  const hasCategories = across ? headers.row : headers.col;

  // Scatter: the first series is the horizontal position, unless the names already are numbers
  let xAt: number | null = null;
  if (chart.type === 'scatter' && !groups) {
    const names0 = hasCategories && points.some((p) => typeof value(0, p) === 'number');
    if (names0) xAt = 0;
    else if (series.length > 1) {
      xAt = series[0];
      series = series.slice(1);
    }
  }

  const left = { series: Math.max(0, series.length - MAX_CHART_SERIES), points: Math.max(0, points.length - MAX_CHART_POINTS) };
  series = series.slice(0, MAX_CHART_SERIES);
  points = points.slice(0, MAX_CHART_POINTS);

  const nameOf = (list: ChartGroups['rows'], at: number) => list.find((g) => g.at === at)?.name ?? '';
  const numbers = (s: number) => points.map((p) => (typeof value(s, p) === 'number' ? (value(s, p) as number) : null));
  const formatOf = (s: number) => {
    const p = points.find((q) => typeof value(s, q) === 'number');
    return p === undefined ? null : source.format(cell(s, p).row, cell(s, p).col);
  };

  /** What the first columns say of a row, the first row of a column */
  const label = (row: number) => Array.from({ length: Math.max(1, first.col) }, (_, c) => source.text(row, c)).filter(Boolean).join(', ');
  const rowNames = groups && new Map(groups.rows.map((r) => [r.at, r.name]));
  const categories = points.map((p, i) => {
    if (groups) return across ? nameOf(groups.columns, p) : (rowNames!.get(p) ?? '');
    return !hasCategories ? String(i + 1) : across ? source.text(0, p) : label(p);
  });
  const data: ChartData = {
    categories,
    series: series.map((s, i) => {
      const errors: Record<number, string> = {};
      points.forEach((p, at) => {
        const v = value(s, p);
        if (isErrorCode(v)) errors[at] = v;
      });
      const own = groups ? nameOf(across ? groups.rows : groups.columns, s) : hasNames ? (across ? label(s) : source.text(0, s)) : '';
      return {
        name: own || names.series(i + 1),
        values: numbers(s),
        format: formatOf(s),
        ...(Object.keys(errors).length > 0 ? { errors } : {}),
      };
    }),
  };
  const corner = groups ? groups.categoryName : hasCategories && hasNames ? label(0) : '';
  if (corner) data.categoryName = corner;
  if (xAt !== null) {
    data.x = numbers(xAt);
    data.xFormat = formatOf(xAt);
    const xName = hasNames ? source.text(across ? xAt : 0, across ? 0 : xAt) : '';
    if (xName) data.categoryName = xName;
  }
  return {
    data,
    at: (s, p) => (series[s] === undefined || points[p] === undefined ? null : cell(series[s], points[p])),
    left,
  };
}
