/** A chart in words: the generated description, and a point as it is read. */
import type { SheetSparkline } from '../types.js';
import type { ChartLocalization } from '../i18n/chart-messages.js';
import type { ChartData } from './data.js';
import { valueText } from './format.js';
import { type ChartOptions, isRound, seriesName } from './geometry.js';
import { extremeOf } from './navigate.js';
import { trendOf } from './scale.js';

const localeOf = (l10n: ChartLocalization) => (l10n.explicit ? l10n.locale : null);
/** Series named, and told the direction of, in a description. */
const NAMED = 8;
const DIRECTIONS = 4;

/** Text of a value of a series; words for a gap or an error. */
export function pointValue(data: ChartData, series: number, point: number, l10n: ChartLocalization): string {
  const s = data.series[series];
  const t = l10n.strings.charts;
  const value = s?.values[point] ?? null;
  if (value !== null) return valueText(value, s.format, localeOf(l10n));
  const error = s?.errors?.[point];
  return error ? l10n.t(t.errorValue, { error }) : l10n.t(t.noValue);
}

/** The label of a point; in a scatter chart its place on the horizontal axis. */
export function categoryText(data: ChartData, point: number, l10n: ChartLocalization): string {
  const x = data.x?.[point];
  if (typeof x !== 'number') return data.categories[point] || String(point + 1);
  const text = valueText(x, data.xFormat, localeOf(l10n));
  // Points can have names as well as places
  const name = data.categories[point];
  return name && name !== String(point + 1) && name !== text ? `${name}, ${text}` : text;
}

/** The share of a slice, as text; null when it isn't one. */
export function shareText(data: ChartData, options: ChartOptions, series: number, point: number, l10n: ChartLocalization): string | null {
  if (!isRound(options.type)) return null;
  const values = data.series[series]?.values ?? [];
  const value = values[point] ?? null;
  const total = values.reduce<number>((sum, v) => sum + Math.abs(v ?? 0), 0);
  return value === null || total === 0 ? null : valueText(Math.abs(value) / total, { type: 'percent', decimals: 0 }, localeOf(l10n));
}

/** A point as it is read: `Q3, Revenue: €1,200, 3 of 4`. */
export function describePoint(data: ChartData, options: ChartOptions, series: number, point: number, l10n: ChartLocalization): string {
  const t = l10n.strings.charts;
  const text = pointValue(data, series, point, l10n);
  const share = shareText(data, options, series, point, l10n);
  const several = options.type === 'pie' ? false : data.series.length > 1;
  return l10n.t(several ? t.point : t.pointAlone, {
    category: categoryText(data, point, l10n),
    series: seriesName(data, options, series),
    value: share === null ? text : l10n.t(t.pointShare, { value: text, share }),
    position: point + 1,
    count: data.categories.length,
  });
}

/** What the chart shows, in a few sentences. */
export function describeChart(data: ChartData, options: ChartOptions, l10n: ChartLocalization, left?: { series: number; points: number }): string {
  const t = l10n.strings.charts;
  const { type } = options;
  const shown = type === 'pie' ? data.series.slice(0, 1) : data.series;
  const count = data.categories.length;
  if (shown.length === 0 || count === 0) return l10n.t(t.noData);
  const name = (i: number) => seriesName(data, options, i);
  // Six digits are enough to say, unless the cells show more
  const text = (i: number, value: number) => valueText(shown[i].format ? value : Number(value.toPrecision(6)), shown[i].format, localeOf(l10n));
  const stackable = type !== 'pie' && type !== 'doughnut' && type !== 'scatter';
  const out: string[] = [
    l10n.t(t.describe, {
      type: l10n.t(options.stacking && stackable ? t.stackedTypes[type] : t.types[type]),
      series: l10n.t(shown.length > NAMED ? t.seriesCountMore : t.seriesCount, {
        count: shown.length,
        names: shown.slice(0, NAMED).map((_, i) => name(i)).join(', '),
      }),
      points: l10n.t(shown.length > 1 ? t.pointCountEach : t.pointCount, { count }),
    }),
  ];
  const category = options.axes?.category?.title ?? data.categoryName;
  const value = options.axes?.value?.title;
  if (category && value && !isRound(type)) out.push(l10n.t(t.axesAre, { category, value }));

  // Extremes over all series
  let high: { s: number; p: number } | null = null;
  let low: { s: number; p: number } | null = null;
  let gaps = 0;
  let errors = 0;
  shown.forEach((s, i) => {
    const [h, l] = [extremeOf(s.values, 'high'), extremeOf(s.values, 'low')];
    if (h !== null && (!high || s.values[h]! > shown[high.s].values[high.p]!)) high = { s: i, p: h };
    if (l !== null && (!low || s.values[l]! < shown[low.s].values[low.p]!)) low = { s: i, p: l };
    const wrong = Object.keys(s.errors ?? {}).length;
    errors += wrong;
    for (let p = 0; p < count; p++) if ((s.values[p] ?? null) === null) gaps++;
    gaps -= wrong;
  });
  const top = high as { s: number; p: number } | null;
  const bottom = low as { s: number; p: number } | null;
  if (!top || !bottom) out.push(l10n.t(t.noData));
  else if (isRound(type)) {
    const rings = shown.slice(0, DIRECTIONS).map((s, i) => {
      const order = s.values.map((v, p) => ({ p, v: Math.abs(v ?? 0) })).sort((a, b) => b.v - a.v).slice(0, 3);
      const shares = order.flatMap(({ p }) => {
        const share = shareText(data, options, i, p, l10n);
        return share === null ? [] : [`${categoryText(data, p, l10n)} ${share}`];
      });
      return (shown.length > 1 ? `${name(i)}: ` : '') + shares.join(', ');
    });
    out.push(l10n.t(t.largestShares, { shares: rings.join('; ') }));
  } else {
    const point = ({ s, p }: { s: number; p: number }) => (shown.length > 1 ? `${categoryText(data, p, l10n)}, ${name(s)}` : categoryText(data, p, l10n));
    const [hi, lo] = [text(top.s, shown[top.s].values[top.p]!), text(bottom.s, shown[bottom.s].values[bottom.p]!)];
    out.push(l10n.t(t.rangeIs, { low: lo, high: hi }));
    if (top.s !== bottom.s || top.p !== bottom.p) out.push(l10n.t(t.highestIs, { point: point(top), value: hi }), l10n.t(t.lowestIs, { point: point(bottom), value: lo }));
    if (type !== 'scatter' && shown.length <= DIRECTIONS) {
      shown.forEach((s, i) => {
        const known = s.values.filter((v): v is number => v !== null);
        if (known.length < 2) return;
        const [first, last] = [known[0], known[known.length - 1]];
        out.push(l10n.t(first === last ? t.levels : last > first ? t.rises : t.falls, { series: name(i), first: text(i, first), last: text(i, last) }));
      });
    }
    shown.forEach((s, i) => {
      if (!options.series?.[i]?.trendline || (options.stacking && type !== 'scatter')) return;
      const trend = trendOf(type === 'scatter' ? (data.x ?? data.categories.map((_, p) => p + 1)) : data.categories.map((_, p) => p), s.values);
      if (trend) out.push(l10n.t(trend.slope > 0 ? t.trendUp : trend.slope < 0 ? t.trendDown : t.trendFlat, { series: name(i) }));
    });
  }
  if (gaps > 0) out.push(l10n.t(t.gapCount, { count: gaps }));
  if (errors > 0) out.push(l10n.t(t.errorCount, { count: errors }));
  if (left && (left.series > 0 || left.points > 0)) out.push(l10n.t(t.leftOut, { series: left.series, points: left.points }));
  return out.join(' ');
}

/** A sparkline in words, for its cell. */
export function describeSparkline(values: ReadonlyArray<number | null>, type: SheetSparkline['type'], write: (value: number) => string, l10n: ChartLocalization): string {
  const t = l10n.strings.charts;
  const known = values.filter((v): v is number => v !== null);
  if (known.length === 0) return l10n.t(t.sparklineEmpty);
  const points = l10n.t(t.pointCount, { count: known.length });
  if (type === 'winLoss') {
    return l10n.t(t.sparklineWinLoss, { points, wins: known.filter((v) => v > 0).length, losses: known.filter((v) => v < 0).length });
  }
  const [high, low] = known.reduce(([h, l], v) => [Math.max(h, v), Math.min(l, v)], [-Infinity, Infinity]);
  return l10n.t(t.sparkline, { points, first: write(known[0]), last: write(known[known.length - 1]), high: write(high), low: write(low) });
}

/** What a chart is called: its title, the name of its only series, or its type. */
export function chartTitle(data: ChartData | null, options: ChartOptions, l10n: ChartLocalization): string {
  if (options.title) return options.title;
  return (data?.series.length === 1 && seriesName(data, options, 0)) || l10n.t(l10n.strings.charts.types[options.type]);
}
