/**
 * Where everything in a chart is drawn. Pure: from data, options and a size
 * to SVG paths and texts, so it can be tested without a browser and is the
 * same for the drawing, the pointer and the keyboard (`locate`, `nearest`).
 */
import type { ChartSeriesOptions, SheetChart } from '../types.js';
import type { LocaleDefinition } from '../locale/locale.js';
import type { ChartData } from './data.js';
import { fitText, textWidth, tickTexts, valueText } from './format.js';
import { type Scale, trendOf, valueScale } from './scale.js';

/** How a chart is drawn: a stored chart without where its data is and where it stands. */
export type ChartOptions = Pick<SheetChart, 'type'> &
  Partial<Pick<SheetChart, 'stacking' | 'title' | 'alt' | 'axes' | 'legend' | 'dataLabels' | 'series'>>;

export interface Point {
  x: number;
  y: number;
}

export interface ChartMark {
  kind: 'bar' | 'area' | 'line' | 'marker' | 'slice' | 'trend';
  series: number;
  /** The point it is of; null when it is of the whole series */
  point: number | null;
  /** Which colour, pattern, dash and marker: the series, or the slice */
  look: number;
  d: string;
}

export interface ChartText extends Point {
  text: string;
  anchor: 'start' | 'middle' | 'end';
  kind: 'tick' | 'title' | 'label' | 'name';
  /** Turned to read upwards */
  turned?: boolean;
}

export interface ChartGeometry {
  width: number;
  height: number;
  plot: { left: number; top: number; right: number; bottom: number };
  marks: ChartMark[];
  texts: ChartText[];
  /** Grid lines, and the line the bars stand on */
  grid: string;
  base: string;
  /** Names for the legend; empty when the names are in the drawing or there is one series */
  legend: Array<{ look: number; name: string; kind: ChartMark['kind'] }>;
  /** Series the keyboard and the pointer can reach, in order */
  series: number[];
  /** Whether points are read by category, all series at once */
  byCategory: boolean;
  /** The middle of a point (a bar's end, a slice's middle); null for a gap */
  locate(series: number, point: number): Point | null;
  /** The point nearest to a place, or null when none is meant */
  nearest(x: number, y: number): { series: number; point: number } | null;
}

/** Points above which lines and bars are drawn by the pixel, not one by one. */
export const THIN_ABOVE = 2000;
const FONT = 12;
const ROW = 18;
const MAX_BAR = 40;
const n = (v: number) => String(Math.round(v * 100) / 100);
const M = ({ x, y }: Point) => `M${n(x)} ${n(y)}`;
const L = ({ x, y }: Point) => `L${n(x)} ${n(y)}`;

/** The shapes of markers, by series: circle, square, triangle, diamond, triangle down, cross. */
export function markerPath({ x, y }: Point, look: number, r = 4): string {
  const at = (...points: Array<[number, number]>) => points.map(([dx, dy], i) => (i ? L : M)({ x: x + dx * r, y: y + dy * r })).join('') + 'Z';
  switch (look % 6) {
    case 0:
      return `M${n(x - r)} ${n(y)}a${r} ${r} 0 1 0 ${2 * r} 0a${r} ${r} 0 1 0 ${-2 * r} 0Z`;
    case 1:
      return at([-0.9, -0.9], [0.9, -0.9], [0.9, 0.9], [-0.9, 0.9]);
    case 2:
      return at([0, -1.15], [1.1, 0.85], [-1.1, 0.85]);
    case 3:
      return at([0, -1.25], [1.25, 0], [0, 1.25], [-1.25, 0]);
    case 4:
      return at([0, 1.15], [1.1, -0.85], [-1.1, -0.85]);
    default:
      return at([-1, -0.4], [-0.4, -0.4], [-0.4, -1], [0.4, -1], [0.4, -0.4], [1, -0.4], [1, 0.4], [0.4, 0.4], [0.4, 1], [-0.4, 1], [-0.4, 0.4], [-1, 0.4]);
  }
}

/** How a series is drawn. */
export function seriesKind(options: ChartOptions, index: number, count: number): 'column' | 'line' | 'area' {
  if (options.type === 'line' || options.type === 'area') return options.type;
  if (options.type !== 'combo') return 'column';
  return options.series?.[index]?.type ?? (index === count - 1 && count > 1 ? 'line' : 'column');
}

/** Name of a series: its own, or the one in the data. */
export function seriesName(data: ChartData, options: ChartOptions, index: number): string {
  return options.series?.[index]?.name ?? data.series[index]?.name ?? '';
}

export const isRound = (type: SheetChart['type']) => type === 'pie' || type === 'doughnut';

export function layoutChart(data: ChartData, options: ChartOptions, size: { width: number; height: number }, locale: LocaleDefinition | null = null): ChartGeometry {
  const width = Math.max(40, size.width);
  const height = Math.max(40, size.height);
  return isRound(options.type) ? round(data, options, width, height, locale) : cartesian(data, options, width, height, locale);
}

// ─── Pie and doughnut ─────────────────────────────────

function round(data: ChartData, options: ChartOptions, width: number, height: number, locale: LocaleDefinition | null): ChartGeometry {
  const rings = options.type === 'pie' ? data.series.slice(0, 1) : data.series;
  const cx = width / 2;
  const cy = height / 2;
  const outer = Math.max(8, Math.min(width, height) / 2 - 6);
  const hole = options.type === 'pie' ? 0 : outer * 0.5;
  const thick = (outer - hole) / Math.max(1, rings.length);
  // Sizes, as in Excel: a negative number is as large as without its sign
  const angles = rings.map((s) => {
    const sizes = s.values.map((v) => Math.abs(v ?? 0));
    const total = sizes.reduce((a, b) => a + b, 0);
    let at = 0;
    return sizes.map((v) => {
      const from = total > 0 ? at / total : 0;
      at += v;
      return { from, to: total > 0 ? at / total : 0 };
    });
  });
  const on = (turn: number, r: number): Point => ({ x: cx + r * Math.sin(turn * 2 * Math.PI), y: cy - r * Math.cos(turn * 2 * Math.PI) });
  const ring = (i: number) => ({ out: outer - i * thick, in: Math.max(0, outer - (i + 1) * thick + (rings.length > 1 ? 2 : 0)) });
  const marks: ChartMark[] = [];
  const texts: ChartText[] = [];
  angles.forEach((slices, series) => {
    const r = ring(series);
    slices.forEach(({ from, to }, point) => {
      if (to <= from) return;
      const middle = (from + to) / 2;
      const arc = (radius: number, end: number, sweep: 0 | 1) => `A${n(radius)} ${n(radius)} 0 0 ${sweep} ${n(on(end, radius).x)} ${n(on(end, radius).y)}`;
      // In two halves, so that a whole ring is drawn too
      const inner = r.in > 0 ? L(on(to, r.in)) + arc(r.in, middle, 0) + arc(r.in, from, 0) : L({ x: cx, y: cy });
      marks.push({ kind: 'slice', series, point, look: point, d: M(on(from, r.out)) + arc(r.out, middle, 1) + arc(r.out, to, 1) + inner + 'Z' });
      if (options.dataLabels && (to - from) * 2 * Math.PI * ((r.in + r.out) / 2) > 30 && r.out - r.in > 16) {
        const at = on(middle, r.in > 0 ? (r.in + r.out) / 2 : r.out * 0.68);
        texts.push({ kind: 'label', anchor: 'middle', x: at.x, y: at.y + 4, text: valueText(to - from, { type: 'percent', decimals: 0 }, locale) });
      }
    });
  });
  return {
    width,
    height,
    plot: { left: cx - outer, top: cy - outer, right: cx + outer, bottom: cy + outer },
    marks,
    texts,
    grid: '',
    base: '',
    legend: options.legend === 'none' ? [] : data.categories.map((name, look) => ({ look, name, kind: 'slice' as const })),
    series: rings.map((_, i) => i),
    byCategory: false,
    locate(series, point) {
      const slice = angles[series]?.[point];
      if (!slice || rings[series].values[point] === null) return null;
      const r = ring(series);
      return on((slice.from + slice.to) / 2, r.in > 0 ? (r.in + r.out) / 2 : r.out * 0.68);
    },
    nearest(x, y) {
      const r = Math.hypot(x - cx, y - cy);
      const series = rings.findIndex((_, i) => r <= ring(i).out && r >= ring(i).in);
      if (series < 0) return null;
      const turn = (Math.atan2(x - cx, cy - y) / (2 * Math.PI) + 1) % 1;
      const point = angles[series].findIndex((s) => turn >= s.from && turn < s.to);
      return point < 0 ? null : { series, point };
    },
  };
}

// ─── Along axes ───────────────────────────────────────

interface Drawn {
  index: number;
  kind: 'column' | 'line' | 'area' | 'scatter';
  secondary: boolean;
  options: ChartSeriesOptions | null | undefined;
  /** Where each bar or area starts and ends; for lines both ends are the value */
  from: ReadonlyArray<number>;
  to: ReadonlyArray<number | null>;
}

/** Stack the series of a kind on an axis: each on the ones before it, below 0 apart from above. */
function stack(data: ChartData, list: number[], percent: boolean, apart: boolean): Map<number, { from: number[]; to: Array<number | null> }> {
  const count = data.categories.length;
  const up = new Array<number>(count).fill(0);
  const down = new Array<number>(count).fill(0);
  const total = new Array<number>(count).fill(0);
  if (percent) for (const s of list) data.series[s].values.forEach((v, i) => (total[i] += Math.abs(v ?? 0)));
  const out = new Map<number, { from: number[]; to: Array<number | null> }>();
  for (const s of list) {
    const from: number[] = [];
    const to: Array<number | null> = [];
    for (let i = 0; i < count; i++) {
      const v = data.series[s].values[i] ?? null;
      const size = percent ? (total[i] > 0 ? (v ?? 0) / total[i] : 0) : (v ?? 0);
      const side = apart && size < 0 ? down : up;
      from.push(side[i]);
      side[i] += size;
      // A gap in a stacked area would tear it: it is 0 there
      to.push(v === null && apart ? null : side[i]);
    }
    out.set(s, { from, to });
  }
  return out;
}

function cartesian(data: ChartData, options: ChartOptions, width: number, height: number, locale: LocaleDefinition | null): ChartGeometry {
  const scatter = options.type === 'scatter';
  const flat = options.type === 'bar';
  const count = data.categories.length;
  const percent = options.stacking === 'percent' && !scatter;
  const stacked = options.stacking !== undefined && !scatter;

  // What is drawn how, on which axis
  const kinds = data.series.map((_, i) => (scatter ? 'scatter' : seriesKind(options, i, data.series.length)));
  const secondary = (i: number) => options.type === 'combo' && options.series?.[i]?.axis === 'secondary';
  const stacks = new Map<number, { from: number[]; to: Array<number | null> }>();
  if (stacked) {
    for (const kind of ['column', 'area', 'line'] as const) {
      if (kind === 'line' && options.type !== 'line') continue;
      for (const second of [false, true]) {
        const list = kinds.flatMap((k, i) => (k === kind && secondary(i) === second ? [i] : []));
        for (const [i, s] of stack(data, list, percent, kind === 'column')) stacks.set(i, s);
      }
    }
  }
  const drawn: Drawn[] = data.series.map((s, i) => {
    const own = stacks.get(i);
    const to = own ? own.to : s.values;
    const from = own && kinds[i] !== 'line' ? own.from : new Array<number>(count).fill(0);
    return { index: i, kind: kinds[i], secondary: secondary(i), options: options.series?.[i], from, to };
  });

  // Scales
  const axisFor = (list: Drawn[], axis: { min?: number; max?: number } | undefined, room: number): Scale => {
    let low = Infinity;
    let high = -Infinity;
    for (const s of list) {
      for (const v of s.to) if (v !== null) [low, high] = [Math.min(low, v), Math.max(high, v)];
      if (s.kind !== 'line' && s.kind !== 'scatter') for (const v of s.from) [low, high] = [Math.min(low, v), Math.max(high, v)];
    }
    const zero = list.some((s) => s.kind === 'column' || s.kind === 'area');
    return valueScale(low, high, { ...axis, zero, count: Math.max(2, Math.min(8, Math.floor(room / 44))) });
  };
  const left = drawn.filter((s) => !s.secondary);
  const right = drawn.filter((s) => s.secondary);
  const titles = { category: options.axes?.category?.title, value: options.axes?.value?.title, second: options.axes?.secondary?.title };
  const under = ROW + 4 + (flat ? (titles.value ? ROW : 0) : titles.category ? ROW : 0);
  const main = axisFor(left.length > 0 ? left : right, options.axes?.value, flat ? width * 0.7 : height - under);
  const second = right.length > 0 && left.length > 0 ? axisFor(right, options.axes?.secondary, height - under) : null;
  const formatOf = (list: Drawn[]) => (percent ? { type: 'percent' as const, decimals: 0 } : data.series[list[0]?.index]?.format);
  const mainTexts = tickTexts(main, formatOf(left.length > 0 ? left : right), locale);
  const secondTexts = second ? tickTexts(second, formatOf(right), locale) : [];
  const widest = (texts: readonly string[]) => texts.reduce((w, t) => Math.max(w, textWidth(t, FONT)), 0);

  // Names at the ends of up to four lines, when they don't run into each other
  const names = data.series.map((_, i) => seriesName(data, options, i));
  const last = Math.max(0, count - 1);
  const nameable =
    (options.legend ?? 'auto') === 'auto' && !second && data.series.length > 1 && data.series.length <= 4 && kinds.every((k) => k === 'line' || (k === 'area' && !stacked)) && drawn.every((s) => (s.to[last] ?? null) !== null);
  const nameWidth = nameable ? Math.min(width * 0.28, widest(names) * 1.08) : 0;

  const top = 10;
  const bottom = height - under;
  const categoryWidth = flat ? Math.min(width * 0.35, widest(data.categories.slice(0, 200))) : 0;
  const plot = {
    left: (flat ? categoryWidth : widest(mainTexts)) + 8 + ((flat ? titles.category : titles.value) ? ROW : 0),
    top,
    right: width - Math.max(10, second ? widest(secondTexts) + 8 + (titles.second ? ROW : 0) : 0, flat ? textWidth(mainTexts[mainTexts.length - 1] ?? '') / 2 + 2 : 0),
    bottom: Math.max(top + 10, bottom),
  };
  plot.right = Math.max(plot.left + 10, plot.right);

  let xs: ReadonlyArray<number | null> = [];
  let xScale: Scale | null = null;
  if (scatter) {
    xs = data.x ?? data.categories.map((_, i) => i + 1);
    let low = Infinity;
    let high = -Infinity;
    for (const v of xs) if (v !== null) [low, high] = [Math.min(low, v), Math.max(high, v)];
    xScale = valueScale(low, high, { ...options.axes?.category, count: Math.max(2, Math.min(10, Math.floor((plot.right - plot.left) / 80))) });
    // Half of the last number is beyond the end of the axis
    const over = textWidth(tickTexts(xScale, data.xFormat, locale).pop() ?? '') / 2 + 2 - (width - plot.right);
    if (over > 0) plot.right = Math.max(plot.left + 10, plot.right - over);
  }

  const build = (labelsAtEnds: boolean) => {
    const area = { ...plot, right: labelsAtEnds ? Math.max(plot.left + 10, plot.right - nameWidth - 8) : plot.right };
    const [start, long] = flat ? [area.top, area.bottom - area.top] : [area.left, area.right - area.left];
    const band = long / Math.max(1, count);
    const along = (i: number) => (xScale ? area.left + xScale.at(xs[i] ?? 0) * long : start + (i + 0.5) * band);
    const across = (scale: Scale, v: number) => {
      const share = Math.max(0, Math.min(1, scale.at(v)));
      return flat ? area.left + share * (area.right - area.left) : area.bottom - share * (area.bottom - area.top);
    };
    const place = (a: number, b: number): Point => (flat ? { x: b, y: a } : { x: a, y: b });
    return { area, band, along, across, place };
  };
  let frame = build(nameable);
  const ends = nameable ? drawn.map((s) => ({ s, y: frame.across(main, s.to[last]!) })).sort((a, b) => a.y - b.y) : [];
  const named = nameable && ends.every((e, i) => i === 0 || e.y - ends[i - 1].y >= 14);
  if (nameable && !named) frame = build(false);
  const { area, band, along, across, place } = frame;
  const scaleOf = (s: Drawn) => (s.secondary && second ? second : main);

  // Bars side by side: one place per series, or per stack
  const columns = drawn.filter((s) => s.kind === 'column');
  const slots = stacked ? 1 : columns.length;
  const barSize = Math.min(MAX_BAR, Math.max(0.5, (band * 0.76) / Math.max(1, slots)));
  const gap = barSize > 6 ? 1 : 0;
  const barAt = (s: Drawn, i: number) => along(i) + ((stacked ? 0 : columns.indexOf(s)) - (slots - 1) / 2) * barSize;

  const marks: ChartMark[] = [];
  const thin = count > THIN_ABOVE;
  const inside = (scale: Scale, v: number) => v >= scale.min && v <= scale.max;

  const bar = (s: Drawn, i: number): string => {
    const scale = scaleOf(s);
    const a = across(scale, s.from[i]);
    const b = across(scale, s.to[i]!);
    if (Math.abs(a - b) < 0.01) return '';
    const c = barAt(s, i);
    const half = Math.max(0.25, barSize / 2 - gap);
    // Rounded at the end, square where it starts; a little shorter within a stack, which leaves a gap
    const apart = stacked && Math.abs(a - b) > 4 ? Math.sign(b - a) : 0;
    const end = b - apart;
    const outermost = !stacked || !columns.some((o) => o.index > s.index && o.secondary === s.secondary && (o.to[i] ?? null) !== null && (o.to[i]! - o.from[i]) * (s.to[i]! - s.from[i]) > 0);
    const r = outermost ? Math.min(3, half, Math.abs(end - a)) : 0;
    const back = Math.sign(a - end) * r;
    return (
      M(place(c - half, a)) + L(place(c - half, end + back)) +
      (r > 0 ? `Q${n(place(c - half, end).x)} ${n(place(c - half, end).y)} ${n(place(c - half + r, end).x)} ${n(place(c - half + r, end).y)}` : '') +
      L(place(c + half - r, end)) +
      (r > 0 ? `Q${n(place(c + half, end).x)} ${n(place(c + half, end).y)} ${n(place(c + half, end + back).x)} ${n(place(c + half, end + back).y)}` : '') +
      L(place(c + half, a)) + 'Z'
    );
  };

  /** The runs of points without a gap, thinned to the first, lowest, highest and last of each pixel. */
  const runs = (s: Drawn): number[][] => {
    const out: number[][] = [];
    let run: number[] = [];
    let pixel: number[] = [];
    const flush = () => {
      if (pixel.length > 4) {
        let low = pixel[0];
        let high = pixel[0];
        for (const i of pixel) {
          if (s.to[i]! < s.to[low]!) low = i;
          if (s.to[i]! > s.to[high]!) high = i;
        }
        pixel = [...new Set([pixel[0], low, high, pixel[pixel.length - 1]])].sort((x, y) => x - y);
      }
      run.push(...pixel);
      pixel = [];
    };
    for (let i = 0; i <= count; i++) {
      if (i === count || (s.to[i] ?? null) === null) {
        flush();
        if (run.length > 0) out.push(run);
        run = [];
        continue;
      }
      if (thin && pixel.length > 0 && Math.floor(along(i)) !== Math.floor(along(pixel[0]))) flush();
      pixel.push(i);
      if (!thin) flush();
    }
    return out;
  };

  // Areas first, then bars, then lines over them
  for (const s of drawn) {
    if (s.kind !== 'area') continue;
    const scale = scaleOf(s);
    const d = runs(s)
      .map((run) => {
        const up = run.map((i, k) => (k ? L : M)(place(along(i), across(scale, s.to[i]!)))).join('');
        const back = [...run].reverse().map((i) => L(place(along(i), across(scale, s.from[i])))).join('');
        return `${up}${back}Z`;
      })
      .join('');
    marks.push({ kind: 'area', series: s.index, point: null, look: s.index, d });
  }
  for (const s of columns) {
    if (thin || count * columns.length > 5000) {
      // By the pixel: one line from the lowest to the highest bar there
      const scale = scaleOf(s);
      const reach = new Map<number, [number, number]>();
      for (let i = 0; i < count; i++) {
        if ((s.to[i] ?? null) === null) continue;
        const at = Math.floor(barAt(s, i));
        const [a, b] = [across(scale, s.from[i]), across(scale, s.to[i]!)];
        const was = reach.get(at) ?? [a, a];
        reach.set(at, [Math.min(was[0], a, b), Math.max(was[1], a, b)]);
      }
      const wide = Math.max(1, barSize) / 2;
      const d = [...reach].map(([at, [a, b]]) => M(place(at + 0.5 - wide, a)) + L(place(at + 0.5 + wide, a)) + L(place(at + 0.5 + wide, b)) + L(place(at + 0.5 - wide, b)) + 'Z').join('');
      marks.push({ kind: 'bar', series: s.index, point: null, look: s.index, d });
      continue;
    }
    for (let i = 0; i < count; i++) {
      if ((s.to[i] ?? null) === null) continue;
      const d = bar(s, i);
      if (d) marks.push({ kind: 'bar', series: s.index, point: i, look: s.index, d });
    }
  }
  for (const s of drawn) {
    if (s.kind === 'column') continue;
    const scale = scaleOf(s);
    const line = s.kind === 'scatter' ? [] : runs(s);
    const at = (i: number) => place(along(i), across(scale, s.to[i]!));
    if (line.length > 0) marks.push({ kind: 'line', series: s.index, point: null, look: s.index, d: line.map((run) => run.map((i, k) => (k ? L : M)(at(i))).join('')).join('') });
    // Markers where they don't become a band of their own; always for a point between two gaps
    const spaced = s.kind === 'scatter' || (s.kind === 'line' && band >= 14);
    const seen = new Set<string>();
    let d = '';
    const mark = (i: number) => {
      const p = at(i);
      if (s.kind === 'scatter' && ((xs[i] ?? null) === null || !inside(xScale!, xs[i]!))) return;
      if (!inside(scale, s.to[i]!)) return;
      if (thin) {
        const key = `${Math.round(p.x / 2)}:${Math.round(p.y / 2)}`;
        if (seen.has(key)) return;
        seen.add(key);
      }
      d += markerPath(p, s.index, s.kind === 'scatter' && thin ? 2.5 : 4);
    };
    if (spaced) for (let i = 0; i < count; i++) (s.to[i] ?? null) !== null && mark(i);
    else for (const run of line) if (run.length === 1) mark(run[0]);
    if (d) marks.push({ kind: 'marker', series: s.index, point: null, look: s.index, d });
  }
  for (const s of drawn) {
    if (!s.options?.trendline || stacked) continue;
    const scale = scaleOf(s);
    const x = scatter ? xs : data.categories.map((_, i) => i);
    const trend = trendOf(x, s.to);
    if (!trend || count === 0) continue;
    const known = x.flatMap((v, i) => (v !== null && (s.to[i] ?? null) !== null ? [v] : []));
    const end = (v: number) => place(xScale ? area.left + xScale.at(v) * (area.right - area.left) : along(v), across(scale, trend.intercept + trend.slope * v));
    let [lo, hi] = [Infinity, -Infinity];
    for (const v of known) [lo, hi] = [Math.min(lo, v), Math.max(hi, v)];
    marks.push({ kind: 'trend', series: s.index, point: null, look: s.index, d: M(end(lo)) + L(end(hi)) });
  }

  // Axes
  const texts: ChartText[] = [];
  let grid = '';
  main.ticks.forEach((t, i) => {
    const at = across(main, t);
    grid += flat ? `M${n(at)} ${n(area.top)}V${n(area.bottom)}` : `M${n(area.left)} ${n(at)}H${n(area.right)}`;
    if (!flat) texts.push({ kind: 'tick', anchor: 'end', x: area.left - 6, y: at + 4, text: mainTexts[i] });
    else if (i === 0 || across(main, t) - across(main, main.ticks[0]) > 0) texts.push({ kind: 'tick', anchor: 'middle', x: at, y: area.bottom + 15, text: mainTexts[i] });
  });
  second?.ticks.forEach((t, i) => texts.push({ kind: 'tick', anchor: 'start', x: area.right + 6, y: across(second, t) + 4, text: secondTexts[i] }));
  const zero = across(main, Math.max(main.min, Math.min(main.max, 0)));
  const base = scatter
    ? `M${n(area.left)} ${n(area.top)}V${n(area.bottom)}H${n(area.right)}`
    : flat
      ? `M${n(zero)} ${n(area.top)}V${n(area.bottom)}`
      : `M${n(area.left)} ${n(zero)}H${n(area.right)}`;
  if (xScale) {
    const shown = tickTexts(xScale, data.xFormat, locale);
    let after = -Infinity;
    xScale.ticks.forEach((t, i) => {
      const x = area.left + xScale!.at(t) * (area.right - area.left);
      const half = textWidth(shown[i]) / 2;
      if (x - half < after + 6) return;
      after = x + half;
      texts.push({ kind: 'tick', anchor: 'middle', x, y: area.bottom + 15, text: shown[i] });
    });
  } else if (flat) {
    const step = Math.max(1, Math.ceil(14 / band));
    for (let i = 0; i < count; i += step) {
      texts.push({ kind: 'tick', anchor: 'end', x: area.left - 6, y: along(i) + 4, text: fitText(data.categories[i], categoryWidth) });
    }
  } else {
    const wide = widest(data.categories.slice(0, 200));
    // Few long names are cut to their place; many labels are thinned out
    const step = band >= 44 ? 1 : Math.max(1, Math.ceil((Math.min(wide, 120) + 8) / band));
    for (let i = 0; i < count; i += step) {
      const text = fitText(data.categories[i], Math.min(band * step - 6, 2 * Math.min(along(i) - 2, width - along(i) - 2)));
      if (text !== '…') texts.push({ kind: 'tick', anchor: 'middle', x: along(i), y: area.bottom + 15, text });
    }
  }
  const sideTitle = flat ? titles.category : titles.value;
  const underTitle = flat ? titles.value : titles.category;
  if (sideTitle) texts.push({ kind: 'title', anchor: 'middle', turned: true, x: 12, y: (area.top + area.bottom) / 2, text: fitText(sideTitle, area.bottom - area.top) });
  if (underTitle) texts.push({ kind: 'title', anchor: 'middle', x: (area.left + area.right) / 2, y: height - 5, text: fitText(underTitle, area.right - area.left) });
  if (second && titles.second) texts.push({ kind: 'title', anchor: 'middle', turned: true, x: width - 4, y: (area.top + area.bottom) / 2, text: fitText(titles.second, area.bottom - area.top) });
  if (named) for (const { s, y } of ends) texts.push({ kind: 'name', anchor: 'start', x: area.right - Math.min(band / 2, 40) + 10, y: y + 4, text: fitText(names[s.index], nameWidth + Math.min(band / 2, 40)) });

  const locate = (series: number, point: number): Point | null => {
    const s = drawn[series];
    const v = s?.to[point] ?? null;
    if (!s || v === null || data.series[series].values[point] === null) return null;
    if (scatter && (xs[point] ?? null) === null) return null;
    return place(s.kind === 'column' ? barAt(s, point) : along(point), across(scaleOf(s), v));
  };

  // Values beside the points, as many as fit
  if (options.dataLabels) {
    const boxes: Array<{ l: number; r: number; t: number; b: number }> = [];
    let tried = 0;
    for (const s of drawn) {
      for (let i = 0; i < count && tried < 2000; i++) {
        const p = locate(s.index, i);
        if (!p) continue;
        tried++;
        const v = data.series[s.index].values[i]!;
        const text = percent ? valueText(s.to[i]! - s.from[i], { type: 'percent', decimals: 0 }, locale) : valueText(v, data.series[s.index].format, locale);
        const w = textWidth(text);
        const inBar = stacked && s.kind === 'column';
        const start = inBar ? across(scaleOf(s), s.from[i]) : 0;
        if (inBar && Math.abs(start - (flat ? p.x : p.y)) < (flat ? w + 4 : 14)) continue;
        const below = v < 0 && s.kind === 'column';
        const at: Point = inBar
          ? flat ? { x: (start + p.x) / 2, y: p.y + 4 } : { x: p.x, y: (start + p.y) / 2 + 4 }
          : flat ? { x: p.x + (below ? -1 : 1) * (w / 2 + 5), y: p.y + 4 } : { x: p.x, y: below ? p.y + 14 : p.y - (s.kind === 'column' ? 5 : 9) };
        const box = { l: at.x - w / 2, r: at.x + w / 2, t: at.y - 11, b: at.y + 2 };
        if (box.l < 0 || box.r > width || box.t < 0 || box.b > area.bottom + 1) continue;
        if (boxes.some((o) => o.l < box.r + 2 && box.l < o.r + 2 && o.t < box.b && box.t < o.b)) continue;
        boxes.push(box);
        texts.push({ kind: 'label', anchor: 'middle', x: at.x, y: at.y, text });
      }
    }
  }

  const wanted = options.legend ?? 'auto';
  const showLegend = wanted !== 'none' && !named && (wanted !== 'auto' || data.series.length > 1);
  return {
    width,
    height,
    plot: area,
    marks,
    texts,
    grid,
    base,
    legend: showLegend
      ? drawn.map((s) => ({ look: s.index, name: names[s.index], kind: s.kind === 'scatter' ? ('marker' as const) : s.kind === 'column' ? ('bar' as const) : s.kind }))
      : [],
    series: drawn.map((s) => s.index),
    byCategory: !scatter,
    locate,
    nearest(x, y) {
      if (x < area.left - 6 || x > area.right + 6 || y < area.top - 6 || y > area.bottom + 6 || count === 0) return null;
      let best: { series: number; point: number } | null = null;
      let distance = Infinity;
      const consider = (series: number, point: number, px: number, py: number) => {
        const p = locate(series, point);
        if (!p) return;
        const d = Math.hypot((p.x - x) * px, (p.y - y) * py);
        if (d < distance) [best, distance] = [{ series, point }, d];
      };
      if (scatter) {
        for (const s of drawn) for (let i = 0; i < count; i++) consider(s.index, i, 1, 1);
        return distance <= 24 ? best : null;
      }
      const at = Math.max(0, Math.min(count - 1, Math.floor(((flat ? y - area.top : x - area.left) / (flat ? area.bottom - area.top : area.right - area.left)) * count)));
      for (const s of drawn) consider(s.index, at, flat ? 0.05 : 1, flat ? 1 : 0.05);
      const bars = best;
      // Over a group of bars the bar beneath counts; between lines the nearer one
      if (columns.length > 0 && !stacked && bars) return bars;
      best = null;
      distance = Infinity;
      for (const s of drawn) consider(s.index, at, 1, 1);
      return best;
    },
  };
}
