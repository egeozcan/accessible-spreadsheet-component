/** Charts, `xl/charts/chart1.xml`, both ways: the eight types of the grid; others become the nearest of them. */
import { MAX_CHART_SERIES } from '../charts/chart.js';
import { type ChartOptions, isRound, seriesKind } from '../charts/geometry.js';
import { SERIES_COLORS } from '../charts/palette.js';
import { type ChartCells, type SourcedChart, sourceChart } from '../charts/source.js';
import type { ChartAxis, ChartSeriesOptions, ChartType, NumberFormatOptions, SheetChart } from '../types.js';
import { type ChartPlaces, type SeriesPlaces, type SeriesValues, placesOf, sourceFields } from './chart-sources.js';
import { cssToHex } from './colors.js';
import { formatCodeOf } from './number-formats.js';
import { NS } from './package.js';
import type { SheetReading } from './reading.js';
import { readReference, referenceText } from './references.js';
import type { SheetWriting } from './writing.js';
import { type AttributeValues, type XmlNode, attributes, boolAttr, child, children, decodeXString, descend, element, encodeXString, escapeText, indexAttr, numberAttr } from './xml.js';

/** A chart without its place and id. */
export type ChartContent = Omit<SheetChart, 'id' | 'anchor' | 'alt'>;

const MAX_TITLE = 255;
/** Numbers a chart may bring along when it doesn't refer to cells that can be read */
const MAX_LITERALS = 500;

// ─── Reading ────────────────────────────────────────────

const own = <T>(table: Readonly<Record<string, T>>, key: string): T | undefined => (Object.prototype.hasOwnProperty.call(table, key) ? table[key] : undefined);

/** The elements that draw series; `exact` when we draw the same. */
const KINDS: Readonly<Record<string, { type: ChartType; exact?: true }>> = {
  barChart: { type: 'column', exact: true },
  bar3DChart: { type: 'column' },
  lineChart: { type: 'line', exact: true },
  line3DChart: { type: 'line' },
  stockChart: { type: 'line' },
  radarChart: { type: 'line' },
  areaChart: { type: 'area', exact: true },
  area3DChart: { type: 'area' },
  pieChart: { type: 'pie', exact: true },
  pie3DChart: { type: 'pie' },
  ofPieChart: { type: 'pie' },
  doughnutChart: { type: 'doughnut', exact: true },
  scatterChart: { type: 'scatter', exact: true },
  bubbleChart: { type: 'scatter' },
};
/** What a chart can have that isn't here: it is drawn without */
const LEFT_OUT = new Set([
  'errBars', 'upDownBars', 'hiLowLines', 'dropLines', 'serLines', 'dTable', 'legendEntry', 'logBase', 'dispUnits', 'majorUnit', 'minorUnit', 'explosion', 'pattFill', 'gradFill', 'blipFill',
  'minorGridlines', 'userShapes', 'pivotSource', 'overlay',
]);
const LEGENDS: Readonly<Record<string, SheetChart['legend']>> = { t: 'top', r: 'right', b: 'bottom' };

const val = (node: XmlNode | undefined): string | undefined => node?.attrs.val;
/** `<c:x/>` alone means yes */
const flag = (node: XmlNode | undefined): boolean => node !== undefined && boolAttr(node.attrs.val, true);

interface Drawing {
  element: XmlNode;
  type: ChartType;
  /** The axis of its values */
  axis: string | undefined;
}

class ChartReader {
  private _simplified = false;

  constructor(
    private readonly _sheet: SheetReading,
    private readonly _chart: XmlNode
  ) {}

  read(): { chart: ChartContent; simplified: boolean } | null {
    const plot = child(this._chart, 'plotArea');
    const drawings = (plot?.children ?? []).flatMap((element): Drawing[] => {
      const kind = own(KINDS, element.name);
      if (!kind) return [];
      if (!kind.exact) this._simplified = true;
      const flat = kind.type === 'column' && val(child(element, 'barDir')) === 'bar';
      return [{ element, type: flat ? 'bar' : kind.type, axis: val(children(element, 'axId')[1]) }];
    });
    if (!plot || drawings.length === 0) return null;
    this._check(this._chart);
    const type = this._type(drawings);
    const main = drawings[0].axis;
    const entries = drawings
      .flatMap((drawing) => children(drawing.element, 'ser').map((node) => ({ node, drawing })))
      .sort((a, b) => (indexAttr(val(child(a.node, 'order'))) ?? 0) - (indexAttr(val(child(b.node, 'order'))) ?? 0));
    if (entries.length > MAX_CHART_SERIES) this._simplified = true;
    const kept = entries.slice(0, MAX_CHART_SERIES);
    const series: SeriesPlaces[] = [];
    const options: Array<ChartSeriesOptions | null> = [];
    for (const { node, drawing } of kept) {
      const values = this._values(child(node, type === 'scatter' ? 'yVal' : 'val'));
      if (!values) return null;
      const { name, given } = this._name(child(node, 'tx'));
      series.push({ name, values });
      const out: ChartSeriesOptions = {};
      if (given) out.name = given;
      if (type === 'combo') {
        out.type = drawing.type === 'line' || drawing.type === 'area' ? drawing.type : 'column';
        if (drawing.axis !== main) out.axis = 'secondary';
      }
      const color = this._color(node, isRound(type));
      if (color) out.color = color;
      if (this._trendline(node, type)) out.trendline = true;
      options.push(Object.keys(out).length > 0 ? out : null);
    }
    const places: ChartPlaces = { categories: this._categories(kept[0]?.node, type), series };
    let shown = type;
    if (type === 'scatter' && places.categories === null && series.length > 1) {
      // Without positions, points are at 1, 2, 3, …: as on a line
      shown = 'line';
      this._simplified = true;
    }
    const source = sourceFields(places, shown === 'scatter');
    if (!source || source.source.length > this._sheet.book.limits.formulaLength) return null;
    // A name in a cell of the source needs no option; one that isn't is part of a formula
    const isFormula = /^=(?:IFNA|HSTACK)\(/.test(source.source);
    if (isFormula) for (const o of options) if (o) delete o.name;
    const named = options.map((o) => (o && Object.keys(o).length > 0 ? o : null));

    const chart: ChartContent = { type: shown, ...source, legend: this._legend(), dataLabels: this._labels(drawings) };
    const stacking = this._stacking(drawings, type);
    if (stacking) chart.stacking = stacking;
    const title = this._title(child(this._chart, 'title'));
    if (title) chart.title = title;
    const axes = this._axes(plot, drawings, type);
    if (Object.keys(axes).length > 0) chart.axes = axes;
    if (named.some((o) => o !== null)) chart.series = named;
    return { chart, simplified: this._simplified };
  }

  private _type(drawings: readonly Drawing[]): ChartType {
    const { type } = drawings[0];
    const types = new Set(drawings.map((d) => d.type));
    const several = new Set(drawings.map((d) => d.axis)).size > 1;
    if (types.size === 1 && !several) return type;
    const mixes = [...types].every((t) => t === 'column' || t === 'line' || t === 'area');
    if (mixes) return 'combo';
    this._simplified = true;
    return [...types].some((t) => t === 'scatter' || isRound(t)) ? type : 'combo';
  }

  /** Notice what is left out, wherever in the chart it is. */
  private _check(node: XmlNode): void {
    for (const c of node.children) {
      if (c.name === 'extLst' || c.name === 'AlternateContent') continue;
      if (LEFT_OUT.has(c.name) && boolAttr(val(c), true)) this._simplified = true;
      if (c.name === 'smooth' && flag(c)) this._simplified = true;
      this._check(c);
    }
  }

  private _numbers(cache: XmlNode | undefined): Array<number | null> | null {
    const count = indexAttr(val(child(cache, 'ptCount'))) ?? 0;
    if (count === 0 || count > MAX_LITERALS) return null;
    const out = new Array<number | null>(count).fill(null);
    for (const pt of children(cache, 'pt')) {
      const at = indexAttr(pt.attrs.idx);
      if (at !== undefined && at < count) out[at] = numberAttr(child(pt, 'v')?.text) ?? null;
    }
    return out;
  }

  private _values(node: XmlNode | undefined): SeriesValues | null {
    const ref = child(node, 'numRef');
    const range = readReference(this._sheet, child(ref, 'f')?.text);
    if (range) return range;
    this._simplified = true;
    return this._numbers(child(ref, 'numCache') ?? child(node, 'numLit'));
  }

  private _name(tx: XmlNode | undefined): { name: SeriesPlaces['name']; given?: string } {
    const ref = child(tx, 'strRef');
    const range = readReference(this._sheet, child(ref, 'f')?.text);
    if (range && range.start.row === range.end.row && range.start.col === range.end.col) return { name: range };
    const text = (child(tx, 'v')?.text ?? children(child(ref, 'strCache'), 'pt').map((pt) => child(pt, 'v')?.text ?? '').join(' ')).trim();
    if (ref && text) this._simplified = true;
    const given = decodeXString(text).slice(0, MAX_TITLE);
    return given ? { name: given, given } : { name: null };
  }

  private _categories(series: XmlNode | undefined, type: ChartType): ChartPlaces['categories'] {
    const node = child(series, type === 'scatter' ? 'xVal' : 'cat');
    if (!node) return null;
    const ref = child(node, 'numRef') ?? child(node, 'strRef') ?? child(node, 'multiLvlStrRef');
    const range = readReference(this._sheet, child(ref, 'f')?.text);
    if (range && (range.start.row === range.end.row || range.start.col === range.end.col)) return range;
    this._simplified = true;
    if (range) {
      // Several levels: the innermost, which is told apart from the others by which way the values go
      const values = readReference(this._sheet, descend(series, 'val', 'numRef', 'f')?.text);
      return values && values.start.row === values.end.row && values.start.col !== values.end.col
        ? { ...range, start: { row: range.end.row, col: range.start.col } }
        : { ...range, start: { row: range.start.row, col: range.end.col } };
    }
    if (type === 'scatter') return null;
    const cache = child(ref, 'strCache') ?? child(ref, 'numCache') ?? child(node, 'strLit') ?? child(node, 'numLit') ?? child(child(ref, 'multiLvlStrCache'), 'lvl');
    const points = children(cache, 'pt');
    if (points.length === 0 || points.length > MAX_LITERALS) return null;
    const out: string[] = [];
    for (const pt of points) {
      const at = indexAttr(pt.attrs.idx);
      if (at !== undefined && at < MAX_LITERALS) out[at] = decodeXString(child(pt, 'v')?.text ?? '');
    }
    return Array.from(out, (t) => t ?? '');
  }

  /** The colour given to a series; none when it is the one it would have anyway, here or in Excel. */
  private _color(node: XmlNode, round: boolean): string | undefined {
    const { styles } = this._sheet.book;
    const index = indexAttr(val(child(node, 'idx'))) ?? 0;
    const isUsual = (hex: string, at: number) => hex === styles.theme(4 + (at % 6)) || `#${hex}` === SERIES_COLORS[at % SERIES_COLORS.length];
    const points = children(node, 'dPt');
    for (const point of points) {
      const hex = styles.drawing(descend(point, 'spPr', 'solidFill'));
      if (hex && !(round && isUsual(hex, indexAttr(val(child(point, 'idx'))) ?? 0))) this._simplified = true;
    }
    if (round) return undefined;
    const look = child(node, 'spPr');
    const hex = styles.drawing(child(look, 'solidFill') ?? descend(look, 'ln', 'solidFill') ?? descend(node, 'marker', 'spPr', 'solidFill'));
    return hex && !isUsual(hex, index) ? `#${hex}` : undefined;
  }

  private _trendline(node: XmlNode, type: ChartType): boolean {
    const [line, ...more] = children(node, 'trendline');
    if (!line) return false;
    const linear = val(child(line, 'trendlineType')) === 'linear' && !isRound(type);
    if (!linear || more.length > 0 || flag(child(line, 'dispRSqr')) || flag(child(line, 'dispEq')) || child(line, 'forward') || child(line, 'backward')) this._simplified = true;
    return linear;
  }

  private _title(node: XmlNode | undefined): string {
    const rich = descend(node, 'tx', 'rich');
    if (rich) {
      const paragraphs = children(rich, 'p').map((p) => p.children.map((r) => (r.name === 'br' ? ' ' : (child(r, 't')?.text ?? ''))).join(''));
      return paragraphs.join(' ').trim().slice(0, MAX_TITLE);
    }
    const cache = descend(node, 'tx', 'strRef', 'strCache');
    if (descend(node, 'tx', 'strRef')) this._simplified = true;
    return decodeXString(children(cache, 'pt').map((pt) => child(pt, 'v')?.text ?? '').join(' ')).trim().slice(0, MAX_TITLE);
  }

  private _legend(): SheetChart['legend'] {
    const legend = child(this._chart, 'legend');
    if (!legend) return 'none';
    const place = own(LEGENDS, val(child(legend, 'legendPos')) ?? 'r');
    if (!place) this._simplified = true;
    return place ?? 'right';
  }

  private _labels(drawings: readonly Drawing[]): boolean {
    const shown = (node: XmlNode | undefined) => {
      const labels = child(node, 'dLbls');
      if (!labels || flag(child(labels, 'delete'))) return false;
      return ['showVal', 'showPercent', 'showCatName', 'showSerName'].some((what) => flag(child(labels, what)));
    };
    const all = drawings.flatMap((d) => (shown(d.element) ? [true] : children(d.element, 'ser').map(shown)));
    const some = all.includes(true);
    if (some && all.includes(false)) this._simplified = true;
    return some;
  }

  private _stacking(drawings: readonly Drawing[], type: ChartType): SheetChart['stacking'] {
    if (type === 'scatter' || isRound(type)) return undefined;
    const of = (d: Drawing) => ({ stacked: 'stacked', percentStacked: 'percent' })[val(child(d.element, 'grouping')) ?? ''] as SheetChart['stacking'];
    // Lines among columns are never on top of each other here
    const [first, ...others] = drawings.filter((d) => type !== 'combo' || d.type !== 'line').map(of);
    if (others.some((o) => o !== first) || (type === 'combo' && drawings.some((d) => d.type === 'line' && of(d)))) this._simplified = true;
    return first;
  }

  private _axes(plot: XmlNode, drawings: readonly Drawing[], type: ChartType): NonNullable<SheetChart['axes']> {
    if (isRound(type)) return {};
    const find = (id: string | undefined) => (id === undefined ? undefined : plot.children.find((c) => /Ax$/.test(c.name) && val(child(c, 'axId')) === id));
    const read = (axis: XmlNode | undefined, scaled: boolean, flips: boolean): ChartAxis | undefined => {
      if (!axis) return undefined;
      const scaling = child(axis, 'scaling');
      if (flag(child(axis, 'delete')) || (!flips && val(child(scaling, 'orientation')) === 'maxMin')) this._simplified = true;
      const out: ChartAxis = {};
      const title = this._title(child(axis, 'title'));
      if (title) out.title = title;
      const min = numberAttr(val(child(scaling, 'min')));
      const max = numberAttr(val(child(scaling, 'max')));
      if (min !== undefined || max !== undefined) {
        if (!scaled || (min !== undefined && max !== undefined && min >= max)) this._simplified = true;
        else {
          if (min !== undefined) out.min = min;
          if (max !== undefined) out.max = max;
        }
      }
      return Object.keys(out).length > 0 ? out : undefined;
    };
    const main = drawings[0];
    const second = type === 'combo' ? drawings.find((d) => d.axis !== main.axis) : undefined;
    const category = read(find(val(child(main.element, 'axId'))), type === 'scatter', main.type === 'bar');
    const value = read(find(main.axis), true, false);
    const secondary = second && read(find(second.axis), true, false);
    return { ...(category ? { category } : {}), ...(value ? { value } : {}), ...(secondary ? { secondary } : {}) };
  }
}

/** The content of a chart part; null when nothing of it can be drawn here. */
export function readChart(root: XmlNode, sheet: SheetReading): { chart: ChartContent; simplified: boolean } | null {
  const chart = child(root, 'chart');
  return root.name === 'chartSpace' && chart ? new ChartReader(sheet, chart).read() : null;
}

// ─── Writing ────────────────────────────────────────────

const c = (name: string, value: string | number | boolean) => element(`c:${name}`, { val: value });
const v = (text: string) => `<c:v>${escapeText(encodeXString(text))}</c:v>`;
const f = (ref: string) => `<c:f>${escapeText(encodeXString(ref))}</c:f>`;
const fill = (hex: string) => `<a:solidFill><a:srgbClr val="${hex.toUpperCase()}"/></a:solidFill>`;
const DASHES = ['', 'dash', 'sysDot', 'dashDot', 'lgDash', 'sysDash', 'lgDashDotDot', 'lgDashDot'];
const MARKERS = ['circle', 'square', 'diamond', 'triangle', 'x', 'star', 'plus', 'dash'];
/** Slices that get their colour one by one; more can't be told apart by it anyway */
const COLORED_SLICES = 64;

function richTitle(title: string, size: number): string {
  const text = `<a:r><a:rPr lang="en-US" sz="${size}" b="0"/><a:t>${escapeText(title)}</a:t></a:r>`;
  return `<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="${size}" b="0"/></a:pPr>${text}</a:p></c:rich></c:tx>${c('overlay', false)}</c:title>`;
}

/** A series, a list of names or of positions as the file has it: where it is, and what is there. */
interface Written {
  ref: string | null;
  points: ReadonlyArray<string | number | null>;
}

function pointsXml(points: Written['points'], first = c('ptCount', points.length)): string {
  const out = [first];
  points.forEach((p, i) => {
    if (p !== null && p !== '') out.push(`<c:pt idx="${i}">${v(String(p))}</c:pt>`);
  });
  return out.join('');
}

function numbersXml({ ref, points }: Written, format: NumberFormatOptions | null | undefined): string {
  const code = `<c:formatCode>${escapeText(format ? formatCodeOf(format) : 'General')}</c:formatCode>${c('ptCount', points.length)}`;
  return ref === null ? `<c:numLit>${pointsXml(points, code)}</c:numLit>` : `<c:numRef>${f(ref)}<c:numCache>${pointsXml(points, code)}</c:numCache></c:numRef>`;
}

function textsXml({ ref, points }: Written): string {
  return ref === null ? `<c:strLit>${pointsXml(points)}</c:strLit>` : `<c:strRef>${f(ref)}<c:strCache>${pointsXml(points)}</c:strCache></c:strRef>`;
}

interface Refs {
  categories: string | null;
  /** The categories in each of several columns, the innermost first */
  levels?: string[][];
  names: Array<string | null>;
  values: Array<string | null>;
}

function categoriesXml({ categories, levels }: Refs, points: readonly string[]): string {
  if (categories === null || !levels) return textsXml({ ref: categories, points });
  const cache = levels.map((texts) => `<c:lvl>${pointsXml(texts, '')}</c:lvl>`).join('');
  return `<c:multiLvlStrRef>${f(categories)}<c:multiLvlStrCache>${c('ptCount', points.length)}${cache}</c:multiLvlStrCache></c:multiLvlStrRef>`;
}

/** The lines of a range a chart's points are on, without the rows between them that are totals. */
function linesOf(at: readonly number[]): Array<[number, number]> {
  const out: Array<[number, number]> = [];
  for (const i of at) {
    const last = out[out.length - 1];
    if (last && last[1] === i - 1) last[1] = i;
    else out.push([i, i]);
  }
  return out;
}

/** What the series of a chart refer to in its source; nulls where that is computed. */
function refsOf(chart: SheetChart, read: SourcedChart, cells: ChartCells): Refs {
  const { data } = read;
  const count = data.series.length;
  const none: Refs = { categories: null, names: new Array<null>(count).fill(null), values: new Array<null>(count).fill(null) };
  const places = placesOf(chart, chart.type === 'scatter');
  if (places && places.series.length === count) {
    const text = (at: ChartPlaces['categories'] | SeriesValues | SeriesPlaces['name']) => (at && typeof at === 'object' && 'start' in at ? referenceText(at) : null);
    return { categories: text(places.categories), names: places.series.map((s) => text(s.name)), values: places.series.map((s) => text(s.values)) };
  }
  const first = read.cellOf(0, 0);
  const source = cells.referenceOf(chart.source);
  if (!first || !source || data.categories.length === 0) return none;
  const next = read.cellOf(0, 1) ?? read.cellOf(1, 0);
  const across = next ? (read.cellOf(0, 1) ? next.col !== first.col : next.row !== first.row) : chart.seriesIn === 'rows';
  const [along, over] = across ? (['col', 'row'] as const) : (['row', 'col'] as const);
  const lines = linesOf(data.categories.map((_, p) => read.cellOf(0, p)![along]));
  const line = (from: number, to = from) => {
    const parts = lines.map(([a, b]) => referenceText({ sheet: first.sheet, start: across ? { row: from, col: a } : { row: a, col: from }, end: across ? { row: to, col: b } : { row: b, col: to } }));
    return parts.length === 1 ? parts[0] : `(${parts.join(',')})`;
  };
  const at = data.series.map((_, s) => read.cellOf(s, 0)![over]);
  const layout = cells.layout(source.sheet, source.start.row, source.start.col);
  const heading = lines[0][0] - 1;
  const names = at.map((position, s) => {
    if (layout || heading < 0 || data.series[s].name === '') return null;
    const cell = across ? { row: position, col: heading } : { row: heading, col: position };
    return cells.text(first.sheet, cell.row, cell.col) === data.series[s].name ? referenceText({ sheet: first.sheet, start: cell, end: cell }) : null;
  });
  const lowest = Math.min(...at);
  const refs: Refs = { categories: null, names, values: at.map((position) => line(position)) };
  if (data.x) refs.categories = line(at[0] - 1);
  else if (chart.type !== 'scatter' && lowest > source.start[over]) {
    const last = layout ? source.start[over] + (across ? layout.headerRows : layout.labelCols) - 1 : lowest - 1;
    const from = across ? last : source.start[over];
    refs.categories = line(from, last);
    if (last > from) {
      const text = (col: number) => data.categories.map((_, p) => cells.text(first.sheet, read.cellOf(0, p)!.row, col));
      refs.levels = Array.from({ length: last - from + 1 }, (_, i) => text(last - i));
    }
  }
  return refs;
}

/** The XML of a chart part, or null when its source is an error. */
export function writeChart(chart: SheetChart, target: SheetWriting): string | null {
  const cells = target.book.computed.chartCells(target.sheet.id);
  const read = sourceChart(chart, cells, { series: () => '' });
  if (typeof read === 'string' || read.data.series.length === 0) return null;
  const { data } = read;
  const refs = refsOf(chart, read, cells);
  const options: ChartOptions = chart;
  const count = data.series.length;
  const round = isRound(chart.type);
  const scatter = chart.type === 'scatter';
  const stacked = !round && !scatter && chart.stacking !== undefined;
  let simplified = refs.values.includes(null) || read.left.series > 0 || read.left.points > 0;

  const colorOf = (s: number): string => {
    const given = options.series?.[s]?.color;
    const css = given === undefined ? null : cssToHex(given);
    if (given !== undefined && !css?.solid) simplified = true;
    return css?.hex ?? SERIES_COLORS[s % SERIES_COLORS.length].slice(1);
  };

  const seriesXml = (s: number): string => {
    const { name, values, format } = data.series[s];
    const kind = round ? 'round' : scatter ? 'scatter' : seriesKind(options, s, count);
    const given = options.series?.[s]?.name;
    const shown = given ?? name;
    const ref = given === undefined ? refs.names[s] : null;
    const color = colorOf(s);
    let xml = c('idx', s) + c('order', s);
    if (shown !== '') xml += `<c:tx>${ref === null ? v(shown) : textsXml({ ref, points: [name] })}</c:tx>`;
    const drawn = kind === 'line' || kind === 'scatter';
    const line = `<a:ln w="28575" cap="rnd">${kind === 'scatter' ? '<a:noFill/>' : fill(color) + (DASHES[s % DASHES.length] ? element('a:prstDash', { val: DASHES[s % DASHES.length] }) : '')}<a:round/></a:ln>`;
    if (!round) xml += `<c:spPr>${drawn ? line : fill(color)}</c:spPr>`;
    if (kind === 'column') xml += c('invertIfNegative', false);
    if (drawn) xml += `<c:marker>${c('symbol', MARKERS[s % MARKERS.length])}${c('size', 6)}<c:spPr>${fill(color)}</c:spPr></c:marker>`;
    if (round) {
      const slices = Math.min(values.length, COLORED_SLICES);
      for (let i = 0; i < slices; i++) xml += `<c:dPt>${c('idx', i)}${c('bubble3D', false)}<c:spPr>${fill(SERIES_COLORS[i % SERIES_COLORS.length].slice(1))}<a:ln w="19050">${fill('ffffff')}</a:ln></c:spPr></c:dPt>`;
      if (options.series?.[s] && Object.keys(options.series[s]!).some((key) => key !== 'name')) simplified = true;
    }
    if (options.series?.[s]?.trendline && !round && !(stacked && kind !== 'line')) xml += `<c:trendline>${c('trendlineType', 'linear')}${c('dispRSqr', false)}${c('dispEq', false)}</c:trendline>`;
    if (scatter) {
      if (data.x) xml += `<c:xVal>${numbersXml({ ref: refs.categories, points: data.x }, data.xFormat)}</c:xVal>`;
    } else if (refs.categories !== null || refs.values[s] === null) xml += `<c:cat>${categoriesXml(refs, data.categories)}</c:cat>`;
    const written = numbersXml({ ref: refs.values[s], points: values }, format);
    xml += scatter ? `<c:yVal>${written}</c:yVal>` : `<c:val>${written}</c:val>`;
    if (drawn) xml += c('smooth', false);
    return `<c:ser>${xml}</c:ser>`;
  };

  const labels = `<c:dLbls>${c('showLegendKey', false)}${c('showVal', chart.dataLabels && !round)}${c('showCatName', false)}${c('showSerName', false)}${c('showPercent', chart.dataLabels && round)}${c('showBubbleSize', false)}</c:dLbls>`;
  const grouping = (usual: string) => c('grouping', !stacked ? usual : chart.stacking === 'percent' ? 'percentStacked' : 'stacked');

  /** Series drawn in one way on one axis. */
  const group = (kind: 'column' | 'line' | 'area', list: number[], axes: readonly [number, number]): string => {
    if (list.length === 0) return '';
    const series = list.map(seriesXml).join('');
    const ids = c('axId', axes[0]) + c('axId', axes[1]);
    if (kind === 'column') {
      return `<c:barChart>${c('barDir', chart.type === 'bar' ? 'bar' : 'col')}${grouping('clustered')}${c('varyColors', false)}${series}${labels}${c('gapWidth', 60)}${stacked ? c('overlap', 100) : ''}${ids}</c:barChart>`;
    }
    if (kind === 'area') return `<c:areaChart>${grouping('standard')}${c('varyColors', false)}${series}${labels}${ids}</c:areaChart>`;
    return `<c:lineChart>${chart.type === 'line' ? grouping('standard') : c('grouping', 'standard')}${c('varyColors', false)}${series}${labels}${c('marker', true)}${ids}</c:lineChart>`;
  };

  const all = data.series.map((_, s) => s);
  const first = [1001, 1002] as const;
  const second = [1003, 1004] as const;
  let plot = '<c:layout/>';
  let hasSecond = false;
  if (chart.type === 'pie') plot += `<c:pieChart>${c('varyColors', true)}${all.map(seriesXml).join('')}${labels}${c('firstSliceAng', 0)}</c:pieChart>`;
  else if (chart.type === 'doughnut') plot += `<c:doughnutChart>${c('varyColors', true)}${all.map(seriesXml).join('')}${labels}${c('firstSliceAng', 0)}${c('holeSize', 50)}</c:doughnutChart>`;
  else if (scatter) plot += `<c:scatterChart>${c('scatterStyle', 'lineMarker')}${c('varyColors', false)}${all.map(seriesXml).join('')}${labels}${c('axId', first[0])}${c('axId', first[1])}</c:scatterChart>`;
  else {
    const isSecond = (s: number) => chart.type === 'combo' && options.series?.[s]?.axis === 'secondary';
    // With all series on the second axis there is no first one: it is the only one
    hasSecond = all.some(isSecond) && !all.every(isSecond);
    for (const on of hasSecond ? [false, true] : [null]) {
      for (const kind of ['column', 'area', 'line'] as const) {
        plot += group(kind, all.filter((s) => seriesKind(options, s, count) === kind && (on === null || isSecond(s) === on)), on ? second : first);
      }
    }
  }

  const axis = (kind: 'cat' | 'val', ids: readonly [number, number], place: string, from: ChartAxis | undefined, more: { hidden?: boolean; end?: boolean; lines?: boolean; flip?: boolean } = {}): string => {
    const scaling = c('orientation', more.flip ? 'maxMin' : 'minMax') + (from?.max !== undefined ? c('max', from.max) : '') + (from?.min !== undefined ? c('min', from.min) : '');
    const linked = attributes({ formatCode: 'General', sourceLinked: true });
    const [id, crossing] = kind === 'cat' ? ids : [ids[1], ids[0]];
    return (
      `<c:${kind}Ax>${c('axId', id)}<c:scaling>${scaling}</c:scaling>${c('delete', more.hidden ?? false)}${c('axPos', place)}` +
      (more.lines ? `<c:majorGridlines><c:spPr><a:ln w="9525">${fill('d9d9d9')}</a:ln></c:spPr></c:majorGridlines>` : '') +
      (from?.title ? richTitle(from.title, 1000) : '') +
      `<c:numFmt${linked}/>${c('majorTickMark', 'none')}${c('minorTickMark', 'none')}${c('tickLblPos', more.end ? 'nextTo' : 'low')}${c('crossAx', crossing)}${c('crosses', more.end ? 'max' : 'autoZero')}` +
      (kind === 'cat' ? c('auto', true) + c('lblAlgn', 'ctr') + c('lblOffset', 100) + c('noMultiLvlLbl', false) : c('crossBetween', scatter || (chart.type === 'area' && count > 0) ? 'midCat' : 'between')) +
      `</c:${kind}Ax>`
    );
  };
  if (!round) {
    const flat = chart.type === 'bar';
    const { category, value, secondary } = chart.axes ?? {};
    const text = category?.title === undefined ? undefined : { title: category.title };
    // The two axes of a scatter chart are both for values
    plot += scatter
      ? axis('val', [first[1], first[0]], 'b', category) + axis('val', first, 'l', value, { lines: true })
      : axis('cat', first, flat ? 'l' : 'b', text, { flip: flat }) + axis('val', first, flat ? 'b' : 'l', value, { lines: true, end: flat });
    if (hasSecond) plot += axis('cat', second, 'b', undefined, { hidden: true }) + axis('val', second, 'r', secondary, { end: true });
  }

  const auto = chart.legend === 'auto';
  const place = auto ? (round ? 'right' : 'bottom') : chart.legend;
  const legend = chart.legend === 'none' || (auto && !round && count < 2) ? '' : `<c:legend>${c('legendPos', place[0])}${c('overlay', false)}</c:legend>`;
  if (simplified) target.add('chart-details', { name: chart.title });
  const spaces: AttributeValues = { 'xmlns:c': NS.c, 'xmlns:a': NS.a, 'xmlns:r': NS.r };
  return element(
    'c:chartSpace',
    spaces,
    c('roundedCorners', false) +
      `<c:chart>${chart.title ? richTitle(chart.title, 1400) : ''}${c('autoTitleDeleted', !chart.title && count > 1)}<c:plotArea>${plot}</c:plotArea>${legend}${c('plotVisOnly', true)}${c('dispBlanksAs', 'gap')}</c:chart>`
  );
}
