/** Reads charts, `xl/charts/chart1.xml`: types there are none of become the nearest. */
import type { ChartAxis, ChartSeriesOptions, ChartType, SheetChart } from '../../types.js';
import { MAX_CHART_SERIES } from '../../charts/chart.js';
import { isRound } from '../../charts/geometry.js';
import { SERIES_COLORS } from '../../charts/palette.js';
import type { ChartPlaces, SeriesPlaces, SeriesValues } from '../chart-sources.js';
import { type XmlNode, boolAttr, child, children, decodeXString, descend, indexAttr, numberAttr } from './xml.js';
import { daysOf, readCode } from '../number-formats.js';
import { DAYS_1904, isLikelyDay } from './days.js';
import type { SheetReading } from './sheet.js';
import { sourceFields } from './chart-sources.js';
import { readReference } from './references.js';

/** A chart without its place and id. */
export type ChartContent = Omit<SheetChart, 'id' | 'anchor' | 'alt'>;

const MAX_TITLE = 255;
/** Numbers a chart may bring along when it doesn't refer to cells that can be read */
const MAX_LITERALS = 500;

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

  async read(): Promise<{ chart: ChartContent; simplified: boolean } | null> {
    const { pace } = this._sheet.book;
    const plot = child(this._chart, 'plotArea');
    const drawings = (plot?.children ?? []).flatMap((element): Drawing[] => {
      const kind = own(KINDS, element.name);
      if (!kind) return [];
      if (!kind.exact) this._simplified = true;
      const flat = kind.type === 'column' && val(child(element, 'barDir')) === 'bar';
      return [{ element, type: flat ? 'bar' : kind.type, axis: val(children(element, 'axId')[1]) }];
    });
    if (!plot || drawings.length === 0) return null;
    await this._check(this._chart);
    const type = this._type(drawings);
    const main = drawings[0].axis;
    const entries = drawings
      .flatMap((drawing) => children(drawing.element, 'ser').map((node) => ({ node, drawing })))
      .sort((a, b) => (indexAttr(val(child(a.node, 'order'))) ?? 0) - (indexAttr(val(child(b.node, 'order'))) ?? 0));
    if (entries.length > MAX_CHART_SERIES) this._simplified = true;
    const kept = entries.slice(0, MAX_CHART_SERIES);
    const series: SeriesPlaces[] = [];
    const options: Array<ChartSeriesOptions | null> = [];
    // Bound: MAX_CHART_SERIES
    for (const { node, drawing } of kept) {
      if (pace.step(100)) await pace.pause();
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
    // Bound: MAX_CHART_SERIES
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

  /** Notice what is left out, wherever in the chart it is: as deep as XML can be. */
  private async _check(node: XmlNode): Promise<void> {
    await this._sheet.book.pace.each(node.children, (c) => {
      if (c.name === 'extLst' || c.name === 'AlternateContent') return;
      if (LEFT_OUT.has(c.name) && boolAttr(val(c), true)) this._simplified = true;
      if (c.name === 'smooth' && flag(c)) this._simplified = true;
      if (c.children.length > 0) return this._check(c);
    });
  }

  private _numbers(cache: XmlNode | undefined): Array<number | null> | null {
    const count = indexAttr(val(child(cache, 'ptCount'))) ?? 0;
    if (count === 0 || count > MAX_LITERALS) return null;
    const out = new Array<number | null>(count).fill(null);
    // Bound, here and below: once over what one element has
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
    // Bound: MAX_LITERALS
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
    // Bound: once over what the series has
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
      const format = readCode(child(axis, 'numFmt')?.attrs.formatCode ?? 'General').options;
      const days = this._sheet.book.date1904 && format ? daysOf(format) : null;
      const limit = (name: string) => {
        const value = numberAttr(val(child(scaling, name)));
        // Without a format of its own an axis has that of its cells, which may show days
        if (this._sheet.book.date1904 && !format && value !== undefined && isLikelyDay(value)) this._simplified = true;
        return value !== undefined && days?.(value) ? value + DAYS_1904 : value;
      };
      const [min, max] = [limit('min'), limit('max')];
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
export async function readChart(root: XmlNode, sheet: SheetReading): Promise<{ chart: ChartContent; simplified: boolean } | null> {
  const chart = child(root, 'chart');
  return root.name === 'chartSpace' && chart ? new ChartReader(sheet, chart).read() : null;
}
