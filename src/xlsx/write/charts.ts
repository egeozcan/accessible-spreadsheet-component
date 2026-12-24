/** Writes charts, `xl/charts/chart1.xml`. */
import type { ChartAxis, NumberFormatOptions, SheetChart } from '../../types.js';
import { type ChartCells, type SourcedChart, sourceChart } from '../../charts/source.js';
import { type ChartOptions, isRound, seriesKind } from '../../charts/geometry.js';
import { SERIES_COLORS } from '../../charts/palette.js';
import { type AttributeValues, attributes, element, escapeText } from '../xml.js';
import { writeCode } from '../number-formats.js';
import type { ChartPlaces, SeriesPlaces, SeriesValues } from '../chart-sources.js';
import { referenceText } from '../references.js';
import { encodeXString } from './xml.js';
import { placesOf } from './chart-sources.js';
import type { SheetWriting } from './sheet.js';
import { namesSource } from './rules.js';
import { cssToHex } from './colors.js';
import { NS } from './package.js';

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
  const code = `<c:formatCode>${escapeText((format && writeCode(format)) ?? 'General')}</c:formatCode>${c('ptCount', points.length)}`;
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
  else if (namesSource(chart.source)) target.add('fixed-sources', chart.anchor);
  const spaces: AttributeValues = { 'xmlns:c': NS.c, 'xmlns:a': NS.a, 'xmlns:r': NS.r };
  return element(
    'c:chartSpace',
    spaces,
    c('roundedCorners', false) +
      `<c:chart>${chart.title ? richTitle(chart.title, 1400) : ''}${c('autoTitleDeleted', !chart.title && count > 1)}<c:plotArea>${plot}</c:plotArea>${legend}${c('plotVisOnly', true)}${c('dispBlanksAs', 'gap')}</c:chart>`
  );
}
