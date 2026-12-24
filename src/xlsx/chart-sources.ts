/**
 * Where a chart's numbers are. Files say it series by series, wherever each
 * is; here a chart has one source. Series beside each other are a range;
 * others are put side by side by a formula, which is read back when the
 * chart is written, so it follows its cells in both programs.
 */
import { type Node, parseFormula } from '../engine/parser.js';
import type { SheetChart } from '../types.js';
import { rangeOf, referenceText } from './references.js';
import type { SheetRange } from './references.js';

/** The numbers of a series: cells in a row or column, or the numbers themselves, null for a gap */
export type SeriesValues = SheetRange | ReadonlyArray<number | null>;

export interface SeriesPlaces {
  /** A cell, a text, or null when it has none */
  name: SheetRange | string | null;
  values: SeriesValues;
}

export interface ChartPlaces {
  /** The names of the points, or in a scatter chart where they are on the horizontal axis */
  categories: SheetRange | readonly string[] | null;
  series: SeriesPlaces[];
}

export type SourceFields = Pick<SheetChart, 'source' | 'seriesIn' | 'headers'>;

const isRange = (value: unknown): value is SheetRange => typeof value === 'object' && value !== null && 'start' in value;
const isLine = ({ start, end }: SheetRange) => start.row === end.row || start.col === end.col;
const isCell = ({ start, end }: SheetRange) => start.row === end.row && start.col === end.col;

/** The one range all of a chart is in, as Excel lays them out: names before the values, categories first. */
function together({ categories, series }: ChartPlaces, scatter: boolean): SourceFields | null {
  const values = series.map((s) => s.values);
  if (!values.every(isRange) || (categories && !isRange(categories))) return null;
  const all = categories ? [categories, ...values] : values;
  const across = !values.every((v) => v.start.col === v.end.col) || (values.length > 1 && isCell(values[0]) && values[1].start.row !== values[0].start.row);
  const [along, over] = across ? (['col', 'row'] as const) : (['row', 'col'] as const);
  const first = all[0];
  const follow = all.every(
    (r, i) => r.sheet === first.sheet && r.start[along] === first.start[along] && r.end[along] === first.end[along] && r.start[over] === r.end[over] && r.start[over] === first.start[over] + i
  );
  if (!follow) return null;
  const names = series.map((s) => s.name);
  const named = names.some(isRange);
  const before = first.start[along] - 1;
  const fits = names.every((name, i) => !isRange(name) || (isCell(name) && name.sheet === first.sheet && name.start[along] === before && name.start[over] === values[i].start[over]));
  if (named && (!fits || before < 0)) return null;
  const last = all[all.length - 1];
  const range: SheetRange = { sheet: first.sheet, start: { ...first.start, ...(named ? { [along]: before } : {}) }, end: last.end };
  // Without this a chart takes the first of several series of a scatter chart for the positions
  if (scatter && !categories && series.length > 1) return null;
  const labels = !scatter && categories !== null;
  return { source: `=${referenceText(range)}`, seriesIn: across ? 'rows' : 'columns', headers: across ? { row: labels, col: named } : { row: named, col: labels } };
}

const text = (value: string) => `"${value.replace(/"/g, '""')}"`;

function column(name: SheetRange | string | null, values: SheetRange | readonly unknown[]): string {
  if (!isRange(values)) {
    const items = values.map((v) => (typeof v === 'number' ? String(v) : text(typeof v === 'string' ? v : '')));
    return `VSTACK(${isRange(name) ? referenceText(name) : text(name ?? '')},{${items.join(';')}})`;
  }
  const upright = values.start.col === values.end.col;
  const above = isRange(name) && upright && name.sheet === values.sheet && name.start.col === values.start.col && name.start.row === values.start.row - 1;
  if (above) return referenceText({ ...values, start: name.start });
  const ref = referenceText(values);
  return `VSTACK(${isRange(name) ? referenceText(name) : text(name ?? '')},${upright ? ref : `TOCOL(${ref})`})`;
}

const sizeOf = (values: SheetRange | readonly unknown[]) => (isRange(values) ? Math.max(values.end.row - values.start.row, values.end.col - values.start.col) + 1 : values.length);

/** The source of a chart for what its series refer to, or null when there is none. */
export function sourceFields(places: ChartPlaces, scatter = false): SourceFields | null {
  const { categories, series } = places;
  if (series.length === 0) return null;
  if ([categories, ...series.map((s) => s.values)].some((r) => isRange(r) && !isLine(r))) return null;
  const one = together(places, scatter);
  if (one) return one;
  const columns = series.map((s) => column(s.name, s.values));
  const sizes = series.map((s) => sizeOf(s.values));
  if (categories) {
    columns.unshift(column(null, categories));
    sizes.push(sizeOf(categories));
  }
  const stacked = `HSTACK(${columns.join(',')})`;
  const source = `=${sizes.some((n) => n !== sizes[0]) ? `IFNA(${stacked},"")` : stacked}`;
  return { source, seriesIn: 'columns', headers: { row: true, col: !scatter && categories !== null } };
}

/** What `sourceFields()` made a source of, or null when it is another formula. */
export function placesOf({ source, seriesIn, headers }: SourceFields, scatter: boolean): ChartPlaces | null {
  if (seriesIn !== 'columns' || headers === 'auto' || !headers.row || !/^=(?:IFNA\()?HSTACK\(/i.test(source)) return null;
  let node: Node;
  try {
    node = parseFormula(source.slice(1));
  } catch {
    return null;
  }
  if (node.t === 'call' && node.name === 'IFNA' && node.args[0]) node = node.args[0];
  if (node.t !== 'call' || node.name !== 'HSTACK') return null;
  const columns = node.args.map((arg) => readColumn(arg));
  if (columns.some((c) => c === null)) return null;
  const series = columns as SeriesPlaces[];
  const categories = headers.col || (scatter && series.length > 1) ? series.shift()!.values : null;
  return series.length > 0 && (categories === null || isRange(categories)) ? { categories, series } : null;
}

function readColumn(node: Node | null): SeriesPlaces | null {
  if (node?.t === 'ref') {
    const range = rangeOf(node.ref, '');
    if (!range || range.sheet === '' || range.start.col !== range.end.col || range.start.row === range.end.row) return null;
    return { name: { ...range, end: range.start }, values: { ...range, start: { row: range.start.row + 1, col: range.start.col } } };
  }
  if (node?.t !== 'call' || node.name !== 'VSTACK' || node.args.length !== 2) return null;
  const [head, body] = node.args;
  const name = head?.t === 'str' ? head.v || null : head?.t === 'ref' ? rangeOf(head.ref, '') : undefined;
  const turned = body?.t === 'call' && body.name === 'TOCOL' && body.args.length === 1 ? body.args[0] : body;
  if (name === undefined || (isRange(name) && (name.sheet === '' || !isCell(name)))) return null;
  if (turned?.t === 'ref') {
    const values = rangeOf(turned.ref, '');
    return values && values.sheet !== '' && isLine(values) ? { name, values } : null;
  }
  return null;
}
