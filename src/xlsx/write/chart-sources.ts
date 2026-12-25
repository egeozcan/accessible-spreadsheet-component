/** Takes the source of a chart apart into its series, as files have them (`../chart-sources.ts`). */
import { type Node, parseFormula } from '../../engine/parser.js';
import { type ChartPlaces, type SeriesPlaces, type SourceFields, isCell, isLine, isRange } from '../chart-sources.js';
import { rangeOf } from '../references.js';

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
