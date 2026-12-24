/** Where a chart's numbers come from: its source formula read as cells, a table, a pivot table or an array. */
import type { NumberFormatOptions, SelectionRange, SheetChart } from '../types.js';
import type { ArrayLayout, LayoutGroup } from '../engine/arrays.js';
import { formatStruct, parseFormula } from '../engine/parser.js';
import type { RangeValue } from '../engine/values.js';
import { MAX_CHART_POINTS, type ChartGroups, type ChartSource, type ReadChart, readChart } from './data.js';

/** What reading a source needs of a workbook, computed as it is. */
export interface ChartCells {
  /** The values of a formula, or its error code */
  evaluate(formula: string): RangeValue | string;
  /** The cells a formula names; null when it computes its values */
  referenceOf(formula: string): ({ sheet: string } & SelectionRange) | null;
  /** What the rows and columns of the pivot table that starts at a cell are */
  layout(sheet: string, row: number, col: number): ArrayLayout | null;
  /** A cell and a value as the reader sees them */
  text(sheet: string, row: number, col: number): string;
  valueText(value: unknown): string;
  format(sheet: string, row: number, col: number): NumberFormatOptions | null;
  /** The rows that are hidden, by a filter or by hand */
  hidden(sheet: string): ReadonlySet<number> | undefined;
  hiddenCols?(sheet: string): ReadonlySet<number> | undefined;
}

export interface CellPlace {
  sheet: string;
  row: number;
  col: number;
}

export interface SourcedChart extends Omit<ReadChart, 'at'> {
  /** The cell of a point; null when the source is computed */
  cellOf(series: number, point: number): CellPlace | null;
}

/** `Sales` is a table's data without its column names: a chart wants those too. Null when it says what it wants. */
function withNames(formula: string): string | null {
  try {
    const node = parseFormula(formula.slice(1));
    // A name may also be one of the workbook's: reading it as a table then gives an error
    if (node.t === 'name') return `=${node.name}${formatStruct({ items: ['headers', 'data'] })}`;
    if (node.t !== 'struct' || !node.table || node.ref.items.length > 0) return null;
    return `=${node.table}${formatStruct({ ...node.ref, items: ['headers', 'data'] })}`;
  } catch {
    // Not a formula: reading it says so
    return null;
  }
}

/** The single groups of a pivot table: its totals would be drawn as if they were one more. */
function groupsOf(layout: ArrayLayout, value: (row: number, col: number) => unknown, text: (row: number, col: number) => string): ChartGroups {
  const items = (groups: readonly LayoutGroup[]) => groups.flatMap((group, i) => (group.kind === 'item' ? [{ group, i }] : []));
  const { headerRows, labelCols, functions, values } = layout;
  const rows = items(layout.rows).map(({ group, i }) => {
    const at = headerRows + i;
    const names = Array.from({ length: group.depth }, (_, c) => (value(at, c) === '' || value(at, c) === undefined ? '' : text(at, c)));
    if (functions.length > 1) names.push(functions[group.value]);
    return { at, name: names.filter(Boolean).join(', ') };
  });
  const columns = items(layout.cols).map(({ group, i }) => {
    const at = labelCols + i;
    const names = Array.from({ length: group.depth }, (_, r) => text(layout.labelRow + r, at));
    if (values.length > 1 || names.length === 0) names.push(values[group.value]);
    return { at, name: names.filter(Boolean).join(', ') };
  });
  return { categoryName: layout.rowFields.filter(Boolean).join(', '), rows, columns };
}

/** Read a chart from its workbook, or say with an error code why it can't be. */
export function sourceChart(
  chart: Pick<SheetChart, 'type' | 'source' | 'seriesIn' | 'headers'>,
  cells: ChartCells,
  names: { series(n: number): string }
): SourcedChart | string {
  const named = withNames(chart.source);
  const table = named === null ? '' : cells.evaluate(named);
  const formula = typeof table === 'string' ? chart.source : named!;
  const array = typeof table === 'string' ? cells.evaluate(formula) : table;
  if (typeof array === 'string') return array;
  const ref = cells.referenceOf(formula);
  let { rows } = array;
  // A whole column, or cells not filled in yet
  const blank = (r: number) => array.getRow(r).every((v) => v === undefined || v === '');
  while (rows > 1 && blank(rows - 1)) rows--;
  const at = ref && ((row: number, col: number): CellPlace => ({ sheet: ref.sheet, row: ref.start.row + row, col: ref.start.col + col }));
  const value = (row: number, col: number) => array.get(row, col);
  const text = (row: number, col: number) => (ref ? cells.text(ref.sheet, ref.start.row + row, ref.start.col + col) : cells.valueText(value(row, col)));
  const layout = array.layout ?? (ref && cells.layout(ref.sheet, ref.start.row, ref.start.col));
  const whole = layout && layout.headerRows + layout.rows.length === array.rows && layout.labelCols + layout.cols.length === array.cols;
  const hidden = ref ? cells.hidden(ref.sheet) : undefined;
  const hiddenCols = ref ? cells.hiddenCols?.(ref.sheet) : undefined;
  const source: ChartSource = {
    rows: Math.min(rows, MAX_CHART_POINTS + 2 + (hidden?.size ?? 0)),
    cols: array.cols,
    value,
    text,
    format: (row, col) => (ref ? cells.format(ref.sheet, ref.start.row + row, ref.start.col + col) : null),
    ...(hidden && hidden.size > 0 ? { hidden: (row: number) => hidden.has(ref!.start.row + row) } : {}),
    ...(hiddenCols && hiddenCols.size > 0 ? { hiddenCol: (col: number) => hiddenCols.has(ref!.start.col + col) } : {}),
    ...(whole ? { groups: groupsOf(layout, value, text) } : {}),
  };
  const read = readChart(source, chart, names);
  return {
    data: read.data,
    left: { ...read.left, points: read.left.points + Math.max(0, rows - source.rows) },
    cellOf(series, point) {
      const place = read.at(series, point);
      return place && at ? at(place.row, place.col) : null;
    },
  };
}
