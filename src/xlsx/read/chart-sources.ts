/** Finds one source for the series of a chart, each of which has its own in a file (`../chart-sources.ts`). */
import { type ChartPlaces, type SourceFields, isCell, isLine, isRange } from '../chart-sources.js';
import { type SheetRange, referenceText } from '../references.js';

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

const text = (value: string) => `"${value.replace(/"/g, () => '""')}"`;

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
