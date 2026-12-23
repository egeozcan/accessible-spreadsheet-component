import { describe, expect, it } from 'vitest';
import { type ChartSource, MAX_CHART_POINTS, guessHeaders, readChart } from '../data.js';

type Cell = string | number | boolean | undefined;

function source(cells: Cell[][], extra: Partial<ChartSource> = {}): ChartSource {
  return {
    rows: cells.length,
    cols: Math.max(...cells.map((r) => r.length)),
    value: (r, c) => cells[r]?.[c],
    text: (r, c) => String(cells[r]?.[c] ?? ''),
    format: () => null,
    ...extra,
  };
}

const names = { series: (n: number) => `Series ${n}` };
const auto = { type: 'column', seriesIn: 'auto', headers: 'auto' } as const;
const SALES = source([['Quarter', 'Revenue', 'Cost'], ['Q1', 8, 5], ['Q2', 9, 6], ['Q3', 7, 6], ['Q4', 12, 7]]);

describe('guessing the names in the data', () => {
  it('sees a row and a column of text', () => expect(guessHeaders(SALES)).toEqual({ row: true, col: true }));
  it('sees none in numbers', () => expect(guessHeaders(source([[1, 2], [3, 4]]))).toEqual({ row: false, col: false }));
  it('takes years beside an empty corner for names', () => expect(guessHeaders(source([[undefined, 'A'], [2023, 1], [2024, 2]]))).toEqual({ row: true, col: true }));
  it('takes a column of dates for names', () => {
    const dated = source([['Date', 'A'], [45000, 1], [45001, 2]], { format: (r, c) => (r > 0 && c === 0 ? { type: 'date' } : null) });
    expect(guessHeaders(dated)).toEqual({ row: true, col: true });
  });
  it('takes the first cell of one row for its name', () => expect(guessHeaders(source([['A', 1, 2]]))).toEqual({ row: false, col: true }));
});

describe('reading series', () => {
  it('reads columns with their names, and where each point is', () => {
    const { data, at } = readChart(SALES, auto, names);
    expect(data).toMatchObject({
      categories: ['Q1', 'Q2', 'Q3', 'Q4'],
      categoryName: 'Quarter',
      series: [{ name: 'Revenue', values: [8, 9, 7, 12] }, { name: 'Cost', values: [5, 6, 6, 7] }],
    });
    expect(at(1, 2)).toEqual({ row: 3, col: 2 });
  });

  it('takes the shorter side for the series, unless told', () => {
    const wide = source([['', 'Jan', 'Feb', 'Mar'], ['North', 1, 2, 3], ['South', 4, 5, 6]]);
    expect(readChart(wide, auto, names).data.series.map((s) => s.name)).toEqual(['North', 'South']);
    expect(readChart(wide, { ...auto, seriesIn: 'columns' }, names).data.series.map((s) => s.name)).toEqual(['Jan', 'Feb', 'Mar']);
  });

  it('takes several columns of text for the names of the points together', () => {
    const rows = source([['Region', 'City', 'Sold'], ['North', 'Sinop', 1], ['South', 'Mersin', 2]]);
    expect(readChart(rows, auto, names).data).toMatchObject({ categoryName: 'Region, City', categories: ['North, Sinop', 'South, Mersin'], series: [{ name: 'Sold', values: [1, 2] }] });
    // Unless told that there is one
    expect(readChart(rows, { ...auto, headers: { row: true, col: true } }, names).data.series.map((s) => s.name)).toEqual(['City', 'Sold']);
  });

  it('numbers what has no name', () => {
    const { data } = readChart(source([[1], [2], [3]]), auto, names);
    expect(data).toMatchObject({ categories: ['1', '2', '3'], series: [{ name: 'Series 1', values: [1, 2, 3] }] });
  });

  it('makes gaps of text, blanks and errors, and keeps the errors', () => {
    const { data } = readChart(source([['', 'A'], ['x', 1], ['y', undefined], ['z', 'n/a'], ['w', '#DIV/0!']]), auto, names);
    expect(data.series[0].values).toEqual([1, null, null, null]);
    expect(data.series[0].errors).toEqual({ 3: '#DIV/0!' });
  });

  it('leaves out rows a filter hides', () => {
    const { data, at } = readChart({ ...SALES, hidden: (r) => r === 2 }, auto, names);
    expect(data.categories).toEqual(['Q1', 'Q3', 'Q4']);
    expect(at(0, 1)).toEqual({ row: 3, col: 1 });
  });

  it('takes the first column of a scatter chart for the horizontal position', () => {
    const { data } = readChart(source([['Height', 'Weight'], [170, 60], [180, 75]]), { ...auto, type: 'scatter' }, names);
    expect(data.x).toEqual([170, 180]);
    expect(data.series).toMatchObject([{ name: 'Weight', values: [60, 75] }]);
  });

  it('takes only the groups of a pivot table it is given, not its totals', () => {
    const pivot = source([['Region', 2023, 2024, 'Total'], ['North', 1, 2, 3], ['South', 4, 5, 9], ['Total', 5, 7, 12]], {
      groups: { categoryName: 'Region', rows: [{ at: 1, name: 'North' }, { at: 2, name: 'South' }], columns: [{ at: 1, name: '2023' }, { at: 2, name: '2024' }] },
    });
    expect(readChart(pivot, auto, names).data).toMatchObject({ categories: ['North', 'South'], series: [{ name: '2023', values: [1, 4] }, { name: '2024', values: [2, 5] }] });
  });

  it('says what it leaves out of too much data', () => {
    const rows = MAX_CHART_POINTS + 10;
    const { data, left } = readChart({ rows, cols: 1, value: (r) => r, text: String, format: () => null }, auto, names);
    expect(data.categories).toHaveLength(MAX_CHART_POINTS);
    expect(left).toEqual({ series: 0, points: 10 });
  });
});
