/** What charts read from a workbook, and the commands that change them. */
import { describe, expect, it } from 'vitest';
import { HeadlessWorkbook } from '../../engine/headless.js';
import type { Workbook, WorkbookSheet } from '../../engine/workbook.js';
import type { SheetChart } from '../../types.js';
import { rangeWithout } from '../../objects/collection.js';

const rest = { seriesIn: 'auto', headers: 'auto', legend: 'auto', dataLabels: false, anchor: { row: 0, col: 5, dx: 0, dy: 0, width: 480, height: 288 } } as const;
const chart = (source: string, more: Partial<SheetChart> = {}): SheetChart => ({ id: 'c', type: 'column', source, ...rest, ...more });

function workbook(charts: SheetChart[], more: Partial<WorkbookSheet> = {}): HeadlessWorkbook {
  const rows = [['City', 'Sold', 'Cost'], ['Ankara', '4', '=B2*2'], ['Bursa', '6', '=B3*2'], ['Izmir', '5', '=B4*2']];
  return HeadlessWorkbook.load({
    format: 'y11n-workbook',
    version: 2,
    sheets: [
      {
        id: 'a',
        name: 'Main',
        rows: 30,
        cols: 12,
        cells: { ...Object.fromEntries(rows.flatMap((r, i) => r.map((rawValue, j) => [`${i}:${j}`, { rawValue }]))), '10:0': { rawValue: '=GROUPBY(Towns[City],Towns[Sold],SUM)' } },
        tables: [{ id: 't', name: 'Towns', range: { start: { row: 0, col: 0 }, end: { row: 3, col: 2 } }, totalsRow: false, style: { name: 'blue', bandedRows: true, bandedColumns: false, firstColumn: false, lastColumn: false } }],
        charts,
        ...more,
      },
    ],
  } as Workbook);
}

const read = (source: string, more: Partial<SheetChart> = {}, sheet: Partial<WorkbookSheet> = {}) => workbook([chart(source, more)], sheet).charts('a')[0];

describe('the data of a chart', () => {
  it('reads a range, with the display of its cells', () => {
    const { data, title, description } = read('=$A$1:$C$4');
    expect(data).toMatchObject({ categories: ['Ankara', 'Bursa', 'Izmir'], series: [{ name: 'Sold', values: [4, 6, 5] }, { name: 'Cost', values: [8, 12, 10] }] });
    expect(title).toBe('Column chart');
    expect(description).toMatch(/^Column chart, 2 series: Sold, Cost, 3 points each\./);
  });

  it('reads a table by its name with its headers, and some of its columns', () => {
    expect(read('=Towns').data!.series.map((s) => s.name)).toEqual(['Sold', 'Cost']);
    const { data } = read('=Towns[[#All],[City]:[Sold]]');
    expect(data).toMatchObject({ categories: ['Ankara', 'Bursa', 'Izmir'], series: [{ name: 'Sold' }] });
  });

  it('reads the items of a pivot table and not its total', () => {
    const { data } = read('=A11#');
    expect(data).toMatchObject({ categories: ['Ankara', 'Bursa', 'Izmir'], series: [{ values: [4, 6, 5] }] });
  });

  it('reads whole columns up to their last value, and any formula', () => {
    expect(read('=Main!C:C').data!.series[0].values).toEqual([8, 12, 10]);
    expect(read('=SORT(B2:B4,,-1)').data!.series[0].values).toEqual([6, 5, 4]);
  });

  it('makes a gap of an empty cell, not 0', () => {
    expect(read('=Main!B1:B12').data!.series[0].values).toEqual([4, 6, 5, null, null, null, null, null, null, 4, 6]);
  });

  it('leaves out what a filter hides', () => {
    const filter = { range: { start: { row: 0, col: 0 }, end: { row: 3, col: 2 } }, columns: [{ col: 0, values: ['Ankara', 'Izmir'] }] };
    expect(read('=$A$1:$C$4', {}, { filter }).data!.categories).toEqual(['Ankara', 'Izmir']);
  });

  it('says the error of what can’t be read, and is described all the same', () => {
    const broken = read('=#REF!');
    expect(broken).toMatchObject({ data: null, error: '#REF!' });
    expect(broken.description).toContain('#REF!');
    expect(read('=Nowhere!A1:B2').error).toBe('#REF!');
  });

  it('writes in the language asked for', () => {
    expect(workbook([chart('=$A$1:$C$4')]).charts('a', { locale: 'tr' })[0].description).toMatch(/^Sütun grafiği, 2 seri/);
  });
});

describe('cutting a range out of a range', () => {
  const r = (r1: number, c1: number, r2: number, c2: number) => ({ start: { row: r1, col: c1 }, end: { row: r2, col: c2 } });
  it('leaves what is around it', () => {
    const size = (list: ReturnType<typeof rangeWithout>) => list.reduce((n, { start, end }) => n + (end.row - start.row + 1) * (end.col - start.col + 1), 0);
    expect(rangeWithout(r(0, 0, 3, 3), r(1, 1, 2, 2))).toHaveLength(4);
    expect(size(rangeWithout(r(0, 0, 3, 3), r(1, 1, 2, 2)))).toBe(12);
    expect(rangeWithout(r(0, 0, 3, 3), r(0, 0, 3, 3))).toEqual([]);
    expect(rangeWithout(r(0, 0, 1, 1), r(5, 5, 6, 6))).toEqual([r(0, 0, 1, 1)]);
  });
});
