// @vitest-environment node
import { describe, expect, it } from 'vitest';
import { type SelectionRange, refToCoord } from '../../types.js';
import { HeadlessWorkbook, renderWorkbook } from '../headless.js';
import type { Workbook, WorkbookSheet } from '../workbook.js';

const at = (ref: string): SelectionRange => {
  const [a, b = a] = ref.split(':');
  return { start: refToCoord(a), end: refToCoord(b) };
};
const book = (sheet: Partial<WorkbookSheet>): Workbook => ({
  format: 'y11n-workbook',
  version: 3,
  sheets: [{ id: 's', name: 'S', rows: 10, cols: 6, cells: {}, ...sheet }],
});
const style = { name: 'blue' as const, bandedRows: true, bandedColumns: false, firstColumn: false, lastColumn: false };

describe('a sheet rendered without a grid', () => {
  it('leaves out covered cells, and gives the spans of merged ones and borders', () => {
    const borders = { top: { style: 'thin' as const } };
    const [sheet] = renderWorkbook(
      book({
        cells: { '0:0': { rawValue: 'a', format: { bold: true, borders } }, '1:1': { rawValue: 'left over' }, '2:0': { rawValue: 'b' } },
        // The second loses to the first, the third shows nothing
        merges: [{ id: 'a', range: at('A1:B2') }, { id: 'b', range: at('B2:C3') }, { id: 'c', range: at('E5:F5') }],
      })
    );
    expect(sheet.cells.map((c) => [c.ref, c.rowSpan, c.colSpan, c.borders])).toEqual([['A1', 2, 2, borders], ['A3', undefined, undefined, undefined]]);
    expect(sheet.merges).toEqual([at('A1:B2'), at('E5:F5')]);
  });

  it('gives sizes, and marks the rows that have to fit their cells', () => {
    const wrap = { wrap: true };
    const [sheet] = renderWorkbook(
      book({
        rowHeights: { '0': 60, '3': 20 },
        colWidths: { '2': 90 },
        defaultColWidth: 110,
        cells: {
          '0:0': { rawValue: 'long', format: wrap },
          '1:0': { rawValue: 'long', format: wrap },
          '2:0': { rawValue: '', format: wrap },
          '4:0': { rawValue: 'large', format: { fontSize: 24 } },
          '5:0': { rawValue: 'usual', format: { fontSize: 14 } },
          '6:0': { rawValue: 'over two rows', format: wrap },
          '8:0': { rawValue: 'over two columns', format: wrap },
        },
        merges: [{ id: 'a', range: at('A7:A8') }, { id: 'b', range: at('A9:B9') }],
      })
    );
    expect(sheet.rowHeights).toEqual([{ row: 0, height: 60 }, { row: 1, fit: true }, { row: 3, height: 20 }, { row: 4, fit: true }, { row: 8, fit: true }]);
    expect(sheet).toMatchObject({ colWidths: [{ col: 2, width: 90 }], defaultColWidth: 110 });
    expect(sheet).not.toHaveProperty('defaultRowHeight');
  });

  it('puts together what filters and hands hide, and gives a plain sheet nothing new', () => {
    const cells = Object.fromEntries(['h', 'x', 'y', 'x', 'y'].flatMap((v, r) => [[`${r}:0`, { rawValue: v }], [`${r}:2`, { rawValue: v }], [`${r}:4`, { rawValue: String(10 ** r) }]]));
    cells['9:4'] = { rawValue: '=SUBTOTAL(9,E1:E5)' };
    cells['9:5'] = { rawValue: '=SUBTOTAL(109,E1:E5)' };
    const wb = book({
      cells,
      hiddenRows: [[0, 0], [7, 8]],
      hiddenCols: [[3, 3]],
      tables: [{ id: 't', name: 'T', range: at('A1:A5'), totalsRow: false, style }],
      filter: { range: at('C1:C5'), columns: [{ col: 2, values: ['x', 'y'] }] },
      tableFilters: [{ table: 't', columns: [{ col: 0, values: ['x'] }] }],
    });
    const [sheet] = renderWorkbook(wb);
    expect(sheet.hiddenRows).toEqual([[0, 0], [2, 2], [4, 4], [7, 8]]);
    expect(sheet.hiddenCols).toEqual([[3, 3]]);
    expect(sheet.cells.slice(-2).map((c) => c.value)).toEqual([1011, 1010]);
    expect(Object.keys(renderWorkbook(book({}))[0])).toEqual(['id', 'name', 'rows', 'cols', 'cells']);
  });

  it('takes hidden rows and merged cells into account for what-if values', () => {
    const wb = HeadlessWorkbook.load(
      book({
        cells: { '0:0': { rawValue: '1' }, '1:0': { rawValue: '10' }, '2:0': { rawValue: '=SUBTOTAL(9,A1:A2)' }, '3:0': { rawValue: '=SUBTOTAL(109,A1:A3)' }, '0:2': { rawValue: '=SEQUENCE(A1)' } },
        hiddenRows: [[1, 1]],
        merges: [{ id: 'm', range: at('C3:D3') }],
      })
    );
    const with3 = wb.evaluateWith([{ sheet: 's', cell: 'A1', value: 3 }], ['A3', 'A4', 'C1'].map((cell) => ({ sheet: 's', cell })));
    expect(with3).toEqual([13, 3, { error: '#SPILL!' }]);
  });

  it('a chart leaves out rows and columns hidden by hand', () => {
    const load = (sheet: Partial<WorkbookSheet>) =>
      HeadlessWorkbook.load(
        book({
          cells: { '0:0': { rawValue: '1' }, '1:0': { rawValue: '2' }, '2:0': { rawValue: '3' }, '0:1': { rawValue: '4' }, '1:1': { rawValue: '5' }, '2:1': { rawValue: '6' } },
          charts: [{ id: 'c', type: 'column', source: '=$A$1:$B$3', headers: { row: false, col: false }, seriesIn: 'columns', legend: 'none', dataLabels: false, anchor: { row: 4, col: 0, dx: 0, dy: 0, width: 300, height: 200 } }],
          ...sheet,
        })
      ).charts('s')[0].data!.series.map((s) => s.values);
    expect(load({})).toEqual([[1, 2, 3], [4, 5, 6]]);
    expect(load({ hiddenRows: [[1, 1]], hiddenCols: [[0, 0]] })).toEqual([[4, 6]]);
  });

  it('follows cells given in place of the stored ones', () => {
    const wb = HeadlessWorkbook.load(book({ rowHeights: { '9': 50 }, hiddenRows: [[4, 9]], merges: [{ id: 'm', range: at('A3:A10') }] }));
    wb.setSheetCells('s', { '0:0': { rawValue: '=SEQUENCE(3)' } }, { rows: 6 });
    const [sheet] = wb.render();
    expect(sheet).toMatchObject({ rows: 6, hiddenRows: [[4, 5]], merges: [at('A3:A6')] });
    expect(sheet.rowHeights).toBeUndefined();
    expect(sheet.cells[0]).toMatchObject({ error: '#SPILL!' });
  });
});

describe('HeadlessWorkbook.validate()', () => {
  it('finds the cells whose shown value breaks their rule', () => {
    const wb = HeadlessWorkbook.load(
      book({
        cells: {
          '0:0': { rawValue: '5' },
          '1:0': { rawValue: '50' },
          '2:0': { rawValue: '=A2*2' },
          '3:0': { rawValue: '=A1+1' },
          '4:0': { rawValue: '', format: { bold: true } },
          '0:1': { rawValue: 'no' },
          '0:3': { rawValue: '=SEQUENCE(1,2,9,1)' },
        },
        validations: [
          { id: 'a', ranges: [at('A1:A9')], type: 'whole', formula1: '=1', formula2: '=10' },
          // Loses to the first on the same cell
          { id: 'b', ranges: [at('A1:B1')], type: 'list', values: ['yes'] },
          { id: 'c', ranges: [at('D1:E1')], type: 'custom', formula1: '=D1<10' },
        ],
      })
    );
    expect(wb.validate().map(({ sheet, cell, rule }) => [sheet, cell.ref, rule.id])).toEqual([['s', 'B1', 'b'], ['s', 'E1', 'c'], ['s', 'A2', 'a'], ['s', 'A3', 'a']]);
    expect(wb.validate('s')).toHaveLength(4);
    expect(() => wb.validate('x')).toThrow(RangeError);
  });
});
