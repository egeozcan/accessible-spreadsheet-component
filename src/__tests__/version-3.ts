/** What version 3 stores on a sheet, put on the workbooks the tests of the grid's changes start from. */
import type { Workbook, WorkbookSheet } from '../engine/workbook.js';

export const range = (r1: number, c1: number, r2: number, c2: number) => ({ start: { row: r1, col: c1 }, end: { row: r2, col: c2 } });
const LINE = { style: 'thin' as const, color: '#112233' };

/**
 * A workbook whose first sheet (at least 20 x 6, with data in A1:C5) also has
 * heights, hidden lines, default sizes, borders, and one of each object that
 * came with version 3.
 */
export function withVersion3(workbook: Workbook): Workbook {
  const [first, ...rest] = workbook.sheets;
  const cells = { ...first.cells };
  const bordered = (key: string, borders: object) => {
    cells[key] = { ...(cells[key] ?? { rawValue: '' }), format: { ...cells[key]?.format, borders } };
  };
  bordered('1:1', { top: LINE, right: LINE });
  bordered('3:0', { bottom: { style: 'double' } });
  bordered('11:2', { left: LINE });
  const sheet: WorkbookSheet = {
    ...first,
    cells,
    rowHeights: { '2': 44, '4': 60, '16': 31.5 },
    hiddenRows: [[6, 7], [11, 11], [18, 18]],
    hiddenCols: [[3, 3]],
    defaultRowHeight: 26,
    defaultColWidth: 90,
    merges: [{ id: 'm1', range: range(11, 0, 12, 1) }, { id: 'm2', range: range(17, 2, 18, 3) }],
    validations: [
      { id: 'v1', ranges: [range(1, 1, 4, 1)], type: 'whole', operator: 'greaterThan', formula1: '=$B$2' },
      { id: 'v2', ranges: [range(3, 0, 3, 0), range(6, 0, 9, 0)], type: 'list', values: ['Pad', 'Cap'] },
    ],
    comments: [{ id: 'c1', cell: { row: 2, col: 0 }, author: { name: 'Ann' }, text: 'Order more', at: '2026-01-05T14:30:00Z' }],
    scenarios: [{ id: 's1', name: 'Best', cells: [{ cell: { row: 1, col: 1 }, value: '20' }] }],
  };
  if (first.tables && first.filter) {
    sheet.slicers = [{ id: 'x1', source: { table: first.tables[0].id }, field: `=${first.tables[0].name}[Sold]`, anchor: { row: 2, col: 4, dx: 0, dy: 0, width: 160, height: 200 }, columns: 1, sort: 'ascending' }];
    sheet.tableFilters = [{ table: first.tables[0].id, columns: [{ col: first.tables[0].range.start.col, values: ['Ankara'] }] }];
  }
  return { ...workbook, version: 3, sheets: [sheet, ...rest] };
}
