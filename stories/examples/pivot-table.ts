/**
 * `insertPivotTable()` summarises a table: which fields make the rows and the
 * columns, and which values are summed, averaged or counted. The pivot table
 * is a formula, `PIVOTBY` or `GROUPBY`, so it is always up to date: change an
 * amount in the table and the totals follow, with no refresh.
 *
 * Try it: Shift+F10 (or a right click) on a number of the pivot table offers
 * "Show details", which lists the rows behind it on a new sheet, and "Change
 * pivot table", the same dialog the toolbar's Pivot table button opens. Every
 * field has a labelled select there, so nothing has to be dragged.
 */
import 'y11n-spreadsheet';
import { gridFromRows } from './grid-from-rows.js';
import { stack } from './stack.js';

export default function pivotTable() {
  const sheet = document.createElement('y11n-spreadsheet');
  sheet.rows = 24;
  sheet.cols = 11;
  sheet.setData(
    gridFromRows([
      ['Region', 'Quarter', 'Product', 'Amount'],
      ['North', 'Q1', 'Tea', '540'],
      ['South', 'Q1', 'Tea', '430'],
      ['North', 'Q1', 'Coffee', '880'],
      ['North', 'Q2', 'Tea', '610'],
      ['South', 'Q2', 'Coffee', '1450'],
      ['South', 'Q2', 'Tea', '390'],
      ['North', 'Q3', 'Coffee', '940'],
      ['South', 'Q3', 'Coffee', '1210'],
    ])
  );
  sheet.addTable({ start: { row: 0, col: 0 }, end: { row: 8, col: 3 } }, { name: 'Sales' });

  sheet.insertPivotTable(
    {
      source: 'Sales',
      rows: [{ field: 'Region' }, { field: 'Product' }],
      columns: [{ field: 'Quarter' }],
      values: [{ field: 'Amount', summary: 'sum' }],
      rowTotals: 'all',
    },
    { cell: { row: 0, col: 5 }, valueFormats: [{ type: 'number', decimals: 0, thousandsSep: true }] }
  );

  const toolbar = document.createElement('y11n-toolbar');
  toolbar.target = sheet;
  toolbar.items = 'table pivotTable chart | undo redo';
  return stack(toolbar, sheet);
}
