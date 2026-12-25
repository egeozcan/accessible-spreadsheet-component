/**
 * Every table can have its own filter, and one more can be on a plain range.
 * `setFilter()` on a table's range makes the table's filter; for a sheet with
 * several, `{ table }` tells the other methods which one is meant.
 *
 * Filters hide whole rows, so tables whose filters are to work on their own
 * go below each other, as here.
 *
 * Try it: press Alt+Down on a header cell of either table and choose other
 * values. F1 (`SUBTOTAL`) adds up the orders that are still visible.
 */
import 'y11n-spreadsheet';
import { gridFromRows } from './grid-from-rows.js';
import { stack } from './stack.js';

export default function severalFilters() {
  const sheet = document.createElement('y11n-spreadsheet');
  sheet.rows = 20;
  sheet.cols = 6;
  sheet.setData(
    gridFromRows([
      ['Order', 'City', 'Amount', '', 'Visible orders', '=SUBTOTAL(9,C2:C5)'],
      ['1001', 'Oslo', '120'],
      ['1002', 'Lisbon', '75'],
      ['1003', 'Oslo', '310'],
      ['1004', 'Berlin', '95'],
      [],
      ['Return', 'Reason', 'Amount'],
      ['R-1', 'Damaged', '40'],
      ['R-2', 'Too late', '75'],
      ['R-3', 'Damaged', '20'],
    ])
  );

  const orders = { start: { row: 0, col: 0 }, end: { row: 4, col: 2 } };
  const returns = { start: { row: 6, col: 0 }, end: { row: 9, col: 2 } };
  sheet.addTable(orders, { name: 'Orders' });
  sheet.addTable(returns, { name: 'Returns' });
  sheet.setFilter(orders, [{ col: 1, values: ['Oslo'] }]);
  sheet.setFilter(returns);
  sheet.setColumnFilter(1, ['Damaged'], { table: 'Returns' });

  sheet.addEventListener('filter-change', () => {
    console.log('filters', sheet.getFilters());
  });

  const toolbar = document.createElement('y11n-toolbar');
  toolbar.target = sheet;
  toolbar.items = 'filter reapplyFilter table | undo redo';
  return stack(toolbar, sheet);
}
