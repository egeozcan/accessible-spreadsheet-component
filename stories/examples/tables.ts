/**
 * `addTable()` turns a range into a table with a name. Formulas then say what
 * they mean: `=[@Units]*[@Price]` works on its own row, `=SUM(Sales[Revenue])`
 * on a whole column, whatever its size.
 *
 * Try it: type below the last row and the table grows, with the formula and
 * the format of its columns. Rename a column header and the formulas follow.
 * The menu of a cell (Shift+F10 or a right click) has the table's commands: add
 * a row, turn on the totals row, change its style. The toolbar's Table button
 * opens the same dialog, and makes a table when the selection is not in one.
 */
import 'y11n-spreadsheet';
import { gridFromRows } from './grid-from-rows.js';
import { stack } from './stack.js';

export default function tables() {
  const revenue = '=Sales[@Units]*Sales[@Price]';
  const sheet = document.createElement('y11n-spreadsheet');
  sheet.rows = 20;
  sheet.cols = 9;
  sheet.setColumnWidths({ 6: 170, 7: 130 });
  sheet.setData(
    gridFromRows([
      ['Region', 'Product', 'Units', 'Price', 'Revenue', '', 'Revenue', '=SUM(Sales[Revenue])'],
      ['North', 'Tea', '120', '4.5', revenue, '', 'Best sale', '=MAX(Sales[Revenue])'],
      ['South', 'Tea', '95', '4.5', revenue, '', 'Units in the north', '=SUMIFS(Sales[Units],Sales[Region],"North")'],
      ['North', 'Coffee', '80', '11', revenue, '', 'Products', '=UNIQUE(Sales[Product])'],
      ['South', 'Coffee', '132', '11', revenue],
      ['North', 'Cocoa', '41', '7.25', revenue],
    ])
  );
  // Making the table recalculates the formulas that use it
  sheet.addTable({ start: { row: 0, col: 0 }, end: { row: 5, col: 4 } }, { name: 'Sales' });

  const toolbar = document.createElement('y11n-toolbar');
  toolbar.target = sheet;
  toolbar.items = 'table | filter sortAscending sortDescending | undo redo';
  return stack(toolbar, sheet);
}
