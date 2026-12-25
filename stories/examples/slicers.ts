/**
 * A slicer shows the values of a column and filters a table or a pivot table
 * by those you choose. Here two of them filter the table Sales. The total
 * uses SUBTOTAL, which counts only the rows that are shown.
 *
 * Try it: click a region, then another one with Ctrl (or Cmd). A click on
 * the only one selected shows all again. With the keyboard, Alt+Shift+J goes
 * from the grid to the next slicer, arrows move, Space chooses, Ctrl+Space
 * adds one and Escape goes back.
 */
import 'y11n-spreadsheet';
import { gridFromRows } from './grid-from-rows.js';
import { stack } from './stack.js';

export default function slicers() {
  const sheet = document.createElement('y11n-spreadsheet');
  sheet.rows = 20;
  sheet.cols = 10;
  sheet.setData(
    gridFromRows([
      ['Shown', '=SUBTOTAL(9, Sales[Amount])'],
      [],
      ['Region', 'Product', 'Amount'],
      ['North', 'Tea', '420'],
      ['South', 'Coffee', '910'],
      ['West', 'Tea', '380'],
      ['North', 'Coffee', '760'],
      ['South', 'Cocoa', '240'],
      ['West', 'Coffee', '655'],
      ['North', 'Cocoa', '310'],
    ])
  );
  sheet.addTable(
    { start: { row: 2, col: 0 }, end: { row: 9, col: 2 } },
    { name: 'Sales' }
  );

  const size = { width: 170, height: 200 };
  const region = sheet.addSlicer({
    table: 'Sales',
    field: 'Region',
    cell: { row: 2, col: 4 },
    ...size,
  });
  sheet.addSlicer({
    table: 'Sales',
    field: 'Product',
    cell: { row: 2, col: 6 },
    ...size,
  });
  sheet.setSlicerSelection(region, ['North', 'South']);

  // A choice in a slicer is a change of the table's filter
  sheet.addEventListener('filter-change', () => {
    console.log('regions', sheet.getSlicerSelection(region));
  });

  const toolbar = document.createElement('y11n-toolbar');
  toolbar.target = sheet;
  toolbar.items = 'slicer table | filter | undo redo';
  return stack(toolbar, sheet);
}
