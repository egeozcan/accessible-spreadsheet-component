/**
 * Rows grow with wrapped and large text on their own. A height set by the
 * user or with `setRowHeight()` stays as it is until the row is fitted again.
 * Rows and columns can also be hidden: here rows 5 to 7, whose numbers still
 * count in the total. The row headers show a double line where they are.
 *
 * Try it: drag the lower border of a row header, or double-click it to fit
 * the row. The double line has a button that shows the hidden rows, as
 * Ctrl+Shift+9 does with the rows around them selected; Ctrl+9 hides the
 * selected rows. Everything is in the menu of a row or column header too
 * (right click, or Shift+F10 with whole rows selected).
 */
import 'y11n-spreadsheet';
import { gridFromRows } from './grid-from-rows.js';

export default function rowHeights() {
  const data = gridFromRows([
    ['Costs', 'Amount', 'Comment'],
    ['Rent', '1200', 'Paid quarterly, the next time in April'],
    ['Travel', '340', 'Trains only. Flights are in the budget of the project'],
    ['Office', '=SUM(B5:B7)', 'Sum of the hidden rows'],
    ['Paper', '40'],
    ['Coffee', '95'],
    ['Repairs', '210'],
    ['Total', '=SUM(B2:B4)'],
  ]);
  data.get('0:0')!.format = { fontSize: 24, bold: true };
  for (const [key, cell] of data) {
    if (key.endsWith(':2')) cell.format = { wrap: true };
  }

  const sheet = document.createElement('y11n-spreadsheet');
  sheet.rows = 16;
  sheet.cols = 6;
  sheet.setColumnWidths({ 2: 170 });
  sheet.setData(data);
  sheet.setRowHeight(7, 44);
  sheet.hideRows(4, 3);

  sheet.addEventListener('row-resize', () => {
    // Only heights set by hand; fitted ones are each reader's own
    console.log('row heights', sheet.getRowHeights());
  });
  return sheet;
}
