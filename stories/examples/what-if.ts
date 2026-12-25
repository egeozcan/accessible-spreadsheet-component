/**
 * Three ways to ask "what if?" about a loan: a data table, scenarios and goal
 * seek. The table at the right is one formula, `=TABLE(B2,B1)`, which computes
 * the payment again for every rate and term around it. `insertDataTable()`
 * writes it into a range with the values on its edges and the formula to
 * compute in its corner.
 *
 * Try it: in the toolbar's What-if menu, choose Goal seek to find the loan
 * for a payment of 1500 (set B4 to 1500 by changing B3), or Scenarios… to show
 * the best and the worst case in the cells, or to compare them on a new sheet.
 */
import 'y11n-spreadsheet';
import type { CellFormat } from 'y11n-spreadsheet';
import { gridFromRows } from './grid-from-rows.js';
import { stack } from './stack.js';

export default function whatIf() {
  const data = gridFromRows([
    ['Rate', '0.05', '', '=B4', '10', '15', '20'],
    ['Years', '10', '', '0.03'],
    ['Loan', '100000', '', '0.04'],
    ['Payment', '=-PMT(B1/12,B2*12,B3)', '', '0.05'],
    ['', '', '', '0.06'],
  ]);
  const percent: CellFormat = { numberFormat: { type: 'percent', decimals: 1 } };
  for (const key of ['0:1', '1:3', '2:3', '3:3', '4:3']) {
    data.get(key)!.format = percent;
  }

  const sheet = document.createElement('y11n-spreadsheet');
  sheet.rows = 14;
  sheet.cols = 8;
  sheet.setData(data);

  const rate = { row: 0, col: 1 };
  const years = { row: 1, col: 1 };
  // The first row of the table has terms, the first column rates
  const table = { start: { row: 0, col: 3 }, end: { row: 4, col: 6 } };
  sheet.insertDataTable(table, { row: years, col: rate });
  sheet.setRangeFormat(
    { start: { row: 1, col: 4 }, end: { row: 4, col: 6 } },
    { numberFormat: { type: 'number', decimals: 2, thousandsSep: true } }
  );

  sheet.addScenario({ name: 'Best case', cells: [{ cell: rate, value: '0.03' }] });
  sheet.addScenario({ name: 'Worst case', cells: [{ cell: rate, value: '0.07' }] });

  const toolbar = document.createElement('y11n-toolbar');
  toolbar.target = sheet;
  toolbar.items = 'whatIf | undo redo';
  return stack(toolbar, sheet);
}
