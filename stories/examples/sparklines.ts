/**
 * `addSparklines()` draws a small chart in each cell of a range. `source` is
 * the data of the first cell; for the others it moves along, as a filled
 * formula does. The cell keeps its value: a sparkline is drawn behind it.
 *
 * Each cell says what its line shows: "Sparkline, 6 points, from 12 to 31,
 * highest 31, lowest 9".
 */
import 'y11n-spreadsheet';
import { gridFromRows } from './grid-from-rows.js';
import { stack } from './stack.js';

export default function sparklines() {
  const sheet = document.createElement('y11n-spreadsheet');
  sheet.rows = 10;
  sheet.cols = 10;
  sheet.setColumnWidths({ 7: 140, 8: 140, 9: 140 });
  sheet.setData(
    gridFromRows([
      ['Shop', 'Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Trend', 'Months', 'Up or down'],
      ['Berlin', '12', '9', '14', '22', '27', '31'],
      ['Lisbon', '25', '24', '19', '18', '12', '10'],
      ['Oslo', '8', '16', '9', '17', '11', '18'],
    ])
  );
  const column = (col: number) => ({ start: { row: 1, col }, end: { row: 3, col } });
  sheet.addSparklines({ range: column(7), source: 'B2:G2', type: 'line', markers: true });
  sheet.addSparklines({ range: column(8), source: 'B2:G2', type: 'column', axis: 'group' });
  sheet.addSparklines({ range: column(9), source: 'C2:G2-B2:F2', type: 'winLoss' });

  const toolbar = document.createElement('y11n-toolbar');
  toolbar.target = sheet;
  toolbar.items = 'sparklines chart | undo redo';
  return stack(toolbar, sheet);
}
