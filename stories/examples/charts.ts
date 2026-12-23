/**
 * `addChart()` draws a range, a table, a pivot table or any formula. The chart
 * follows its data, also when rows are inserted or the table grows.
 *
 * A chart is not only a picture: it has a description in words, "Show as
 * table" gives its values as a table, and its points can be read one by one.
 * Series differ by pattern, dash and marker as well as by color.
 *
 * Try it: Alt+Shift+J goes to the next chart. Arrow keys move between points
 * and series, H and L go to the highest and lowest, Enter goes to the cell
 * behind the point, T shows the table and Escape goes back to the grid. The
 * chart's buttons change, move and resize it, with the keyboard too.
 */
import 'y11n-spreadsheet';
import { gridFromRows } from './grid-from-rows.js';
import { stack } from './stack.js';

export default function charts() {
  const sheet = document.createElement('y11n-spreadsheet');
  sheet.rows = 40;
  sheet.cols = 14;
  sheet.setData(
    gridFromRows([
      ['Month', 'Income', 'Costs', 'Margin'],
      ['January', '5200', '4100', '=1-C2/B2'],
      ['February', '5900', '4300', '=1-C3/B3'],
      ['March', '6100', '4700', '=1-C4/B4'],
      ['April', '5700', '4600', '=1-C5/B5'],
      ['May', '6800', '4900', '=1-C6/B6'],
      ['June', '7400', '5000', '=1-C7/B7'],
    ])
  );
  sheet.setRangeFormat(
    { start: { row: 1, col: 3 }, end: { row: 6, col: 3 } },
    { numberFormat: { type: 'percent', decimals: 0 } }
  );

  sheet.addChart({
    type: 'combo',
    source: 'A1:D7',
    title: 'Income, costs and margin',
    alt: 'The margin grows from a fifth to a third in half a year.',
    series: [{ type: 'column' }, { type: 'column' }, { type: 'line', axis: 'secondary' }],
    cell: { row: 0, col: 5 },
    width: 560,
    height: 320,
  });

  const toolbar = document.createElement('y11n-toolbar');
  toolbar.target = sheet;
  toolbar.items = 'chart sparklines | undo redo';
  return stack(toolbar, sheet);
}
