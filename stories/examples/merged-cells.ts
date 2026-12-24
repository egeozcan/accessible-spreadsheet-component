/**
 * Merged cells are one cell to the keyboard, the pointer and a screen
 * reader. `mergeCells()` keeps the first value and clears the others without
 * asking; users are asked before that happens.
 *
 * Try it: move onto "First half" from Mar with the Up key and go on with
 * Up and Down: you stay in the column you came from. Select B6:C6 and choose
 * Merge cells in the toolbar: a dialog says what would be cleared.
 */
import 'y11n-spreadsheet';
import { gridFromRows } from './grid-from-rows.js';
import { stack } from './stack.js';

export default function mergedCells() {
  const sheet = document.createElement('y11n-spreadsheet');
  sheet.rows = 16;
  sheet.cols = 8;
  sheet.setColumnWidths({ 0: 90, 1: 80, 2: 80, 3: 80, 4: 80 });
  sheet.setData(
    gridFromRows([
      ['Visitors by city'],
      ['City', 'First half', '', 'Second half', ''],
      ['', 'Jan', 'Mar', 'Jul', 'Sep'],
      ['Lisbon', '1200', '1450', '3100', '2600'],
      ['Oslo', '640', '700', '1900', '980'],
      ['Prague', '2100', '2350', '2900', '2700'],
    ])
  );

  const cells = (top: number, left: number, bottom: number, right: number) => ({
    start: { row: top, col: left },
    end: { row: bottom, col: right },
  });
  sheet.mergeCells(cells(0, 0, 0, 4), { center: true });
  sheet.mergeCells(cells(1, 1, 1, 2), { center: true });
  sheet.mergeCells(cells(1, 3, 1, 4), { center: true });
  sheet.mergeCells(cells(1, 0, 2, 0));

  sheet.addEventListener('merge-change', () => {
    console.log('merged', sheet.getMergedRanges());
  });

  sheet.goTo('C3');

  const toolbar = document.createElement('y11n-toolbar');
  toolbar.target = sheet;
  toolbar.items = 'merge textAlign | borders | undo redo';
  return stack(toolbar, sheet);
}
