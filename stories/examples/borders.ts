/**
 * Borders, fonts and indents are part of a cell's `format`. A line between
 * two cells can be given to either of them, and where both have one the
 * heavier is drawn. `borderPreset()` gives the borders of a whole range, here
 * thin lines everywhere and a thicker frame.
 *
 * Try it: select some cells and use the toolbar's Borders button, or its menu
 * for the other choices. Ctrl+1 opens the Format cells dialog, with line
 * styles and colors under Border. Then choose Describe cell in the cell menu
 * (Shift+F10) to hear or read how the active cell is formatted.
 */
import 'y11n-spreadsheet';
import { borderPreset, mergeFormat } from 'y11n-spreadsheet';
import { gridFromRows } from './grid-from-rows.js';
import { stack } from './stack.js';

export default function borders() {
  const data = gridFromRows([
    ['Quote', '', ''],
    ['Item', 'Hours', 'Price'],
    ['Design', '24', '=B3*80'],
    ['Review', '6', '=B4*80'],
    ['Total', '=SUM(B3:B4)', '=SUM(C3:C4)'],
  ]);
  data.get('0:0')!.format = { fontFamily: 'Georgia, serif', fontSize: 24 };
  for (const key of ['2:0', '3:0']) data.get(key)!.format = { indent: 1 };

  const table = { start: { row: 1, col: 0 }, end: { row: 4, col: 2 } };
  const lines = [
    borderPreset(table, 'all', { style: 'thin', color: '#5f6368' }),
    borderPreset(table, 'outline', { style: 'medium' }),
  ];
  for (const sides of lines) {
    for (const [key, change] of sides) {
      const cell = data.get(key);
      if (cell) cell.format = mergeFormat(cell.format, { borders: change });
    }
  }
  for (let col = 0; col <= 2; col++) {
    const cell = data.get(`4:${col}`)!;
    cell.format = mergeFormat(cell.format, {
      bold: true,
      borders: { top: { style: 'double' } },
    });
  }

  const sheet = document.createElement('y11n-spreadsheet');
  sheet.rows = 12;
  sheet.cols = 6;
  sheet.setData(data);

  const toolbar = document.createElement('y11n-toolbar');
  toolbar.target = sheet;
  toolbar.items = 'fontFamily fontSize | borders backgroundColor | undo redo';
  return stack(toolbar, sheet);
}
