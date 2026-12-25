/**
 * A cell can hold several lines. In the data a line break is `\n`, and the
 * format `wrap` shows it; the row grows with the text.
 *
 * Try it: press F2 on B4, go to the end and press Alt+Enter: a new line
 * starts, in the formula bar too. Enter commits, and wrapping is turned on
 * for the cell. Up and Down go between the lines while you edit.
 */
import type { CellChangeDetail } from 'y11n-spreadsheet';
import 'y11n-spreadsheet';
import { gridFromRows } from './grid-from-rows.js';
import { stack } from './stack.js';

export default function lineBreaks() {
  const sheet = document.createElement('y11n-spreadsheet');
  sheet.rows = 12;
  sheet.cols = 6;
  sheet.setColumnWidths({ 0: 110, 1: 200 });

  const data = gridFromRows([
    ['Customer', 'Address'],
    ['Ada Lind', '12 Harbour Road\nBergen\nNorway'],
    ['Joao Reis', 'Rua da Prata 80\nLisbon'],
    ['Mia Novak', '5 Mill Street'],
  ]);
  for (const key of ['1:1', '2:1']) {
    data.get(key)!.format = { wrap: true };
  }
  sheet.setData(data);

  sheet.addEventListener('cell-change', (e) => {
    const { cellId, value } = (e as CustomEvent<CellChangeDetail>).detail;
    console.log(cellId, value.split('\n'));
  });

  sheet.goTo('B4');

  const toolbar = document.createElement('y11n-toolbar');
  toolbar.target = sheet;
  toolbar.items = 'wrap verticalAlign | undo redo';
  return stack(toolbar, sheet);
}
