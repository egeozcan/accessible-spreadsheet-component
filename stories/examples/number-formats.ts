/**
 * A number format code says how a number is written, in the same notation as
 * in Excel: sections for positive, negative and zero numbers, colors,
 * fractions, scaling, elapsed hours. It goes into a cell's format as
 * `{ type: 'custom', code }`. The cells of a row hold the same number.
 *
 * Try it: select a number and press Ctrl+1, or choose More formats… in the
 * toolbar, to change its code with a sample of the result. Make column C
 * narrow and the numbers become `####` instead of being cut off; screen
 * readers and the formula bar still have all of them.
 */
import 'y11n-spreadsheet';
import { cellKey, formatCodeProblem } from 'y11n-spreadsheet';
import { gridFromRows } from './grid-from-rows.js';
import { stack } from './stack.js';

const FORMATS: Array<[number: string, code: string]> = [
  ['-1234.5', '#,##0.00;[Red](#,##0.00)'],
  ['1234567', '0.0,,"M"'],
  ['2.25', '# ?/?'],
  ['1.5', '[h]:mm'],
  ['46000.75', 'dddd, d mmmm yyyy'],
  ['46000.75', 'h:mm AM/PM'],
  ['0.4', '[<0.5]"low";"high"'],
  ['5550123', '000-0000'],
];

export default function numberFormats() {
  const data = gridFromRows([
    ['Number', 'Code', 'Shown'],
    ...FORMATS.map(([number, code]) => [number, code, number]),
  ]);
  FORMATS.forEach(([, code], i) => {
    // null for a code that can be read, else the reason and the position
    if (formatCodeProblem(code)) return;
    data.get(cellKey(i + 1, 2))!.format = {
      numberFormat: { type: 'custom', code },
    };
  });
  for (let col = 0; col < 3; col++) {
    data.get(cellKey(0, col))!.format = { bold: true };
  }

  const sheet = document.createElement('y11n-spreadsheet');
  sheet.rows = 14;
  sheet.cols = 6;
  sheet.setColumnWidths({ 1: 200, 2: 230 });
  sheet.setData(data);
  sheet.goTo('C2');

  const toolbar = document.createElement('y11n-toolbar');
  toolbar.target = sheet;
  toolbar.items = 'number | undo redo';
  return stack(toolbar, sheet);
}
