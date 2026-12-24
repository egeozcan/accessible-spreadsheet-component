/**
 * Validation rules are part of the workbook: users can make them (the
 * toolbar's Data validation button, or Alt+Shift+D) and your code can with
 * `addValidation()`. A rule can offer a list, limit numbers, dates and text
 * lengths, or be a formula that has to be true.
 *
 * Here Status is a list with a dropdown, Hours takes whole numbers from 1 to
 * 40 and shows what it expects, and a Task can't be used twice; that rule
 * only warns. The 60 was there before its rule and is marked as not valid.
 *
 * Try it: Alt+Down opens the list. Type 99 as hours and press Enter: the
 * editor stays open with the reason. Next invalid cell in the menu
 * (Alt+Shift+D) goes to the 60.
 */
import 'y11n-spreadsheet';
import type { SelectionRange } from 'y11n-spreadsheet';
import { gridFromRows } from './grid-from-rows.js';
import { stack } from './stack.js';

/** Rows 2 to 30 of a column */
const column = (col: number): SelectionRange => ({
  start: { row: 1, col },
  end: { row: 29, col },
});

export default function dataValidation() {
  const sheet = document.createElement('y11n-spreadsheet');
  sheet.rows = 30;
  sheet.cols = 6;
  sheet.setData(
    gridFromRows([
      ['Task', 'Status', 'Hours'],
      ['Draft', 'Done', '12'],
      ['Review', 'Open', '60'],
      ['Publish', 'Open'],
    ])
  );

  sheet.addValidation({
    ranges: [column(0)],
    type: 'custom',
    formula1: '=COUNTIF($A$2:$A$30,A2)=1',
    error: { style: 'warning', text: 'There is a task with this name.' },
  });
  sheet.addValidation({
    ranges: [column(1)],
    type: 'list',
    values: ['Open', 'Waiting', 'Done'],
  });
  sheet.addValidation({
    ranges: [column(2)],
    type: 'whole',
    operator: 'between',
    formula1: '=1',
    formula2: '=40',
    prompt: { title: 'Hours', text: 'A whole number from 1 to 40' },
  });

  const toolbar = document.createElement('y11n-toolbar');
  toolbar.target = sheet;
  toolbar.items = 'validation | undo redo';
  return stack(toolbar, sheet);
}
