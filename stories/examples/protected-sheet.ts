/**
 * `setSheetProtection()` protects a sheet: every cell is locked except the
 * ones `setCellsUnlocked()` marks, here the quantities and the discount.
 * Users can type there and nowhere else; inserting and hiding rows, sorting
 * locked cells and changing conditional formats are refused, and the toolbar
 * and the menu disable what the selection does not allow. Filtering stays
 * allowed unless `{ allowFilter: false }`; commenting is allowed with
 * `{ allowComments: true }`. The Rates sheet is protected with no
 * unlocked cells, so the whole grid is read-only there, and
 * `structureProtected` keeps sheets from being added, renamed or deleted.
 * A lock on a tab marks a protected sheet.
 *
 * Protection is for the user interface, with no password: programmatic
 * calls are not restricted, and a host that must enforce it does so on its
 * server. `--ls-unlocked-cell-bg` tints the cells that can be changed.
 */
import 'y11n-spreadsheet';
import { gridFromRows } from './grid-from-rows.js';
import { stack } from './stack.js';

export default function protectedSheet() {
  const sheet = document.createElement('y11n-spreadsheet');
  sheet.rows = 12;
  sheet.cols = 6;
  sheet.style.setProperty('--ls-unlocked-cell-bg', '#fff8d6');
  sheet.setData(
    gridFromRows([
      ['Item', 'Unit price', 'Quantity', 'Total'],
      ['Paper', '=Rates!B1', '10', '=B2*C2'],
      ['Toner', '=Rates!B2', '2', '=B3*C3'],
      ['Labels', '=Rates!B3', '5', '=B4*C4'],
      ['Discount', '', '0.1', '=-SUM(D2:D4)*C5'],
      ['To pay', '', '', '=SUM(D2:D5)'],
    ])
  );
  sheet.addSheet('Rates', {
    data: gridFromRows([
      ['Paper', '4.5'],
      ['Toner', '62'],
      ['Labels', '3.2'],
    ]),
  });

  // The quantities and the discount are the input cells
  sheet.setCellsUnlocked({ start: { row: 1, col: 2 }, end: { row: 4, col: 2 } }, true);
  sheet.setSheetProtection('Sheet1', {});
  sheet.setSheetProtection('Rates', {});
  sheet.structureProtected = true;
  sheet.goTo('C2');

  const toolbar = document.createElement('y11n-toolbar');
  toolbar.target = sheet;
  toolbar.items = 'history clipboard bold italic insert sortAscending filter';
  return stack(toolbar, sheet);
}
