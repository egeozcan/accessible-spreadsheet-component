/**
 * `locale = 'tr-TR'` shows and reads everything the way a Turkish reader
 * writes it: `1.234,56`, `%15`, `30.11.2026`, `₺1.200`, and formulas with
 * Turkish punctuation, `=SUM(B2:B4;1,5)` (function names stay English).
 * The grid's own text, its announcements and the toolbar are in Turkish.
 *
 * What is stored does not change: `getData()`, `getWorkbook()` and every
 * event carry canonical values (`1234.56`, `=SUM(B2:B4,1.5)`), so readers
 * in different locales and a server share one workbook.
 *
 * `calcLocale` is different: it belongs to the workbook, not the reader.
 * With `'tr-TR'`, text inside formulas is read and written the Turkish way
 * (`VALUE("1,5")`, `"Toplam: "&B5`, `UPPER("istanbul")` is `İSTANBUL`), and
 * every reader and the server compute the same results.
 */
import 'y11n-spreadsheet';
import { gridFromRows } from './grid-from-rows.js';
import { stack } from './stack.js';

export default function turkish() {
  const sheet = document.createElement('y11n-spreadsheet');
  sheet.rows = 10;
  sheet.cols = 5;
  sheet.locale = 'tr-TR';
  sheet.calcLocale = 'tr-TR';
  const data = gridFromRows([
    ['Ürün', 'Tutar', 'Tarih'],
    ['Kağıt', '1234.56', '46356'],
    ['Toner', '89.9', '46357'],
    ['Etiket', '12.5', '46358'],
    ['Toplam', '=SUM(B2:B4)', ''],
    ['Not', '="Toplam: "&B5', '=UPPER("istanbul")'],
  ]);
  // Formats go in the data, so they are not an undo step
  for (let row = 1; row <= 4; row++) {
    const amount = data.get(`${row}:1`);
    if (amount) amount.format = { numberFormat: { type: 'currency', decimals: 2, currencySymbol: '₺' } };
    const date = data.get(`${row}:2`);
    if (date) date.format = { numberFormat: { type: 'date', datePattern: 'DD.MM.YYYY' } };
  }
  sheet.setData(data);

  const toolbar = document.createElement('y11n-toolbar');
  toolbar.target = sheet;
  toolbar.items = 'history bold italic numberFormat';
  return stack(toolbar, sheet);
}
