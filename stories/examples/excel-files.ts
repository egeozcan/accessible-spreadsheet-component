/**
 * `y11n-spreadsheet/xlsx` reads and writes `.xlsx` files in the browser. It is
 * a separate entry, so a page that doesn't use it doesn't load it.
 *
 * Both functions give a `report` of what was lost or changed on the way, in
 * sentences for the person who chose the file. Show it.
 *
 * Try it: press Save as .xlsx, or open a file of your own. It is read on this
 * page and sent nowhere.
 */
import 'y11n-spreadsheet';
import { XlsxError, readXlsx, writeXlsx } from 'y11n-spreadsheet/xlsx';
import type { XlsxReportEntry } from 'y11n-spreadsheet/xlsx';
import { gridFromRows } from './grid-from-rows.js';
import { stack } from './stack.js';

const XLSX =
  'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

export default function excelFiles() {
  const sheet = document.createElement('y11n-spreadsheet');
  sheet.rows = 30;
  sheet.cols = 10;
  sheet.setData(
    gridFromRows([
      ['Item', 'Price', 'Pieces', 'Total'],
      ['Paper', '4.5', '10', '=B2*C2'],
      ['Toner', '62', '2', '=B3*C3'],
    ])
  );

  const status = document.createElement('div');
  status.setAttribute('role', 'status');
  const show = (what: string, report: XlsxReportEntry[]) => {
    const lost = report.filter((entry) => entry.severity !== 'info');
    const messages = lost.map((entry) => entry.message);
    status.textContent = [what, ...messages].join('. ');
  };

  const open = document.createElement('input');
  open.type = 'file';
  open.accept = '.xlsx';
  open.addEventListener('change', async () => {
    const [file] = open.files!;
    if (!file) return;
    try {
      const { workbook, activeSheet, report } = await readXlsx(file);
      sheet.loadWorkbook(workbook);
      sheet.activeSheet = activeSheet;
      show(`Opened ${file.name}`, report);
    } catch (error) {
      if (!(error instanceof XlsxError)) throw error;
      status.textContent = error.message; // "This is not an .xlsx file"
    }
  });
  const label = document.createElement('label');
  label.append('Open an .xlsx file: ', open);

  const save = document.createElement('button');
  save.type = 'button';
  save.textContent = 'Save as .xlsx';
  save.addEventListener('click', async () => {
    const { bytes, report } = await writeXlsx(sheet.getWorkbook(), {
      activeSheet: sheet.activeSheet,
    });
    const link = document.createElement('a');
    const blob = new Blob([bytes as BlobPart], { type: XLSX });
    link.href = URL.createObjectURL(blob);
    link.download = 'workbook.xlsx';
    link.click();
    URL.revokeObjectURL(link.href);
    show('Saved workbook.xlsx', report);
  });

  const bar = document.createElement('div');
  bar.style.cssText =
    'display: flex; flex-wrap: wrap; gap: 8px 16px; padding: 8px 12px; font: 14px system-ui;';
  status.style.cssText = 'flex-basis: 100%; min-height: 1.5em;';
  bar.append(label, save, status);
  return stack(bar, sheet);
}
