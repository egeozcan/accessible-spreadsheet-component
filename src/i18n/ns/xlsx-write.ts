/** What only writing an Excel file reports, in English: loaded with the half that writes. The Turkish is in `xlsx-tr.ts` with the rest. */
import type { XlsxWriteStrings } from './xlsx.js';

export const xlsxWriteEn: XlsxWriteStrings = {
  'cell-lists': { one: '{count} cell that holds several values became text', other: '{count} cells that hold several values became text' },
  'read-only-cells': { one: '{count} read-only cell can be changed in the file, unless its sheet is protected', other: '{count} read-only cells can be changed in the file, unless their sheet is protected' },
  'own-functions': { one: '{count} formula uses functions that Excel does not have ({names}) and became its value', other: '{count} formulas use functions that Excel does not have ({names}) and became their values' },
  'protection-comments': 'In Excel, allowing comments on a protected sheet also allows changes to its charts and slicers',
  'local-sheets': { one: '{count} sheet has cells that are not stored with the workbook, and is empty in the file: {names}', other: '{count} sheets have cells that are not stored with the workbook, and are empty in the file: {names}' },
  'host-data': 'Data the application keeps with the workbook is not written into the file',
  'details-not-kept': 'The details to be kept are not in the file, as a name is another one there',
  renamed: { one: '{count} name is another one in the file, as Excel does not allow it: {names}', other: '{count} names are others in the file, as Excel does not allow them: {names}' },
  'pivot-details': { one: 'The name of {count} pivot table, its style or its number formats for new cells are not in the file: {names}', other: 'The names of {count} pivot tables, their style or their number formats for new cells are not in the file: {names}' },
  'fixed-sources': { one: '{count} chart, sparkline or rule now refers to cells, where it named a table, a name or a formula', other: '{count} charts, sparklines or rules now refer to cells, where they named a table, a name or a formula' },
};
