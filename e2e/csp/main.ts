/**
 * The page `csp.spec.ts` serves, built with `vite build`, under
 * `style-src 'self'`: it shows everything that sets inline styles (column
 * widths, frozen panes, virtual-scroll spacers, conditional-format bars,
 * meters and icons, sheet tabs, toolbar color indicators, the rule manager,
 * co-editors' outlines and name tags, validation dropdowns, input
 * messages and marks of invalid cells, comments, tables, pivot
 * tables, charts, sparklines and slicers, the dialogs of the what-if analysis,
 * number formats, borders, fonts, indents and merged cells).
 */
import './page.css';
import '../../src/index.js';
import type { GridData, Y11nSpreadsheet } from '../../src/index.js';

const sheet = document.querySelector('y11n-spreadsheet') as Y11nSpreadsheet;
const data: GridData = new Map();
for (let r = 0; r < 12; r++) {
  const value = String((r * 7) % 23);
  data.set(`${r}:0`, { rawValue: value, displayValue: value, type: 'number' });
  data.set(`${r}:1`, { rawValue: value, displayValue: value, type: 'number' });
  data.set(`${r}:2`, { rawValue: value, displayValue: value, type: 'number' });
}
data.set('0:3', { rawValue: 'Colored', displayValue: 'Colored', type: 'text', format: { textColor: '#c00000', backgroundColor: '#ffff00' } });

// Borders, fonts, indents, a format that fills its cell and one that is too wide for it
data.set('2:3', { rawValue: '-7.5', displayValue: '-7.5', type: 'number', format: { numberFormat: { type: 'custom', code: '_-$* #,##0.00_-;[Red]-$* #,##0.00_-' }, borders: { top: { style: 'thick', color: '#c00000' }, bottom: { style: 'double' } } } });
data.set('3:3', { rawValue: 'Font', displayValue: 'Font', type: 'text', format: { fontFamily: 'Georgia', indent: 2 } });
data.set('4:3', { rawValue: '45000', displayValue: '45000', type: 'number', format: { numberFormat: { type: 'custom', code: 'dddd, d mmmm yyyy' } } });

const range = (col: number) => ({ start: { row: 0, col }, end: { row: 11, col } });
sheet.setColumnWidth(1, 140);
sheet.addConditionalFormat({ range: range(0), condition: { type: 'dataBar' } });
sheet.addConditionalFormat({
  range: range(1),
  condition: { type: 'colorScale', min: { type: 'min', color: '#f8696b' }, max: { type: 'max', color: '#63be7b' } },
});
sheet.addConditionalFormat({ range: range(2), condition: { type: 'iconSet', icons: 'arrows3' } });
sheet.setData(data);
sheet.freezePanes(1, 1);
sheet.addSheet('Second');
// A table, a pivot table, every type of chart and sparklines
const rows = [['Quarter', 'Revenue', 'Cost'], ['Q1', '8', '5'], ['Q2', '9', '6'], ['Q3', '7', '6'], ['Q4', '12', '7']];
sheet.addSheet('Objects', { data: new Map(rows.flatMap((cells, r) => cells.map((rawValue, c) => [`${r}:${c}`, { rawValue, displayValue: rawValue, type: 'text' as const }]))) });
sheet.addTable({ start: { row: 0, col: 0 }, end: { row: 4, col: 2 } }, { name: 'Sales', sheet: 'Objects' });
sheet.addSparklines({ sheet: 'Objects', range: { start: { row: 1, col: 3 }, end: { row: 4, col: 3 } }, source: 'B2:C2', type: 'column' });
sheet.insertPivotTable({ source: 'Sales', rows: [{ field: 'Quarter' }], values: [{ field: 'Revenue', summary: 'sum' }] }, { sheet: 'Objects', cell: { row: 6, col: 0 } });
for (const [i, type] of (['column', 'bar', 'line', 'area', 'pie', 'doughnut', 'scatter', 'combo'] as const).entries()) {
  sheet.addChart({ sheet: 'Objects', type, source: 'Sales', cell: { row: 1 + Math.floor(i / 3) * 6, col: 4 + (i % 3) * 2 }, width: 200, height: 150 });
}
sheet.addSlicer({ sheet: 'Objects', table: 'Sales', field: 'Quarter', cell: { row: 7, col: 1 }, columns: 2 });
sheet.addScenario({ sheet: 'Objects', name: 'Best', comment: 'More of each', cells: [{ cell: { row: 1, col: 1 }, value: '20' }] });
sheet.activateSheet('Sheet1');
// Co-editors: one in the frozen corner, two on the same scrolled cell
const first = sheet.getSheetId('Sheet1');
sheet.validationRules = [{ sheet: first, range: range(3), type: 'list', values: ['Colored', 'Plain'] }];
// Stored validation: an input message beside the active cell, a list, and a value that breaks its rule
sheet.addValidation({ ranges: [{ start: { row: 5, col: 4 }, end: { row: 5, col: 4 } }], type: 'list', values: ['Pen', 'Ink'], prompt: { title: 'Things', text: 'Pick one' } });
sheet.addValidation({ ranges: [{ start: { row: 1, col: 2 }, end: { row: 1, col: 2 } }], type: 'whole', operator: 'greaterThan', formula1: '=50' });
sheet.addComment({ row: 6, col: 4 }, 'A comment');
// Merged cells, one over the edge of the frozen column, with a value under it
sheet.mergeCells({ start: { row: 8, col: 3 }, end: { row: 9, col: 4 } }, { center: true });
sheet.mergeCells({ start: { row: 14, col: 0 }, end: { row: 15, col: 1 } });
sheet.fromCSV('under', { start: { row: 15, col: 1 } });
sheet.collaborators = [
  { id: 'ana', name: 'Ana', color: '#0b57d0', sheet: first, activeCell: '0:0' },
  { id: 'bo', name: 'Bo', sheet: first, activeCell: '2:1', editing: true },
  { id: 'cem', name: 'Cem', color: '#146c2e', sheet: first, activeCell: '2:1' },
];
sheet.goTo('D1');
