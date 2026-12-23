/**
 * `npm run bench`: non-gating benchmark for headless workbook load,
 * recalculation, render, single-cell edit and Data Sheet refresh (W1.5).
 */
import { test } from 'vitest';
import { FormulaEngine, HeadlessWorkbook, type Workbook, type WorkbookCell } from '../../engine.js';
import type { GridData } from '../../types.js';

function buildDataSheet(rows: number, cols: number, seed: number): Record<string, WorkbookCell> {
  const cells: Record<string, WorkbookCell> = {};
  for (let r = 0; r < rows; r++) {
    cells[`${r}:0`] = { rawValue: `ROW-${r}` };
    for (let c = 1; c < cols; c++) {
      cells[`${r}:${c}`] = { rawValue: String(((r + 1) * (c + seed)) % 10_000) };
    }
  }
  return cells;
}

function buildWorkload(
  sheetCount: number,
  rowsPerSheet: number,
  cols: number,
  formulaCount: number
): {
  wb: Workbook;
  sheetCells: Record<string, Record<string, WorkbookCell>>;
} {
  const sheets: Workbook['sheets'] = [];
  const sheetCells: Record<string, Record<string, WorkbookCell>> = {};
  for (let s = 0; s < sheetCount; s++) {
    const id = `data${s}`;
    sheets.push({ id, name: `Data${s}`, rows: rowsPerSheet, cols, local: true, cells: {} });
    sheetCells[id] = buildDataSheet(rowsPerSheet, cols, s + 1);
  }
  const summary: Record<string, WorkbookCell> = {};
  for (let i = 0; i < formulaCount; i++) {
    const s = i % sheetCount;
    const r = (i * 13) % rowsPerSheet;
    summary[`${i}:0`] = { rawValue: `=SUM(Data${s}!B${r + 1}:J${Math.min(rowsPerSheet, r + 10)})` };
    summary[`${i}:1`] = { rawValue: `=SUM(Data${s}!B:B)` };
  }
  sheets.push({ id: 'summary', name: 'Summary', rows: Math.max(100, formulaCount + 10), cols: 10, cells: summary });
  return { wb: { format: 'y11n-workbook', version: 1, sheets }, sheetCells };
}

const { wb, sheetCells } = buildWorkload(4, 5_000, 10, 600);
const loaded = HeadlessWorkbook.load(wb, { sheetCells });
const refreshedData = buildDataSheet(5_000, 10, 99);

const editEngine = new FormulaEngine();
const editData: GridData = new Map();
for (let r = 0; r < 10_000; r++) {
  editData.set(`${r}:0`, { rawValue: String(r), displayValue: String(r), type: 'number' });
}
editData.set('0:1', { rawValue: '=SUM(A:A)', displayValue: '', type: 'text' });
editEngine.setSheetSize(10_000, 10);
editEngine.setData(editData);
editEngine.recalculate();
let toggle = 0;

// A table of 100,000 rows: a column's total, a grouping, and a cell of it edited
const tableEngine = new FormulaEngine();
const tableData: GridData = new Map();
['Region', 'Amount'].forEach((name, col) => tableData.set(`0:${col}`, { rawValue: name, displayValue: name, type: 'text' }));
for (let r = 1; r <= 100_000; r++) {
  const region = `Region ${r % 50}`;
  tableData.set(`${r}:0`, { rawValue: region, displayValue: region, type: 'text' });
  tableData.set(`${r}:1`, { rawValue: String(r), displayValue: String(r), type: 'number' });
}
tableData.set('0:4', { rawValue: '=SUM(Sales[Amount])', displayValue: '', type: 'text' });
tableEngine.setSheetSize(100_001, 20);
tableEngine.setData(tableData);
tableEngine.setTables([
  {
    id: 't',
    name: 'Sales',
    range: { start: { row: 0, col: 0 }, end: { row: 100_000, col: 1 } },
    totalsRow: false,
    style: { name: 'plain', bandedRows: false, bandedColumns: false, firstColumn: false, lastColumn: false },
  },
]);
tableEngine.recalculate();

test('Tables and GROUPBY (100,000 rows)', async ({ bench }) => {
  await bench.compare(
    bench('edit one cell under SUM(Sales[Amount])', () => {
      toggle++;
      tableData.set('500:1', { rawValue: String(toggle), displayValue: String(toggle), type: 'number' });
      tableEngine.recalculateAffected(['500:1']);
    }),
    bench('GROUPBY into 50 groups', () => {
      tableEngine.evaluateValue('=GROUPBY(Sales[Region],Sales[Amount],SUM)');
    })
  );
}, 300_000);

test('HeadlessWorkbook & FormulaEngine (W1.5)', async ({ bench }) => {
  await bench.compare(
    bench('load + recalculate (4 x 5k x 10 data sheets + 1200 formulas)', () => {
      HeadlessWorkbook.load(wb, { sheetCells });
    }),
    bench('render summary sheet (1200 formulas)', () => {
      loaded.cells('summary');
    }),
    bench('refresh one Data Sheet (5k x 10)', () => {
      loaded.setSheetCells('data0', refreshedData);
    }),
    bench('single-cell edit on 10k-row sheet with whole-column SUM', () => {
      toggle++;
      editData.set('500:0', { rawValue: String(toggle), displayValue: String(toggle), type: 'number' });
      editEngine.recalculateAffected(['500:0']);
    })
  );
}, 300_000);
