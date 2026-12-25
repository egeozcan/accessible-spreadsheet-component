#!/usr/bin/env node
/**
 * Opens files of the built converter in other programs. LibreOffice has to
 * calculate the same values from the formulas alone (the values in the file are
 * taken out first) and to save them so that they read back the same; openpyxl
 * has to find the values, styles, tables, rules, names and charts. Needs
 * `soffice`, and `python3` with openpyxl. Run after `npm run build`; not part of CI.
 *
 * Only functions LibreOffice 24.2 has are used: `XLOOKUP`, `SORT`, `LET` and
 * others it does not know prove nothing here.
 */
import { spawnSync } from 'node:child_process';
import { mkdtempSync, mkdirSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';

const { readXlsx, writeXlsx } = await import('y11n-spreadsheet/xlsx');
const { HeadlessWorkbook, parseWorkbook } = await import('y11n-spreadsheet/engine');

const number = (decimals) => ({ numberFormat: { type: 'number', decimals } });
const range = (r1, c1, r2, c2) => ({ start: { row: r1, col: c1 }, end: { row: r2, col: c2 } });
const anchor = (row, col) => ({ row, col, dx: 4, dy: 6, width: 480, height: 280 });

const FORMULAS = [
  '=SUM(B2:B7)', '=AVERAGE(C2:C7)*2', '=SUMIFS(C2:C7,A2:A7,"North")', '=COUNTIF(A:A,"South")', '=VLOOKUP("Pen",D2:E7,2,FALSE)', '=INDEX(B2:B7,MATCH(MAX(C2:C7),C2:C7,0))',
  '=IF(B2>10,"big","small")&" "&TEXT(B2,"0.00")', '=IFERROR(1/0,"none")', '=1/0', '=NA()', '=ROUND(PI(),4)', '=-2^2', '=50%*200', '=DATE(2026,2,28)+1', '=YEAR(G2)', '=UPPER(LEFT(D2,2))', '=AND(B2>1,NOT(C2>1000))',
  '=SUMPRODUCT(B2:B7,C2:C7)', "='Other sheet'!A1*2", '=Rate*100', '=SUM(Sales[Price])', '=SUBTOTAL(109,B2:B7)', '=TEXTJOIN(", ",TRUE,D2:D4)', '=STDEV(C2:C7)', '=PMT(0.05/12,24,-1000)', '=EDATE(G2,1)', '=LEN("a""b")', '=MOD(-7,3)',
  '="0012"', '=ROWS(B:B)>5',
];
const ROWS = [['North', 12, 3.5, 'Pen', 4], ['South', 7, 12.25, 'Ink', 9], ['North', 31, 1, 'Cap', 2], ['West', 4, 99.99, 'Nib', 7], ['South', 15, 20, 'Box', 1], ['North', 1, 8, 'Lid', 3]];

/** With a data table: what A1*A2 is for other values of both */
const OTHER = Object.fromEntries([['0:0', '21'], ['1:0', '3'], ['3:0', '=A1*A2'], ['3:1', '1'], ['3:2', '2'], ['4:0', '10'], ['5:0', '20'], ['4:1', '=TABLE(A1,A2)']].map(([key, rawValue]) => [key, { rawValue }]));
/** LibreOffice saves it as a function that only it has */
const inDataTable = (sheet, ref) => sheet === 'Other sheet' && ['B5', 'C5', 'B6', 'C6'].includes(ref);

/** Everything that is not in cells: sizes, hidden rows and columns, merged cells, a table's filter, slicers, validation, comments, scenarios */
function extras() {
  const cells = { '0:0': { rawValue: 'Under one title', format: { textAlign: 'center' } } };
  [['Item', 'Kind', 'Count'], ['Pen', 'Red', '1'], ['Ink', 'Blue', '2'], ['Cap', 'Red', '3'], ['Nib', 'Blue', '4']].forEach((row, r) => row.forEach((rawValue, c) => (cells[`${r + 2}:${c}`] = { rawValue })));
  const ann = { id: 'ann@example.com', name: 'Ann' };
  const at = (cell, id, text, more = {}) => ({ id, cell, author: ann, text, at: '2026-03-01T10:00:00Z', ...more });
  const stop = { style: 'stop', title: 'No', text: 'Not <that>' };
  return {
    id: 'extras', name: 'Extras', rows: 60, cols: 14, cells,
    colWidths: { 1: 180 }, defaultColWidth: 90, rowHeights: { 0: 40, 9: 60 }, defaultRowHeight: 24, hiddenRows: [[11, 12]], hiddenCols: [[4, 5]],
    merges: [{ id: 'm1', range: range(0, 0, 0, 2) }, { id: 'm2', range: range(14, 0, 15, 1) }],
    tables: [{ id: 'goods', name: 'Goods', range: range(2, 0, 6, 2), totalsRow: false, style: { name: 'green', bandedRows: true, bandedColumns: false, firstColumn: false, lastColumn: false } }],
    filter: { range: range(2, 0, 6, 2), columns: [{ col: 1, values: ['Red'] }] },
    slicers: [{ id: 's1', source: { table: 'goods' }, field: '=Goods[Kind]', title: 'Kinds', anchor: { row: 2, col: 7, dx: 0, dy: 0, width: 200, height: 200 }, columns: 1, sort: 'ascending' }],
    validations: [
      { id: 'v1', ranges: [range(3, 1, 6, 1), range(9, 1, 9, 1)], type: 'list', values: ['Red', 'Blue'], error: stop, prompt: { title: 'Kind', text: 'Pick one' } },
      { id: 'v2', ranges: [range(3, 2, 6, 2)], type: 'whole', operator: 'greaterThan', formula1: '=0', error: { style: 'warning' } },
      { id: 'v3', ranges: [range(9, 0, 9, 0)], type: 'list', formula1: "='Data'!$D$2:$D$7" },
      { id: 'v4', ranges: [range(10, 0, 10, 2)], type: 'custom', formula1: '=A11<>"x"', ignoreBlank: false },
      { id: 'v5', ranges: [range(13, 0, 13, 0)], type: 'date', formula1: '=46023', formula2: '=46387' },
    ],
    comments: [at({ row: 3, col: 0 }, 'c1', 'Is this right?'), at({ row: 3, col: 0 }, 'c2', 'Yes & no', { parent: 'c1', at: '2026-03-01T11:00:00Z' }), at({ row: 9, col: 3 }, 'c3', 'Done', { resolved: true })],
    scenarios: [{ id: 'x', name: 'Best', comment: 'Hopes', cells: [{ cell: { row: 3, col: 2 }, value: '100' }, { cell: { row: 4, col: 2 }, value: '200' }] }],
  };
}

function workbook() {
  const cells = { '0:6': { rawValue: 'Dates' }, '1:6': { rawValue: '46027', format: { numberFormat: { type: 'date', datePattern: 'YYYY-MM-DD' } } }, '2:6': { rawValue: '46027.5', format: { numberFormat: { type: 'date', datePattern: 'DD/MM/YYYY HH:mm' } } } };
  ['Region', 'Count', 'Price', 'Item', 'Rank'].forEach((h, c) => (cells[`0:${c}`] = { rawValue: h, format: { bold: true, backgroundColor: '#ddeeff', textAlign: 'center' } }));
  ROWS.forEach((row, r) => row.forEach((v, c) => (cells[`${r + 1}:${c}`] = { rawValue: String(v), ...(c === 2 ? { format: { numberFormat: { type: 'currency', currencySymbol: '€' } } } : {}) })));
  FORMULAS.forEach((f, i) => (cells[`${i + 1}:8`] = { rawValue: f, ...(i === 0 ? { format: { ...number(1), italic: true, textColor: '#aa0011', fontSize: 20 } } : {}) }));
  cells['1:9'] = { rawValue: '=B2:B7*2' };
  cells['1:10'] = { rawValue: ' kept  spaces\nand lines ', format: { wrap: true, verticalAlign: 'top' }, unlocked: true };
  cells['2:10'] = { rawValue: 'TRUE' };
  cells['4:10'] = { rawValue: '-1234.5', format: { numberFormat: { type: 'custom', code: '#,##0.00;[Red]-#,##0.00' }, fontFamily: '"Courier New", monospace', textAlign: 'left', indent: 2, borders: { left: { style: 'thin' }, right: { style: 'double' }, top: { style: 'medium', color: '#aa0011' }, bottom: { style: 'dotted' } } } };
  cells['5:10'] = { rawValue: '30.25', format: { numberFormat: { type: 'custom', code: '[h]:mm:ss' }, fontFamily: 'Georgia, serif' } };
  cells['3:10'] = { rawValue: '<&>"\' 😀 ığ' };
  const chart = (type, row, col, more = {}) => ({ id: `chart-${type}`, type, source: '=Data!$D$1:$E$7', seriesIn: 'auto', headers: 'auto', legend: 'auto', dataLabels: false, anchor: anchor(row, col), title: `A ${type} chart`, ...more });
  return parseWorkbook({
    format: 'y11n-workbook',
    version: 3,
    names: [{ name: 'Rate', refersTo: '=0.25', sheet: null }, { name: 'Prices', refersTo: '=Data!$C$2:$C$7', sheet: null }],
    sheets: [
      {
        id: 'data', name: 'Data', rows: 60, cols: 14, cells, frozenRows: 1, frozenCols: 1, colWidths: { 0: 140, 10: 220 },
        tables: [{ id: 't', name: 'Sales', range: range(0, 0, 6, 4), totalsRow: false, style: { name: 'blue', bandedRows: true, bandedColumns: false, firstColumn: false, lastColumn: false } }],
        conditionalFormats: [
          { id: 'a', range: range(1, 1, 6, 1), condition: { type: 'cellValue', operator: 'greaterThan', value: 10 }, format: { bold: true, backgroundColor: '#ffcccc' } },
          { id: 'b', range: range(1, 2, 6, 2), condition: { type: 'dataBar', color: '#638ec6' } },
          { id: 'c', range: range(1, 4, 6, 4), condition: { type: 'colorScale', min: { type: 'min', color: '#ffffff' }, max: { type: 'max', color: '#00aa00' } } },
          { id: 'd', range: range(1, 1, 6, 1), condition: { type: 'iconSet', icons: 'arrows3' } },
          { id: 'e', range: range(1, 3, 6, 3), condition: { type: 'text', operator: 'contains', text: 'n' }, format: { italic: true } },
        ],
      },
      { id: 'other', name: 'Other sheet', rows: 60, cols: 30, cells: OTHER, protection: {}, charts: [chart('column', 1, 1), chart('bar', 1, 9), chart('line', 18, 1), chart('area', 18, 9), chart('pie', 35, 1), chart('doughnut', 35, 9), chart('scatter', 52, 1, { source: '=Data!$B$1:$C$7' }), chart('combo', 52, 9, { source: '=Data!$B$1:$C$7', series: [{ type: 'column' }, { type: 'line', axis: 'secondary' }] })] },
      extras(),
    ],
  });
}

const folder = mkdtempSync(join(tmpdir(), 'xlsx-interop-'));
const run = (command, args) => {
  const done = spawnSync(command, args, { encoding: 'utf8', timeout: 240_000 });
  if (done.error || done.status !== 0) throw new Error(`${command}: ${done.error?.message ?? ''}${done.stderr}${done.stdout}`);
  return done.stdout.trim();
};
const python = (...args) => run('python3', ['-I', fileURLToPath(new URL('./check-xlsx-interop.py', import.meta.url)), ...args]);
const problems = [];
const same = (what, a, b) => {
  const close = typeof a === 'number' && typeof b === 'number' && Math.abs(a - b) <= 1e-9 * Math.max(1, Math.abs(a), Math.abs(b));
  if (!close && JSON.stringify(a) !== JSON.stringify(b)) problems.push(`${what}: ${JSON.stringify(b)} instead of ${JSON.stringify(a)}`);
};
/** Values by sheet and reference, errors as their codes */
const valuesOf = (book) => {
  const plain = (v) => (v && typeof v === 'object' ? v.error : v);
  return Object.fromEntries(HeadlessWorkbook.load(book).render().map((s) => [s.name, Object.fromEntries(s.cells.filter((c) => c.value !== null).map((c) => [c.ref, plain(c.value)]))]));
};

try {
  const wanted = workbook();
  const { bytes, report } = await writeXlsx(wanted);
  same('report', [], report);
  const [ours, bare] = [join(folder, 'ours.xlsx'), join(folder, 'bare.xlsx')];
  writeFileSync(ours, bytes);
  const values = valuesOf(wanted);
  writeFileSync(join(folder, 'wanted.json'), JSON.stringify({ workbook: wanted, values }));

  console.log(python('inspect', ours, join(folder, 'wanted.json')));
  python('strip', ours, bare);
  const out = join(folder, 'saved');
  mkdirSync(out);
  run('soffice', [`-env:UserInstallation=file://${folder}/profile`, '--headless', '--convert-to', 'xlsx:Calc MS Excel 2007 XML', '--outdir', out, bare]);
  const calculated = JSON.parse(python('values', join(out, 'bare.xlsx')));
  let count = 0;
  for (const [sheet, cells] of Object.entries(values)) {
    for (const [ref, value] of Object.entries(cells)) {
      count++;
      same(`LibreOffice ${sheet}!${ref} (${wanted.sheets.find((s) => s.name === sheet).cells[`${Number(/\d+/.exec(ref)[0]) - 1}:${ref.charCodeAt(0) - 65}`]?.rawValue ?? 'spilled'})`, value, calculated[sheet]?.[ref] ?? null);
    }
  }
  console.log(`LibreOffice: ${count} values compared`);

  // What LibreOffice saved, read again
  const again = await readXlsx(readFileSync(join(out, 'bare.xlsx')));
  const reread = valuesOf(again.workbook);
  for (const [sheet, cells] of Object.entries(values)) for (const [ref, value] of Object.entries(cells)) if (!inDataTable(sheet, ref)) same(`Back from LibreOffice ${sheet}!${ref}`, value, reread[sheet]?.[ref] ?? null);
  const [data, other] = again.workbook.sheets;
  same('Back: panes', [1, 1], [data.frozenRows, data.frozenCols]);
  same('Back: rules', wanted.sheets[0].conditionalFormats.map((r) => r.condition.type).sort(), (data.conditionalFormats ?? []).map((r) => r.condition.type).sort());
  same('Back: charts', wanted.sheets[1].charts.map((c) => c.type).sort(), (other.charts ?? []).map((c) => c.type).sort());
  same('Back: table', 'Sales', data.tables?.[0]?.name);
  same('Back: format', wanted.sheets[0].cells['1:8'].format, data.cells['1:8'].format);
  // It writes `[RED]\-` for `[Red]-`
  const spelled = (format) => ({ ...format, numberFormat: { ...format?.numberFormat, code: format?.numberFormat?.code?.replace('\\-', '-').toLowerCase() } });
  for (const key of ['4:10', '5:10']) same(`Back: format of ${key}`, spelled(wanted.sheets[0].cells[key].format), spelled(data.cells[key].format));
  // It keeps no slicers, turns scenarios into sheets and has its own way of telling which rows a filter hides
  const [wantedExtras, extrasBack] = [wanted.sheets[2], again.workbook.sheets[2]];
  const rules = (sheet) => (sheet.validations ?? []).flatMap(({ ranges, type, operator, values: list, formula1, formula2, prompt, error }) => ranges.map((r) => JSON.stringify([r, type, operator ?? null, list ?? null, formula1?.replaceAll("'", '') ?? null, formula2 ?? null, prompt ?? null, error ?? { style: 'stop' }]))).sort();
  same('Back: validation', rules(wantedExtras), rules(extrasBack));
  same('Back: merged cells', wantedExtras.merges.map((m) => m.range), extrasBack.merges?.map((m) => m.range));
  for (const key of ['hiddenCols', 'hiddenRows', 'filter']) same(`Back: ${key}`, wantedExtras[key], extrasBack[key]);
  const near = (what, a, b) => Math.abs(a - b) > 2 && problems.push(`Back: ${what}: ${b} instead of ${a}`);
  for (const [row, px] of Object.entries(wantedExtras.rowHeights)) near(`height of row ${row}`, px, extrasBack.rowHeights?.[row]);
  near('width of column 1', wantedExtras.colWidths[1], extrasBack.colWidths?.[1]);
  same('Back: comments at', ['3:0', '9:3'], (extrasBack.comments ?? []).map(({ cell }) => `${cell.row}:${cell.col}`).sort());
  if (!extrasBack.comments?.[0].text.includes('Yes & no')) problems.push(`Back: comments: ${JSON.stringify(extrasBack.comments)}`);
  console.log('LibreOffice: its file reads back');
} catch (error) {
  problems.push(error.message);
} finally {
  if (process.argv.includes('--keep')) console.log(`Files are in ${folder}`);
  else rmSync(folder, { recursive: true, force: true });
}
for (const problem of problems) console.error(`check-xlsx-interop: ${problem}`);
if (problems.length > 0) process.exit(1);
console.log('check-xlsx-interop: ok');
