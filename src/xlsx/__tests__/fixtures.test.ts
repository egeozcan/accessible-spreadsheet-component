/** Files of openpyxl, XlsxWriter and LibreOffice (`fixtures/generate.py`): what comes in, and what the report says is missing. */
import { describe, expect, it } from 'vitest';
import { HeadlessWorkbook } from '../../engine/headless.js';
import { type ReadXlsxResult, readXlsx, writeXlsx } from '../../xlsx.js';

const FS = 'node:fs/promises';

async function fixture(name: string): Promise<ReadXlsxResult> {
  const { readFile } = (await import(/* @vite-ignore */ FS)) as { readFile(path: URL): Promise<Uint8Array> };
  return readXlsx(await readFile(new URL(`./fixtures/${name}.xlsx`, import.meta.url)));
}
const codes = ({ report }: ReadXlsxResult, severity: string) => report.filter((e) => e.severity === severity).map((e) => `${e.sheet ?? '-'} ${e.code}${e.cells ? ` ${e.cells.join(' ')}` : ''}`);

/** What openpyxl.xlsx says, whoever saved it last. */
function expectOurSheet(read: ReadXlsxResult): void {
  const { workbook } = read;
  const [data, charts, guarded] = workbook.sheets;
  expect(read.activeSheet).toBe('Charts');
  expect(data.cells['0:0']).toEqual({ rawValue: 'Name', format: { bold: true, textColor: '#ff0000', fontSize: 16, fontFamily: 'Arial' } });
  expect(data.cells['0:2'].format).toEqual({ wrap: true, textAlign: 'center', verticalAlign: 'middle' });
  expect(data.cells['0:3'].format).toEqual({ borders: { bottom: { style: 'thin' } } });
  expect(data.cells['0:4'].format).toMatchObject({ indent: 1 });
  expect(data.cells['2:2'].format!.numberFormat).toMatchObject({ type: 'custom', code: expect.stringMatching(/^\[red\]0\.00;/i) });
  expect(data.cells['1:2']).toEqual({ rawValue: '120', format: { numberFormat: { type: 'currency' } } });
  expect(data.cells['1:6']).toEqual({ rawValue: '46027', format: { numberFormat: { type: 'date', datePattern: 'YYYY-MM-DD' } } });
  expect(data.cells['3:2'].unlocked).toBe(true);
  expect(data.cells['5:6'].rawValue).toBe('=IF(C2>100,"high","low")');
  expect(data.cells['7:6'].rawValue).toBe('=C2:C4*2');
  expect(data).toMatchObject({ frozenRows: 1, frozenCols: 1, colWidths: { 0: 140 }, tables: [{ name: 'People', totalsRow: false }] });
  expect(data).toMatchObject({ colWidths: { 7: 91 }, rowHeights: { 2: 40 }, hiddenRows: [[13, 13]], hiddenCols: [[7, 7]], merges: [{ range: { start: { row: 0, col: 8 }, end: { row: 1, col: 9 } } }] });
  // openpyxl lets everything in unless it is told not to
  expect(data.validations).toMatchObject([{ ranges: [{ start: { row: 5, col: 8 } }], type: 'list', values: ['a', 'b'], ignoreBlank: false, error: { style: 'information' } }]);
  expect(data.comments).toMatchObject([{ cell: { row: 4, col: 8 }, text: 'A note', at: '2026-12-24T04:32:58Z' }]);
  expect(data.conditionalFormats).toHaveLength(6);
  expect(guarded.protection).toEqual({ allowFilter: true, allowComments: true });
  expect(charts.charts!.map((c) => [c.type, c.stacking, c.title])).toEqual([['column', undefined, 'Sales and cost'], ['line', 'percent', undefined], ['pie', undefined, undefined], ['scatter', undefined, undefined]]);

  const book = HeadlessWorkbook.load(workbook);
  const shown = (sheet: string, cell: string) => book.cell(sheet, cell)?.display;
  expect(shown(data.id, 'G7')).toBe('727.2');
  expect(shown(data.id, 'G10')).toBe('286');
  expect(shown(data.id, 'G12')).toBe('#NAME?');
  const [bar, , , scatter] = book.charts(charts.id);
  expect(bar.data!.series.map((s) => s.name)).toEqual(['Sales', 'Cost']);
  expect(bar.data!.categories).toEqual(['Ann', 'Bob', 'Cem', 'Dee', 'Eva']);
  expect(scatter.data!.x).toEqual([120, 95, 143, 60, 188]);
}

const LOST = ['Data hyperlinks I4', 'Protected sheet-passwords'];
const CHANGED = [
  '- hidden-sheets', '- name-scopes', 'Data alignment E1', 'Data external-links G11', 'Data unknown-functions G12', 'Data conditional-details C2', 'Data validation-details I6',
];

describe('files of other programs', () => {
  it('reads one of openpyxl', async () => {
    const read = await fixture('openpyxl');
    expectOurSheet(read);
    expect(codes(read, 'lost')).toEqual(['- other-sheets', ...LOST]);
    expect(codes(read, 'changed')).toEqual(CHANGED);
  });

  it('reads the same after LibreOffice saved it', async () => {
    const read = await fixture('libreoffice');
    expectOurSheet(read);
    // LibreOffice turned the chart sheet into a sheet
    expect(read.workbook.sheets[4]).toMatchObject({ name: 'Chart sheet', charts: [{ type: 'column' }] });
    expect(codes(read, 'lost')).toEqual(LOST);
    expect(codes(read, 'changed').filter((c) => c !== 'Charts chart-details')).toEqual(CHANGED);
  });

  it('reads one of XlsxWriter', async () => {
    const read = await fixture('xlsxwriter');
    const [sheet] = read.workbook.sheets;
    expect(sheet.cells['0:0'].format).toEqual({ bold: true, italic: true, underline: true, strikethrough: true, textColor: '#123456', backgroundColor: '#abcdef' });
    expect(sheet.cells['0:5']).toEqual({ rawValue: '=SORT(UNIQUE(B2:B6))' });
    expect(sheet.cells['1:5']).toBeUndefined();
    expect(sheet.cells['4:5'].rawValue).toBe('=XLOOKUP("Bob",A2:A6,C2:C6)');
    expect(sheet.cells['5:5'].rawValue).toBe('=LET(x,C2,x*2)');
    expect(sheet.cells['9:3'].rawValue).toBe('=[@Sum]*2');
    expect(sheet.tables).toMatchObject([{ name: 'Totals', totalsRow: true, style: { name: 'green', bandedRows: true, bandedColumns: true } }]);
    expect(sheet.filter!.columns).toEqual([{ col: 2, values: ['120', '143', '188'] }]);
    expect(sheet.conditionalFormats!.map((r) => r.condition.type)).toEqual(['dataBar', 'iconSet', 'text', 'top', 'formula']);
    expect(sheet.sparklines).toHaveLength(6);
    expect(sheet.charts!.map((c) => c.type)).toEqual(['combo', 'line', 'bar']);
    expect(sheet.charts![0]).toMatchObject({ alt: 'Sales as columns, cost as a line', legend: 'bottom', stacking: 'stacked', series: [{ type: 'column' }, { type: 'line', axis: 'secondary', trendline: true }] });

    const book = HeadlessWorkbook.load(read.workbook);
    const shown = (cell: string) => book.cell(sheet.id, cell)?.display;
    expect(['F1', 'F2', 'F3', 'F5', 'F6'].map(shown)).toEqual(['North', 'South', 'West', '95', '240']);
    expect(shown('C15')).toBe('$606.00');
    expect(book.charts(sheet.id)[2].data!.series).toMatchObject([{ name: 'Ann', values: [120, 80.5] }, { name: 'Cem', values: [143, 99.25] }]);
    expect(codes(read, 'lost')).toEqual(['Report shapes']);
    expect(codes(read, 'changed')).toEqual(['Report rich-text G1', 'Report chart-details', 'Report filter-criteria', 'Report conditional-details C2:D2', 'Report sparkline-details']);
  });

  it('gives them back as they were read', async () => {
    for (const name of ['openpyxl', 'libreoffice', 'xlsxwriter']) {
      const { workbook } = await fixture(name);
      const again = await readXlsx((await writeXlsx(workbook)).bytes);
      expect(again.workbook.sheets.map(({ cells: _, ...rest }) => rest)).toEqual(workbook.sheets.map(({ cells: _, ...rest }) => rest));
      expect(again.report.filter((e) => e.severity === 'lost')).toEqual([]);
    }
  });
});
