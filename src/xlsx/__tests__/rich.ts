/** A workbook with everything the model holds, for tests. */
import type { Workbook } from '../../engine/workbook.js';

const cell = (rawValue: string, format?: object, more: object = {}) => ({ rawValue, ...(format ? { format } : {}), ...more });

export function richWorkbook(): Workbook {
  const months = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun'];
  const data: Record<string, object> = {
    '0:0': cell('Month', { bold: true }), '0:1': cell('Region'), '0:2': cell('Sales'), '0:3': cell('Cost'), '0:4': cell('Margin'),
  };
  months.forEach((month, i) => {
    const row = i + 1;
    data[`${row}:0`] = cell(month);
    data[`${row}:1`] = cell(i % 2 ? 'North' : 'South & "West"');
    data[`${row}:2`] = cell(String(100 + i * 17.5), { numberFormat: { type: 'currency' } });
    data[`${row}:3`] = cell(String(60 + i * 3), { numberFormat: { type: 'number', decimals: 1 } });
    data[`${row}:4`] = cell('=[@Sales]-[@Cost]', { numberFormat: { type: 'number' } });
  });
  Object.assign(data, {
    '7:0': cell('Total', { bold: true, backgroundColor: '#eeeeee' }),
    '7:2': cell('=SUBTOTAL(109,Sales[Sales])'),
    '7:4': cell('=SUBTOTAL(101,Sales[Margin])'),
    '9:0': cell('=SUM(Sales[Sales])'),
    '9:1': cell('=SORT(UNIQUE(Sales[Region]))'),
    '9:3': cell('=LET(x,2,LAMBDA(y,y*x)(21))'),
    '10:0': cell('="0012"'), '11:0': cell('  spaces  '), '12:0': cell('line\nbreak', { wrap: true, verticalAlign: 'top' }),
    '13:0': cell('TRUE'), '14:0': cell('#N/A'), '15:0': cell('=1/0'), '16:0': cell('46023', { numberFormat: { type: 'date', datePattern: 'YYYY-MM-DD' } }),
    '17:0': cell('0.1', { numberFormat: { type: 'percent', decimals: 1 } }), '18:0': cell('123456', { numberFormat: { type: 'scientific', decimals: 3 } }),
    '19:0': cell('_x0041_ \u0007 \ud83d\ude00'), '20:0': cell(`=IFERROR(Rate*'Other sheet'!A1,"none")`), '21:0': cell('', { backgroundColor: '#ffff00' }),
    '22:0': cell('open', undefined, { unlocked: true }), '23:0': cell('-1e-7'), '24:0': cell('=A10#'), '25:0': cell('=XLOOKUP("Feb",Sales[Month],Sales[Sales])'),
    '26:0': cell('styled', { bold: true, italic: true, underline: true, strikethrough: true, textColor: '#aa0011', backgroundColor: '#123456', textAlign: 'center', verticalAlign: 'middle', fontSize: 20 }),
  });
  const plain: Record<string, object> = { '0:0': cell('5'), '0:1': cell('Item'), '0:2': cell('Count'), '0:3': cell('Price') };
  for (let i = 1; i <= 8; i++) Object.assign(plain, { [`${i}:1`]: cell(i % 3 ? 'Pen' : 'Ink'), [`${i}:2`]: cell(String(i * 3)), [`${i}:3`]: cell(String(9 - i)) });
  plain['11:1'] = cell('=GROUPBY(B1:B9,C1:C9,SUM,3,1)');
  const at = (row: number, col: number) => ({ row, col, dx: 5, dy: 7, width: 480, height: 288 });
  return {
    format: 'y11n-workbook',
    version: 2,
    sheets: [
      {
        id: 's-main', name: 'Main', rows: 60, cols: 20, cells: data, frozenRows: 1, frozenCols: 1, colWidths: { '0': 140, '1': 155, '2': 155, '7': 33 },
        filter: { range: { start: { row: 0, col: 0 }, end: { row: 6, col: 4 } }, columns: [{ col: 1, values: ['North'] }] },
        protection: { allowFilter: true },
        tables: [{
          id: 't-sales', name: 'Sales', range: { start: { row: 0, col: 0 }, end: { row: 7, col: 4 } }, totalsRow: true,
          style: { name: 'orange', bandedRows: true, bandedColumns: false, firstColumn: true, lastColumn: false },
        }],
        conditionalFormats: [
          { id: 'cf-a', range: { start: { row: 1, col: 2 }, end: { row: 6, col: 2 } }, condition: { type: 'cellValue', operator: 'greaterThan', value: 120 }, format: { bold: true, textColor: '#006100', backgroundColor: '#c6efce' }, stopIfTrue: true },
          { id: 'cf-b', range: { start: { row: 1, col: 3 }, end: { row: 6, col: 3 } }, condition: { type: 'dataBar', color: '#112233' } },
          { id: 'cf-c', range: { start: { row: 1, col: 4 }, end: { row: 6, col: 4 } }, condition: { type: 'iconSet', icons: 'arrows3' }, label: 'Trend' },
          { id: 'cf-d', range: { start: { row: 1, col: 2 }, end: { row: 6, col: 4 } }, condition: { type: 'colorScale', min: { type: 'min', color: '#ffffff' }, max: { type: 'max', color: '#ff0000' } } },
          { id: 'cf-e', range: { start: { row: 1, col: 0 }, end: { row: 6, col: 0 } }, condition: { type: 'formula', formula: "=$C2>'Other sheet'!$A$1*30" }, format: { italic: true } },
        ],
        sparklines: [{ id: 'sp-1', range: { start: { row: 1, col: 6 }, end: { row: 6, col: 6 } }, source: '=$C2:$D2', type: 'column', markers: false, axis: 'group', color: '#336699' }],
        charts: [
          { id: 'ch-1', type: 'column', source: '=Sales[[#All],[Month]:[Cost]]', seriesIn: 'columns', headers: { row: true, col: true }, legend: 'auto', dataLabels: false, anchor: at(2, 8) },
          { id: 'ch-2', type: 'combo', source: "='Other sheet'!$B$1:$D$9", seriesIn: 'auto', headers: 'auto', title: 'Counts & prices', alt: 'Two series', legend: 'bottom', dataLabels: true, anchor: at(20, 8), axes: { value: { title: 'Units', min: 0 }, secondary: { max: 20 } }, series: [null, { type: 'line', axis: 'secondary', color: '#123123', trendline: true }] },
        ],
      },
      {
        id: 'other', name: 'Other sheet', rows: 40, cols: 12, cells: plain,
        pivots: [{ id: 'pv', name: 'By item', cell: { row: 11, col: 1 }, valueFormats: [{ type: 'number', decimals: 1 }], labelFormats: [null], style: 'pivot' }],
        charts: (['bar', 'line', 'area', 'pie', 'doughnut', 'scatter'] as const).map((type, i) => ({
          id: `c${i}`, type, source: "='Other sheet'!$B$1:$D$9", seriesIn: 'columns' as const, headers: { row: true, col: true }, legend: 'right' as const, dataLabels: false, anchor: at(i * 3, 5),
          ...(type === 'area' ? { stacking: 'stacked' as const } : type === 'bar' ? { stacking: 'percent' as const } : {}),
        })),
      },
    ],
    names: [{ name: 'Rate', refersTo: "='Other sheet'!$A$1", sheet: 's-main' }, { name: 'Twice', refersTo: '=LAMBDA(x,x*2)', sheet: 's-main' }],
    protection: { structure: true },
  } as unknown as Workbook;
}
