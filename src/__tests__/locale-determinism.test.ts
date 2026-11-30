// @vitest-environment jsdom
import { afterEach, describe, expect, it } from 'vitest';
import type { Workbook } from '../engine/workbook.js';
import { HeadlessWorkbook } from '../engine/headless.js';
import type { Y11nSpreadsheet } from '../y11n-spreadsheet.js';
import '../y11n-spreadsheet.js';

/** One workbook with text that carries numbers, dates and Turkish letters, in a tr calculation locale. */
const WORKBOOK: Workbook = {
  format: 'y11n-workbook',
  version: 1,
  calcLocale: 'tr-TR',
  sheets: [
    {
      id: 's1',
      name: 'Veri',
      rows: 12,
      cols: 4,
      cells: {
        '0:0': { rawValue: '1,5' },
        '1:0': { rawValue: '2.25' },
        '2:0': { rawValue: '="Toplam: "&SUM(A1:A2)' },
        '3:0': { rawValue: '=VALUE("1.234,5")+A1' },
        '4:0': { rawValue: '=COUNTIF(A1:A2;">1,5")'.replace(';', ',') },
        '5:0': { rawValue: '=UPPER("istanbul")' },
        '6:0': { rawValue: '=DATEVALUE("30 Kasım 2026")' },
        '7:0': { rawValue: '=TEXT(1234.5,"#.##0,00")' },
        '8:0': { rawValue: '="IŞIK"="ışık"' },
        '9:0': { rawValue: '=ARRAYTOTEXT(SORT({"Zeytin";"çay";"Ilık";"ılık"}))' },
        '10:0': { rawValue: '=Oran*A2' },
        '0:1': { rawValue: '0.18', format: { numberFormat: { type: 'percent', decimals: 0 } } },
      },
      conditionalFormats: [
        {
          id: 'r1',
          range: { start: { row: 0, col: 0 }, end: { row: 1, col: 0 } },
          condition: { type: 'cellValue', operator: 'greaterThan', value: 2 },
          format: { bold: true },
        },
      ],
    },
  ],
  names: [{ name: 'Oran', refersTo: '=Veri!$B$1', sheet: null }],
};

async function grid(locale: string | null): Promise<Y11nSpreadsheet> {
  const el = document.createElement('y11n-spreadsheet') as Y11nSpreadsheet;
  if (locale) el.locale = locale;
  document.body.appendChild(el);
  await el.updateComplete;
  el.loadWorkbook(JSON.parse(JSON.stringify(WORKBOOK)));
  await el.updateComplete;
  return el;
}

const snapshot = (el: Y11nSpreadsheet) =>
  [...el.getData()].map(([key, c]) => [key, c.rawValue, c.displayValue, c.type, el.getConditionalFormatResult(key)?.ruleIds ?? []]);

afterEach(() => {
  document.body.innerHTML = '';
});

describe('one workbook, three places, the same results', () => {
  it('a tr grid, an en grid and a headless workbook compute and store identically', async () => {
    const trGrid = await grid('tr-TR');
    const enGrid = await grid(null);
    const headless = HeadlessWorkbook.load(JSON.parse(JSON.stringify(WORKBOOK)));

    expect(snapshot(trGrid)).toEqual(snapshot(enGrid));
    for (const [key, raw, display] of snapshot(trGrid) as Array<[string, string, string]>) {
      const cell = headless.cell('s1', key)!;
      expect([key, cell.raw, cell.display]).toEqual([key, raw, display]);
    }
    expect(trGrid.getNames()).toEqual(enGrid.getNames());
    expect(trGrid.getWorkbook()).toEqual(enGrid.getWorkbook());
    expect(trGrid.getWorkbook().calcLocale).toBe('tr-TR');

    // What the calculation locale gives, whoever reads it
    const shown = (key: string) => enGrid.getData().get(key)?.displayValue;
    // A1 is the text 1,5 (stored values are canonical), and text in a range never counts
    expect(shown('2:0')).toBe('Toplam: 2,25');
    expect(shown('3:0')).toBe('1236');
    expect(shown('5:0')).toBe('İSTANBUL');
    expect(shown('7:0')).toBe('1.234,50');
    expect(shown('8:0')).toBe('TRUE');
    // Only the reader's view differs
    expect(trGrid.getShownText('3:0')).toBe('1236');
    expect(trGrid.getShownText('10:0')).toBe(enGrid.getShownText('10:0').replace('.', ','));
  });

  it('a grid without a calculation locale saves none, and the property recomputes', async () => {
    const el = document.createElement('y11n-spreadsheet') as Y11nSpreadsheet;
    document.body.appendChild(el);
    await el.updateComplete;
    expect('calcLocale' in el.getWorkbook()).toBe(false);
    el.setData(new Map([['0:0', { rawValue: '=UPPER("istanbul")', displayValue: '', type: 'text' }]]));
    await el.updateComplete;
    expect(el.getData().get('0:0')?.displayValue).toBe('ISTANBUL');
    el.calcLocale = 'tr';
    await el.updateComplete;
    expect(el.getData().get('0:0')?.displayValue).toBe('İSTANBUL');
    expect(el.getWorkbook().calcLocale).toBe('tr-TR');
  });
});
