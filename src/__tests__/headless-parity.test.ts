// @vitest-environment jsdom
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import type { CellData, CellFormat, GridData } from '../types.js';
import { dateToSerial } from '../types.js';
import type { Y11nSpreadsheet } from '../y11n-spreadsheet.js';
import '../y11n-spreadsheet.js';
import { renderWorkbook } from '../engine/headless.js';
import type { Workbook, WorkbookSheet } from '../engine/workbook.js';

/**
 * The grid and the headless renderer show the same thing: one workbook,
 * mounted in a grid and rendered without one, gives every cell of every
 * sheet the same display text and type. Number formats are applied in one
 * place (`engine/display.ts`); this catches a path that formats on its own.
 */

const CURRENCY: CellFormat = { numberFormat: { type: 'currency', decimals: 2 } };
const PERCENT: CellFormat = { numberFormat: { type: 'percent', decimals: 1 } };
const DATE: CellFormat = { numberFormat: { type: 'date', datePattern: 'DD.MM.YYYY' } };
const DATETIME: CellFormat = { numberFormat: { type: 'date', datePattern: 'YYYY-MM-DD HH:mm:ss' } };
const SCIENTIFIC: CellFormat = { numberFormat: { type: 'scientific', decimals: 3 } };
const PLAIN: CellFormat = { numberFormat: { type: 'number', decimals: 0, thousandsSep: true } };

const cells = (entries: Record<string, string | [string, CellFormat]>): WorkbookSheet['cells'] =>
  Object.fromEntries(
    Object.entries(entries).map(([key, v]) => [key, typeof v === 'string' ? { rawValue: v } : { rawValue: v[0], format: v[1] }])
  );

const FIXTURE: Workbook = {
  format: 'y11n-workbook',
  version: 1,
  sheets: [
    {
      id: 'main',
      name: 'Main',
      rows: 30,
      cols: 8,
      cells: cells({
        '0:0': ['1234.5', CURRENCY],
        '0:1': ['0.153', PERCENT],
        '0:2': ['45000', DATE],
        '0:3': ['12345.678', SCIENTIFIC],
        '0:4': ['=A1*2', CURRENCY],
        '0:5': ['=B1+0.5', PERCENT],
        // A spill over formatted empty cells: they show the spilled values in their format
        '2:0': '=SEQUENCE(3,1,1000,1000)',
        '3:0': ['', CURRENCY],
        '4:0': ['', PLAIN],
        // Blocked by a value, and off the bottom of the sheet
        '2:2': '=SEQUENCE(3)',
        '3:2': 'in the way',
        '27:3': '=SEQUENCE(5)',
        // Errors, literal and computed
        '6:0': '=1/0',
        '6:1': '#N/A',
        '6:2': ['=NA()', CURRENCY],
        // A list, text that looks like a number, a boolean
        '7:0': '={{"Ann";"Bob"}}',
        '7:1': '="00123"',
        '7:2': 'TRUE',
        '7:3': ['=SUM(A1:B1)', PLAIN],
        // Names
        '8:0': ['=Rate*A1', CURRENCY],
        '8:1': '=SUM(Inputs)',
        // Volatile, under the injected clock
        '9:0': ['=NOW()', DATETIME],
        '9:1': ['=TODAY()', DATE],
        '9:2': '=TODAY()',
        // Reads the other sheet
        '10:0': ['=Other!A1/3', PLAIN],
        '10:1': '=Other!B1:B3',
        // Halves a binary number has a little less of
        '14:0': ['1.005', CURRENCY],
        '14:1': ['0.10005', { numberFormat: { type: 'percent', decimals: 2 } }],
        '14:2': ['1.005', { numberFormat: { type: 'custom', code: '0.00' } }],
        '14:3': '=TEXT(1.005,"0.00")',
      }),
    },
    {
      id: 'other',
      name: 'Other',
      rows: 12,
      cols: 4,
      cells: cells({
        '0:0': ['=Main!A1*10', CURRENCY],
        '0:1': ['0.25', PERCENT],
        '1:1': '=SEQUENCE(2,1,5)',
        '2:1': ['', CURRENCY],
        '0:2': ['=Main!B1:B1*Rate', PERCENT],
        '0:3': ['=SUM(Main!A3#)', PLAIN],
        '1:3': '=Main!Z100',
        '2:3': ["='Main'!A7", CURRENCY],
        '10:0': '=SEQUENCE(4)',
      }),
    },
  ],
  names: [
    { name: 'Rate', refersTo: '=0.2', sheet: null },
    { name: 'Inputs', refersTo: '=$A$1:$B$1', sheet: 'main' },
  ],
};

const NOW = new Date(2026, 10, 30, 14, 30, 15);
const NOW_SERIAL = dateToSerial(2026, 10, 30, 14, 30, 15);

function toGridData(sheet: WorkbookSheet): GridData {
  const data: GridData = new Map();
  for (const [key, cell] of Object.entries(sheet.cells)) {
    data.set(key, { displayValue: '', type: 'text', ...cell } as CellData);
  }
  return data;
}

async function mountByLoad(wb: Workbook): Promise<Y11nSpreadsheet> {
  const el = document.createElement('y11n-spreadsheet') as Y11nSpreadsheet;
  document.body.appendChild(el);
  await el.updateComplete;
  el.loadWorkbook(wb);
  await el.updateComplete;
  return el;
}

/** Mounts the workbook the way a host does with the per-sheet API. */
async function mountByApi(wb: Workbook): Promise<Y11nSpreadsheet> {
  const el = document.createElement('y11n-spreadsheet') as Y11nSpreadsheet;
  const [first, ...rest] = wb.sheets;
  el.rows = first.rows;
  el.cols = first.cols;
  document.body.appendChild(el);
  await el.updateComplete;
  el.renameSheet(el.sheets[0], first.name);
  for (const sheet of rest) {
    el.addSheet(sheet.name, { id: sheet.id, rows: sheet.rows, cols: sheet.cols, data: toGridData(sheet) });
  }
  for (const n of wb.names ?? []) {
    const sheet = n.sheet === null ? undefined : wb.sheets.find((s) => s.id === n.sheet)!.name;
    el.defineName(n.name, n.refersTo, sheet);
  }
  el.setData(toGridData(first));
  await el.updateComplete;
  return el;
}

const shown = (data: Iterable<[string, { display: string; type: string }]>) =>
  Object.fromEntries([...data].sort(([a], [b]) => a.localeCompare(b)));

describe('headless rendering matches the grid', () => {
  beforeEach(() => {
    vi.useFakeTimers({ toFake: ['Date'] });
    vi.setSystemTime(NOW);
  });
  afterEach(() => {
    vi.useRealTimers();
    document.body.innerHTML = '';
  });

  it.each([
    ['loadWorkbook()', mountByLoad],
    ['the per-sheet API', mountByApi],
  ])('gives every cell of every sheet the same display text and type (grid filled by %s)', async (_how, mount) => {
    const el = await mount(FIXTURE);
    const rendered = renderWorkbook(FIXTURE, { now: () => NOW_SERIAL });
    expect(rendered.map((s) => s.name)).toEqual(el.sheets);
    for (const sheet of rendered) {
      const grid = shown(
        [...el.getSheetData(sheet.name)].map(([key, cell]) => [key, { display: cell.displayValue, type: cell.type }])
      );
      const headless = shown(sheet.cells.map((c) => [c.key, { display: c.display, type: c.type }]));
      expect(headless, sheet.name).toEqual(grid);
    }
  });

  it('formats what the fixture is meant to show', () => {
    const [main, other] = renderWorkbook(FIXTURE, { now: () => NOW_SERIAL });
    const at = (sheet: typeof main, key: string) => sheet.cells.find((c) => c.key === key);
    expect(at(main, '0:0')?.display).toBe('$1,234.50');
    expect(at(main, '0:4')?.display).toBe('$2,469.00');
    expect(at(main, '3:0')).toMatchObject({ display: '$2,000.00', spilledFrom: '2:0', raw: '' });
    expect(at(main, '4:0')?.display).toBe('3,000');
    expect(at(main, '2:2')).toMatchObject({ display: '#SPILL!', type: 'error', error: '#SPILL!' });
    expect(at(main, '27:3')?.display).toBe('#SPILL!');
    expect(at(main, '9:0')?.display).toBe('2026-11-30 14:30:15');
    expect(at(main, '9:1')?.display).toBe('30.11.2026');
    expect(at(main, '8:0')?.display).toBe('$246.90');
    expect(at(other, '0:0')?.display).toBe('$12,345.00');
    expect(at(other, '2:1')).toMatchObject({ display: '$6.00', spilledFrom: '1:1' });
    expect(at(main, '10:1')?.display).toBe('0.25');
    expect(['14:0', '14:1', '14:2', '14:3'].map((key) => at(main, key)?.display)).toEqual(['$1.01', '10.01%', '1.01', '1.01']);
  });
});
