// @vitest-environment jsdom
import { afterEach, describe, expect, it } from 'vitest';
import '../index.js';
import type { Y11nSpreadsheet } from '../y11n-spreadsheet.js';
import type { GridData, OperationDetail, RecalculateDetail } from '../types.js';

const mounted: Y11nSpreadsheet[] = [];

async function mount(): Promise<Y11nSpreadsheet> {
  const el = document.createElement('y11n-spreadsheet') as Y11nSpreadsheet;
  document.body.appendChild(el);
  mounted.push(el);
  await el.updateComplete;
  return el;
}

afterEach(() => {
  while (mounted.length > 0) mounted.pop()!.remove();
});

function gridData(entries: Record<string, { rawValue: string; format?: { numberFormat?: { type: 'number'; decimals?: number } } }>): GridData {
  const map: GridData = new Map();
  for (const [k, v] of Object.entries(entries)) {
    map.set(k, { rawValue: v.rawValue, displayValue: '', type: 'text', format: v.format });
  }
  return map;
}

describe('host APIs: getCellValue, resolveName, recalculate, getViewport, setSheetLocal', () => {
  it('getCellValue returns full-precision typed values by sheet id or name, and key or A1 ref', async () => {
    const el = await mount();
    const s1Id = el.getSheetId('Sheet1')!;
    el.addSheet('Other');
    const s2Id = el.getSheetId('Other')!;
    el.setData(
      gridData({
        '0:0': { rawValue: '=1/3', format: { numberFormat: { type: 'number', decimals: 2 } } },
        '0:1': { rawValue: 'TRUE' },
        '0:2': { rawValue: 'hello' },
        '0:3': { rawValue: '=1/0' },
      })
    );
    el.setSheetData(
      'Other',
      gridData({
        '1:0': { rawValue: '=Sheet1!A1*3' },
      })
    );

    expect(el.getCellValue(s1Id, '0:0')).toBeCloseTo(1 / 3, 12);
    expect(el.getCellValue('Sheet1', 'A1')).toBeCloseTo(1 / 3, 12);
    expect(el.getCellValue(s1Id, 'B1')).toBe(true);
    expect(el.getCellValue(s1Id, '0:2')).toBe('hello');
    expect(el.getCellValue(s1Id, '0:3')).toEqual({ error: '#DIV/0!' });
    expect(el.getCellValue(s1Id, '5:5')).toBeNull();
    expect(el.getCellValue(s2Id, '1:0')).toBeCloseTo(1, 12);

    expect(() => el.getCellValue('missing', '0:0')).toThrow(RangeError);
    expect(() => el.getCellValue(s1Id, 'not-a-ref')).toThrow(RangeError);
  });

  it('resolveName resolves defined names to sheetId, sheet name and coordinates, and returns null for non-ranges', async () => {
    const el = await mount();
    const s1Id = el.getSheetId('Sheet1')!;
    el.addSheet('Orders');
    const s2Id = el.getSheetId('Orders')!;
    el.defineName('FilterDate', '=Orders!B2:B10');
    el.defineName('LocalRange', '=A1:C3');
    el.defineName('TaxRate', '=0.2');

    expect(el.resolveName('FilterDate')).toEqual({
      sheetId: s2Id,
      sheet: 'Orders',
      start: { row: 1, col: 1 },
      end: { row: 9, col: 1 },
    });
    expect(el.resolveName('LocalRange')).toEqual({
      sheetId: s1Id,
      sheet: 'Sheet1',
      start: { row: 0, col: 0 },
      end: { row: 2, col: 2 },
    });
    expect(el.resolveName('TaxRate')).toBeNull();
    expect(el.resolveName('DoesNotExist')).toBeNull();

    // Survives sheet rename with the same stable sheetId
    el.renameSheet('Orders', 'Invoices');
    expect(el.resolveName('FilterDate')).toEqual({
      sheetId: s2Id,
      sheet: 'Invoices',
      start: { row: 1, col: 1 },
      end: { row: 9, col: 1 },
    });
  });

  it('fires recalculate event with changed keys grouped by sheetId after recalculations', async () => {
    const el = await mount();
    const s1Id = el.getSheetId('Sheet1')!;
    el.addSheet('Data', { local: true });
    const dataId = el.getSheetId('Data')!;
    el.setData(
      gridData({
        '0:0': { rawValue: '10' },
        '0:1': { rawValue: '=A1*2' },
        '0:2': { rawValue: '=SUM(Data!A1:A2)' },
      })
    );

    const events: RecalculateDetail[] = [];
    el.addEventListener('recalculate', (e) => events.push((e as CustomEvent<RecalculateDetail>).detail));

    el.applyRemote({
      id: 'c1:1',
      ops: [{ type: 'setCells', sheet: s1Id, cells: [{ key: '0:0', value: '25' }] }],
      sequenced: false,
      source: 'remote',
      applied: true,
    });
    expect(events.length).toBeGreaterThanOrEqual(1);
    const afterEdit = events[events.length - 1];
    expect(afterEdit.changes[s1Id]).toContain('0:1');
    expect(el.getCellValue(s1Id, '0:1')).toBe(50);

    // Replacing a hidden local sheet's data also fires recalculate for dependent formulas on Sheet1
    events.length = 0;
    el.replaceSheetData(dataId, gridData({ '0:0': { rawValue: '4' }, '1:0': { rawValue: '6' } }));
    expect(events.length).toBeGreaterThanOrEqual(1);
    const afterRefresh = events[events.length - 1];
    expect(afterRefresh.changes[s1Id]).toContain('0:2');
    expect(el.getCellValue(s1Id, '0:2')).toBe(10);
  });

  it('getViewport returns the visible range for the active sheet, respecting filters and column widths', async () => {
    const el = await mount();
    const s1Id = el.getSheetId('Sheet1')!;
    el.rows = 100;
    el.cols = 30;
    await el.updateComplete;

    const vp = el.getViewport();
    expect(vp.sheetId).toBe(s1Id);
    expect(vp.sheet).toBe('Sheet1');
    expect(vp.startRow).toBe(0);
    expect(vp.endRow).toBeGreaterThan(0);
    expect(vp.endRow).toBeLessThan(el.rows);
    expect(vp.startCol).toBe(0);
    expect(vp.endCol).toBeGreaterThan(0);
    expect(vp.endCol).toBeLessThan(el.cols);

    // With custom wide columns, fewer columns fit in the same viewport width
    for (let c = 0; c < 10; c++) el.setColumnWidth(c, 400);
    await el.updateComplete;
    const wideVp = el.getViewport();
    expect(wideVp.endCol).toBeLessThan(vp.endCol);
  });

  it('setSheetLocal toggles local status by id or name without emitting operations', async () => {
    const el = await mount();
    el.addSheet('LiveData');
    const s2Id = el.getSheetId('LiveData')!;
    el.setSheetData('LiveData', gridData({ '0:0': { rawValue: '42' } }));

    const ops: OperationDetail[] = [];
    el.addEventListener('operation', (e) => ops.push((e as CustomEvent<OperationDetail>).detail));

    // Shared initially: getWorkbook includes cells, replaceSheetData refuses it
    expect(el.getWorkbook().sheets.find((s) => s.id === s2Id)?.cells['0:0']?.rawValue).toBe('42');
    expect(() => el.replaceSheetData(s2Id, new Map())).toThrow(TypeError);

    el.setSheetLocal(s2Id, true);
    expect(ops).toHaveLength(0);
    expect(el.getSheetInfo().find((s) => s.id === s2Id)?.local).toBe(true);
    expect(el.getWorkbook().sheets.find((s) => s.id === s2Id)?.cells).toEqual({});
    el.replaceSheetData(s2Id, gridData({ '0:0': { rawValue: '99' } }));
    expect(el.getCellValue(s2Id, '0:0')).toBe(99);

    // Can toggle back to shared by sheet name
    el.setSheetLocal('LiveData', false);
    expect(ops).toHaveLength(0);
    expect(el.getSheetInfo().find((s) => s.id === s2Id)?.local).toBeUndefined();
    expect(el.getWorkbook().sheets.find((s) => s.id === s2Id)?.cells['0:0']?.rawValue).toBe('99');

    expect(() => el.setSheetLocal('no-such-sheet', true)).toThrow(RangeError);
  });
});
