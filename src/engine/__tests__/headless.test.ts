// @vitest-environment node
import { describe, expect, it, vi } from 'vitest';
import { EvalTimeoutError, FormulaEngine } from '../formula-engine.js';
import { HeadlessWorkbook, renderWorkbook } from '../headless.js';
import { applyDisplay, displayText, plainNumber, prepareCells } from '../display.js';
import type { Workbook } from '../workbook.js';
import type { CellData, GridData } from '../../types.js';
import { dateToSerial } from '../../types.js';

function grid(entries: Record<string, string>): GridData {
  const map: GridData = new Map();
  for (const [key, rawValue] of Object.entries(entries)) map.set(key, { rawValue, displayValue: '', type: 'text' });
  return map;
}

const book = (overrides: Partial<Workbook> = {}): Workbook => ({
  format: 'y11n-workbook',
  version: 1,
  sheets: [
    {
      id: 's1',
      name: 'Data',
      rows: 10,
      cols: 4,
      cells: {
        '0:0': { rawValue: '0.1' },
        '1:0': { rawValue: '0.2' },
        '2:0': { rawValue: '=A1+A2', format: { numberFormat: { type: 'number', decimals: 1 } } },
        '3:0': { rawValue: '=1/3' },
        '0:1': { rawValue: '=SEQUENCE(3)' },
      },
    },
    { id: 's2', name: 'Rows', rows: 5, cols: 2, local: true, cells: {} },
    { id: 's3', name: 'Sum', rows: 5, cols: 2, cells: { '0:0': { rawValue: '=SUM(Rows!A:A)*Factor' } } },
  ],
  names: [{ name: 'Factor', refersTo: '=2', sheet: 's1' }],
  ...overrides,
});

describe('FormulaEngine options and typed values', () => {
  it('reads NOW() and TODAY() from the injected clock', () => {
    const serial = dateToSerial(2026, 0, 15, 6, 0, 0);
    const engine = new FormulaEngine({ now: () => serial });
    expect(engine.evaluate('=NOW()').displayValue).toBe(String(serial));
    expect(engine.evaluate('=TODAY()').displayValue).toBe(String(Math.floor(serial)));
  });

  it('gives cell values with full precision and their type', () => {
    const engine = new FormulaEngine();
    engine.setData(grid({ '0:0': '=1/3', '1:0': '00123', '2:0': 'true', '3:0': '=1/0', '4:0': '={{1;2}}', '0:1': '=SEQUENCE(2)', '5:0': '="#N/A"' }));
    engine.recalculate();
    expect(engine.getSheetData().get('0:0')?.displayValue).toBe('0.333333333333333');
    expect(engine.cellValue('0:0')).toBe(1 / 3);
    expect(engine.cellValue('1:0')).toBe(123);
    expect(engine.cellValue('2:0')).toBe(true);
    expect(engine.cellValue('3:0')).toEqual({ error: '#DIV/0!' });
    expect(engine.cellValue('4:0')).toEqual({ rows: 2, cols: 1, values: [1, 2] });
    expect(engine.cellValue('1:1')).toBe(2);
    expect(engine.cellValue('9:9')).toBeNull();
    expect(engine.cellValue('5:0')).toEqual({ error: '#N/A' });
  });

  it('replaces every sheet and name, keeping custom functions', () => {
    const engine = new FormulaEngine();
    engine.registerFunction('TWICE', (_ctx, x) => Number(x) * 2, { args: ['number'] });
    engine.defineName('Old', '=1');
    engine.replaceSheets(
      [
        { name: 'A', data: grid({ '0:0': '=TWICE(B!A1)+K' }) },
        { name: 'B', data: grid({ '0:0': '5' }), rows: 3, cols: 1 },
      ],
      [{ name: 'K', formula: '=1', sheet: 'A' }]
    );
    engine.recalculate();
    expect(engine.sheetNames()).toEqual(['A', 'B']);
    expect(engine.activeSheet).toBe('A');
    expect(engine.getNames().map((n) => n.name)).toEqual(['K']);
    expect(engine.getSheetData('A').get('0:0')?.displayValue).toBe('11');
    expect(() => engine.replaceSheets([])).toThrow();
    expect(() => engine.replaceSheets([{ name: 'X', data: new Map() }, { name: 'x', data: new Map() }])).toThrow();
  });
});

describe('SUBTOTAL reference reads', () => {
  it('keeps subtotal and ordinary reads of the same range separate, including errors and a changed nested formula', () => {
    const hidden = new Set([1]);
    const engine = new FormulaEngine({ filteredRows: () => hidden });
    const data = grid({
      '0:0': '3', '1:0': '=1/0', '2:0': '=SUBTOTAL(9,A1)',
      '0:1': '=SUM(A1:A3)', '1:1': '=SUBTOTAL(109,A1:A3)', '2:1': '=SUBTOTAL(103,A1:A3)',
    });
    engine.setData(data);
    engine.recalculate();
    expect(engine.cellValue('0:1')).toEqual({ error: '#DIV/0!' });
    expect(engine.cellValue('1:1')).toBe(3);
    expect(engine.cellValue('2:1')).toBe(1);
    data.get('2:0')!.rawValue = '=A1';
    engine.recalculateAffected(['2:0']);
    expect(engine.cellValue('1:1')).toBe(6);
    hidden.clear();
    engine.recalculateFilters(['Sheet1']);
    expect(engine.cellValue('1:1')).toEqual({ error: '#DIV/0!' });
    expect(engine.cellValue('2:1')).toBe(3);
  });

  it('keeps a self-reference circular even if an earlier subtotal skipped that cell', () => {
    const engine = new FormulaEngine();
    engine.setData(grid({ '0:1': '=SUBTOTAL(9,A1:A2)', '0:0': '=SUBTOTAL(9,A1:A2)', '1:0': '3' }));
    engine.recalculate();
    expect(engine.cellValue('0:1')).toBe(3);
    expect(engine.cellValue('0:0')).toEqual({ error: '#CIRC!' });
  });

  it('reads the visible part of a spill even when its anchor is filtered before the first commit', () => {
    const engine = new FormulaEngine({ filteredRows: () => new Set([1]) });
    engine.setData(grid({ '1:0': '=SEQUENCE(3)' }));
    expect(engine.evaluateValue('=SUBTOTAL(9,A2:A4)')).toBe(5);
    expect(engine.evaluateValue('=SUBTOTAL(9,A2#)')).toBe(5);
  });

  it('skips spill children of a nested subtotal and follows changes to the anchor', () => {
    const hidden = new Set<number>();
    const engine = new FormulaEngine({ filteredRows: () => hidden });
    const data = grid({
      '0:0': '10', '1:0': '20', '0:1': '=SUBTOTAL({9;9},A1:A2)',
      '0:2': '=SUBTOTAL(9,B1:B2)', '1:2': '=SUBTOTAL(9,B1#)', '2:2': '=SUBTOTAL(9,B2)', '3:2': '=SUM(B1#)',
    });
    engine.setData(data);
    expect(engine.evaluateValue('=SUBTOTAL(9,B1#)')).toBe(0);
    engine.recalculate();
    const results = () => ['0:2', '1:2', '2:2', '3:2'].map((key) => engine.cellValue(key));
    expect(results()).toEqual([0, 0, 0, 60]);
    expect(engine.evaluateValue('=SUBTOTAL(9,B2)')).toBe(0);
    hidden.add(0);
    engine.recalculateFilters(['Sheet1']);
    expect(results()).toEqual([0, 0, 0, 40]);
    data.get('0:1')!.rawValue = '=SEQUENCE(2)';
    engine.recalculateAffected(['0:1']);
    expect(results()).toEqual([2, 2, 2, 3]);
  });

  it('updates spilled results and their readers without rolling volatile inputs again', () => {
    const hidden = new Set<number>();
    const engine = new FormulaEngine({ filteredRows: () => hidden });
    let calls = 0;
    engine.registerFunction('TICK', () => ++calls, { volatile: true });
    engine.setData(grid({
      '0:0': '=TICK()', '1:0': '2', '2:0': '3',
      '0:1': '=SUBTOTAL({9;2},A1:A3)', '0:2': '=B2*10',
    }));
    engine.recalculate();
    expect(engine.cellValue('0:2')).toBe(30);
    hidden.add(1);
    engine.recalculateFilters(['Sheet1']);
    expect(calls).toBe(1);
    expect(engine.cellValue('0:1')).toBe(4);
    expect(engine.cellValue('0:2')).toBe(20);
  });

  it('uses the original deadline for the saved-filter pass', () => {
    const wb = book();
    const sheet = wb.sheets[0];
    sheet.filter = {
      range: { start: { row: 0, col: 0 }, end: { row: 1, col: 0 } },
      columns: [{ col: 0, values: [] }],
    };
    sheet.cells['3:0'] = { rawValue: '=SUBTOTAL(9,A1:A2)+TICK()' };
    let expired = false;
    const clock = vi.spyOn(Date, 'now').mockImplementation(() => expired ? 2 : 0);
    try {
      expect(() => HeadlessWorkbook.load(wb, {
        functions: { TICK: () => { expired = true; return 0; } },
        deadline: 1,
      })).toThrow(EvalTimeoutError);
    } finally {
      clock.mockRestore();
    }
  });
});

describe('display.ts', () => {
  it('formats number cells, formulas and spilled values alike', () => {
    const engine = new FormulaEngine();
    const data = prepareCells(engine, grid({ '0:0': '1234.5', '1:0': '=A1*2', '0:1': '=SEQUENCE(2)*1000', '1:1': '' }));
    const currency = { numberFormat: { type: 'currency' as const } };
    data.get('0:0')!.format = currency;
    data.get('1:0')!.format = currency;
    data.set('1:1', { rawValue: '', displayValue: '', type: 'text', format: currency });
    engine.setData(data);
    engine.recalculate();
    for (const [key, cell] of data) applyDisplay(engine, key, cell);
    expect(data.get('1:0')!.displayValue).toBe('$2,469.00');
    expect(data.get('1:1')!.displayValue).toBe('$2,000.00');
    expect(plainNumber(engine, '1:1', data.get('1:1')!)).toBe(2000);
    const plain: CellData = { ...data.get('1:0')!, format: undefined };
    expect(displayText(engine, '1:0', plain)).toBe('2469');
  });

  it('prepares literals with their display, formulas blank, and no computed fields', () => {
    const engine = new FormulaEngine();
    const prepared = prepareCells(engine, [
      ['0:0', { rawValue: '0.5', displayValue: 'stale', type: 'text', format: { numberFormat: { type: 'percent', decimals: 0 } } }],
      ['1:0', { rawValue: '=A1', displayValue: '50%', type: 'number', spill: { rows: 2, cols: 1 } }],
      ['2:0', { rawValue: '', displayValue: '7', type: 'number', spilledFrom: '1:0' }],
    ]);
    expect(prepared.get('0:0')).toMatchObject({ displayValue: '50%', type: 'number' });
    expect(prepared.get('1:0')).toEqual({ rawValue: '=A1', displayValue: '', type: 'text' });
    expect(prepared.has('2:0')).toBe(false);
  });
});

describe('HeadlessWorkbook', () => {
  it('takes its filter snapshot from the supplied local rows and keeps it when values change', () => {
    const wb = book();
    wb.sheets[1].filter = {
      range: { start: { row: 0, col: 0 }, end: { row: 2, col: 0 } },
      columns: [{ col: 0, values: ['2'] }],
    };
    wb.sheets[2].cells['0:0'].rawValue = '=SUBTOTAL(9,Rows!A:A)';
    const loaded = HeadlessWorkbook.load(wb, { sheetCells: { s2: grid({ '1:0': '1', '2:0': '2' }) } });
    expect(loaded.cell('s3', 'A1')?.value).toBe(2);
    loaded.setSheetCells('s2', grid({ '1:0': '2', '2:0': '9' }));
    expect(loaded.cell('s3', 'A1')?.value).toBe(9);
  });

  it('fills local sheets from sheetCells and recomputes when they change', () => {
    const wb = HeadlessWorkbook.load(book(), {
      sheetCells: { s2: { '0:0': { rawValue: '1' }, '1:0': { rawValue: '2' } } },
    });
    expect(wb.cell('s3', 'A1')).toMatchObject({ key: '0:0', ref: 'A1', value: 6, display: '6', type: 'number' });
    wb.setSheetCells('s2', grid({ '0:0': '10', '1:0': '20', '2:0': '30' }));
    expect(wb.cell('s3', '0:0')?.value).toBe(120);
  });

  it('grows a local sheet to the rows it is given, so whole columns read all of them', () => {
    const rows = (n: number) => grid(Object.fromEntries(Array.from({ length: n }, (_, r) => [`${r}:0`, '10'])));
    const total = book({
      sheets: [
        { id: 'local', name: 'Rows', rows: 2, cols: 1, cells: {}, local: true },
        { id: 'sum', name: 'Sum', rows: 5, cols: 5, cells: { '0:0': { rawValue: '=SUM(Rows!A:A)' } } },
      ],
      names: [],
    });
    const wb = HeadlessWorkbook.load(total, { sheetCells: { local: rows(7) } });
    expect(wb.sheets[0]).toMatchObject({ rows: 7, cols: 1 });
    expect(wb.cell('sum', 'A1')?.value).toBe(70);
    wb.setSheetCells('local', rows(40));
    expect(wb.sheets[0]).toMatchObject({ rows: 40, cols: 1 });
    expect(wb.cell('sum', 'A1')?.value).toBe(400);
    // Fewer rows keep the size, unless one is given; never smaller than the cells
    wb.setSheetCells('local', rows(3));
    expect(wb.sheets[0]).toMatchObject({ rows: 40, cols: 1 });
    wb.setSheetCells('local', rows(3), { rows: 4, cols: 2 });
    expect(wb.sheets[0]).toMatchObject({ rows: 4, cols: 2 });
    wb.setSheetCells('local', rows(9), { rows: 1 });
    expect(wb.sheets[0]).toMatchObject({ rows: 9, cols: 2 });
    expect(wb.cell('sum', 'A1')?.value).toBe(90);
    expect(wb.render()[0]).toMatchObject({ rows: 9, cols: 2 });
  });

  it('renders every cell with its key, reference, raw value, typed value and display', () => {
    const [data] = renderWorkbook(book());
    expect(data).toMatchObject({ id: 's1', name: 'Data', rows: 10, cols: 4 });
    const byKey = Object.fromEntries(data.cells.map((c) => [c.key, c]));
    expect(byKey['2:0']).toEqual({ key: '2:0', ref: 'A3', raw: '=A1+A2', value: 0.30000000000000004, type: 'number', display: '0.3' });
    expect(byKey['0:1']).toMatchObject({ spill: { rows: 3, cols: 1 }, value: 1 });
    expect(byKey['2:1']).toMatchObject({ raw: '', spilledFrom: '0:1', value: 3, display: '3' });
    expect(data.cells.map((c) => c.key)).toEqual(['0:0', '0:1', '1:0', '1:1', '2:0', '2:1', '3:0']);
  });

  it('pages through a sheet by range', () => {
    const wb = HeadlessWorkbook.load(book());
    expect(wb.cells('s1', 'A2:B3').map((c) => c.ref)).toEqual(['A2', 'B2', 'A3', 'B3']);
    expect(wb.cells('s1', { start: { row: 3, col: 0 }, end: { row: 9, col: 3 } }).map((c) => c.ref)).toEqual(['A4']);
    expect(() => wb.cells('s1', 'nonsense')).toThrow(RangeError);
    expect(() => wb.cells('nope')).toThrow(RangeError);
    expect(wb.cell('s1', 'D9')).toBeNull();
  });

  it('gives an error its code, and runs custom functions', () => {
    const wb = HeadlessWorkbook.load(
      book({ sheets: [{ id: 'x', name: 'X', rows: 5, cols: 5, cells: { '0:0': { rawValue: '=1/0' }, '1:0': { rawValue: '=HOST(2)' } } }], names: [] }),
      { functions: { HOST: { fn: (_ctx, x) => Number(x) + 40, options: { args: ['number'] } } } }
    );
    expect(wb.cell('x', 'A1')).toMatchObject({ type: 'error', error: '#DIV/0!', value: { error: '#DIV/0!' } });
    expect(wb.cell('x', 'A2')?.value).toBe(42);
  });

  it('refuses sheetCells for a sheet it does not have', () => {
    expect(() => HeadlessWorkbook.load(book(), { sheetCells: { nope: {} } })).toThrow(RangeError);
  });
});
