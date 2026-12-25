// @vitest-environment jsdom
import { afterEach, describe, expect, it } from 'vitest';
import { tickTexts } from '../charts/format.js';
import { ClipboardManager } from '../controllers/clipboard-manager.js';
import { renderWorkbook } from '../engine/headless.js';
import { type Workbook, WorkbookError, type WorkbookSheet, parseWorkbook } from '../engine/workbook.js';
import { TR_TR } from '../locale/locale.js';
import { type CellFormat, formatsEqual } from '../types.js';
import { cloneCell } from '../utils/cells.js';
import type { Y11nSpreadsheet } from '../y11n-spreadsheet.js';
import '../y11n-spreadsheet.js';

/** Number format codes, borders, fonts and indents through everything that stores, shows or copies a cell's format. */

const custom = (code: string): CellFormat => ({ numberFormat: { type: 'custom', code } });

const book = (cells: WorkbookSheet['cells']): Workbook => ({
  format: 'y11n-workbook',
  version: 1,
  sheets: [{ id: 'one', name: 'One', rows: 10, cols: 5, cells }],
});

async function mount(cells: WorkbookSheet['cells'], locale?: string): Promise<Y11nSpreadsheet> {
  const el = document.createElement('y11n-spreadsheet') as Y11nSpreadsheet;
  if (locale) el.locale = locale;
  document.body.appendChild(el);
  el.loadWorkbook(book(cells));
  await el.updateComplete;
  return el;
}

const editor = (el: Y11nSpreadsheet) => el.shadowRoot!.querySelector('#editor') as HTMLInputElement;
const shown = (el: Y11nSpreadsheet, row: number, col: number) =>
  el.shadowRoot!.querySelector(`[data-row="${row}"][data-col="${col}"] .cell-text`)!.textContent!.trim();

async function press(el: Y11nSpreadsheet, target: Element, key: string) {
  target.dispatchEvent(new KeyboardEvent('keydown', { key, bubbles: true, composed: true }));
  await el.updateComplete;
}

/** Opens the editor on a cell and gives what it starts with; with `value`, enters that. */
async function edit(el: Y11nSpreadsheet, ref: string, value?: string): Promise<string> {
  el.goTo(ref);
  await el.updateComplete;
  await press(el, el.shadowRoot!.querySelector('.ls-grid')!, 'F2');
  const start = editor(el).value;
  if (value === undefined) await press(el, editor(el), 'Escape');
  else {
    editor(el).value = value;
    editor(el).dispatchEvent(new Event('input', { bubbles: true }));
    await press(el, editor(el), 'Enter');
  }
  return start;
}

afterEach(() => {
  document.body.innerHTML = '';
});

describe('custom formats in the grid', () => {
  it('shows numbers, formulas and text through the code', async () => {
    const el = await mount({
      '0:0': { rawValue: '1500000', format: custom('[>=1000000]0.0,,"M";0') },
      '0:1': { rawValue: '=A1/1000', format: custom('[>=1000000]0.0,,"M";0') },
      '1:0': { rawValue: 'Ann', format: custom('0;-0;0;"Dear "@') },
      '1:1': { rawValue: '=A2', format: custom('0;-0;0;"Dear "@') },
    });
    expect([shown(el, 0, 0), shown(el, 0, 1), shown(el, 1, 0), shown(el, 1, 1)]).toEqual(['1.5M', '1500', 'Dear Ann', 'Dear Ann']);
    // The text itself is what is stored, sorted, filtered and read by formulas
    expect(el.getData().get('1:0')?.displayValue).toBe('Ann');
    expect(el.getData().get('1:1')?.displayValue).toBe('Ann');
  });

  it('shows them in the reader\'s locale, and stores the en-US code', async () => {
    const el = await mount({ '0:0': { rawValue: '1234.5', format: custom('#,##0.00') }, '0:1': { rawValue: '45000', format: custom('d mmmm yyyy') } }, 'tr-TR');
    expect([shown(el, 0, 0), shown(el, 0, 1)]).toEqual(['1.234,50', '15 Mart 2023']);
    expect(el.getData().get('0:0')?.displayValue).toBe('1,234.50');
    expect(el.getCellFormat('0:0')).toEqual(custom('#,##0.00'));
  });

  it('is the same without a grid', async () => {
    const cells: WorkbookSheet['cells'] = {
      '0:0': { rawValue: '-1234.5', format: custom('#,##0.00;(#,##0.00)') },
      '0:1': { rawValue: 'x', format: custom('0;0;0;@"!"') },
      '0:2': { rawValue: '=TODAY()-TODAY()-1', format: custom('yyyy') },
      '0:3': { rawValue: 'TRUE', format: custom('0;0;0;@"!"') },
    };
    const el = await mount(cells);
    const rendered = renderWorkbook(book(cells))[0].cells;
    const texts = Object.keys(cells).map((key) => rendered.find((c) => c.key === key)!.display);
    expect(texts).toEqual(['(1,234.50)', 'x!', '########', 'TRUE']);
    expect(texts).toEqual([0, 1, 2, 3].map((col) => shown(el, 0, col)));
  });

  it('edits percents and dates in full, and keeps their code', async () => {
    const el = await mount({ '0:0': { rawValue: '0.1234', format: custom('0%;[Red]-0%') }, '0:1': { rawValue: '45000', format: custom('d mmm') }, '0:2': { rawValue: '5', format: custom('0.0" kg"') } });
    expect(await edit(el, 'A1')).toBe('12.34%');
    expect(await edit(el, 'B1')).toBe('2023-03-15');
    expect(await edit(el, 'C1')).toBe('5');
    await edit(el, 'A1', '50%');
    await edit(el, 'B1', '2023-04-01');
    expect(el.getData().get('0:0')).toMatchObject({ rawValue: '0.5', displayValue: '50%', format: custom('0%;[Red]-0%') });
    expect(el.getData().get('0:1')).toMatchObject({ rawValue: '45017', displayValue: '1 Apr', format: custom('d mmm') });
    // As in Excel, a bare number typed over a percent is one
    await edit(el, 'A1', '7');
    expect(el.getData().get('0:0')?.rawValue).toBe('0.07');
  });

  it('changes the decimals in the code, as one undo step', async () => {
    const el = await mount({ '0:0': { rawValue: '5', format: custom('0.0" kg";(0.0)') }, '0:1': { rawValue: '45000', format: custom('d mmm') } });
    el.goTo('A1:B1');
    el.changeDecimals(1);
    expect(el.getCellFormat('0:0')).toEqual(custom('0.00" kg";(0.00)'));
    expect(el.getCellFormat('0:1')).toEqual(custom('d mmm'));
    await el.updateComplete;
    expect(el.shadowRoot!.querySelector('[role="log"]')!.textContent!.trim()).toBe('2 decimal places');
    el.undo();
    expect(el.getCellFormat('0:0')).toEqual(custom('0.0" kg";(0.0)'));
    expect(el.getData().get('0:0')?.displayValue).toBe('5.0 kg');
  });

  it('round-trips through a workbook', async () => {
    const cells: WorkbookSheet['cells'] = { '0:0': { rawValue: '5', format: custom('[Blue]0.0;[Red]-0.0') } };
    const el = await mount(cells);
    expect(el.getWorkbook().sheets[0].cells).toEqual(cells);
  });
});

describe('stored formats', () => {
  const problems = (format: unknown): string[] => {
    try {
      parseWorkbook(book({ '0:0': { rawValue: '1', format: format as CellFormat } }));
      return [];
    } catch (e) {
      if (!(e instanceof WorkbookError)) throw e;
      return e.problems.map((p) => `${p.path.replace('sheets[0].cells["0:0"].format.', '')} ${p.message}`);
    }
  };
  const stored = (format: unknown) => parseWorkbook(book({ '0:0': { rawValue: '1', format: format as CellFormat } })).sheets[0].cells['0:0'].format;

  it('needs a code that can be read', () => {
    expect(problems(custom('0"'))).toEqual(['numberFormat.code must be a number format code (quote, at character 2)']);
    expect(problems(custom(''))).toEqual(['numberFormat.code must be a number format code (empty, at character 1)']);
    expect(problems({ numberFormat: { type: 'custom' } })).toHaveLength(1);
    expect(problems(custom('0'.repeat(256)))).toHaveLength(1);
    expect(stored({ numberFormat: { type: 'custom', code: '0.0', evil: 1 } })).toEqual(custom('0.0'));
    // A code says nothing for the other types
    expect(stored({ numberFormat: { type: 'percent', code: '0.0' } })).toEqual({ numberFormat: { type: 'percent' } });
  });

  it('checks borders, font and indent', () => {
    const format: CellFormat = { fontFamily: `"Segoe UI", 'Open Sans', Çağrı-2`, indent: 3, borders: { top: { style: 'thin' }, left: { style: 'double', color: '#ff0000' } } };
    expect(stored(format)).toEqual(format);
    expect(stored({ borders: { inside: { style: 'thin' }, top: { style: 'thin', width: 3 } } })).toEqual({ borders: { top: { style: 'thin' } } });
    expect(stored({ indent: 1, borders: {} })).toEqual({ indent: 1 });
    expect(problems({ borders: { top: { style: 'wavy' }, left: null, right: { style: 'thin', color: 'url(x)' } } }).map((p) => p.split(' ')[0])).toEqual([
      'borders.top', 'borders.right.color', 'borders.left',
    ]);
    expect(problems({ borders: 1 })).toHaveLength(1);
    for (const fontFamily of ['', ' ', 'a;b', 'url(x)', 'a"b', "'a\"b'\"", 'x'.repeat(129), 5]) expect(problems({ fontFamily }), String(fontFamily)).toHaveLength(1);
    for (const indent of [-1, 1.5, 16, '2']) expect(problems({ indent }), String(indent)).toHaveLength(1);
  });

  it('are compared and copied with all their parts', () => {
    const format: CellFormat = { ...custom('0.0'), borders: { top: { style: 'thin' } } };
    expect(formatsEqual(format, { ...custom('0.0'), borders: { top: { style: 'thin' } } })).toBe(true);
    expect(formatsEqual(format, { ...custom('0.00'), borders: { top: { style: 'thin' } } })).toBe(false);
    expect(formatsEqual(format, { ...custom('0.0'), borders: { top: { style: 'thin', color: '#000' } } })).toBe(false);
    expect(formatsEqual(format, custom('0.0'))).toBe(false);
    const copy = cloneCell({ rawValue: '1', displayValue: '1.0', type: 'number', format });
    expect(copy.format).toEqual(format);
    expect(copy.format!.borders!.top).not.toBe(format.borders!.top);
  });

  it('come from the clipboard only with a code that can be read', () => {
    const manager = new ClipboardManager() as unknown as { _sanitizeFormat(format: unknown): CellFormat | undefined };
    expect(manager._sanitizeFormat(custom('0.0"x"'))).toEqual(custom('0.0"x"'));
    expect(manager._sanitizeFormat(custom('0"'))).toBeUndefined();
    expect(manager._sanitizeFormat({ numberFormat: { type: 'custom', code: 5 } })).toBeUndefined();
  });
});

describe('custom formats elsewhere', () => {
  it('label the ticks of a chart, unless they round two to the same text', () => {
    const scale = (ticks: number[], decimals = 0) => ({ ticks, decimals }) as Parameters<typeof tickTexts>[0];
    const texts = (ticks: number[], code: string, decimals?: number) => tickTexts(scale(ticks, decimals), custom(code).numberFormat, null);
    expect(texts([0, 1000, 2000], '0.0,"K"')).toEqual(['0.0K', '1.0K', '2.0K']);
    expect(texts([0, 0.5, 1], '0" kg"', 1)).toEqual(['0.0', '0.5', '1.0']);
    expect(texts([0, 0.005, 0.01], '0%', 3)).toEqual(['0.0%', '0.5%', '1.0%']);
    expect(texts([45000, 45000.5], 'd mmm')).toEqual(['15 Mar', '15 Mar']);
    expect(tickTexts(scale([0, 1.5]), custom('0.0').numberFormat, TR_TR)).toEqual(['0,0', '1,5']);
  });
});
