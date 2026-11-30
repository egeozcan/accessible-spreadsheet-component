// @vitest-environment jsdom
import { afterEach, describe, expect, it } from 'vitest';
import type { CellData, GridData, NumberFormatOptions } from '../types.js';
import { dateToSerial } from '../types.js';
import type { Y11nSpreadsheet } from '../y11n-spreadsheet.js';
import { ClipboardManager } from '../controllers/clipboard-manager.js';
import { canonicalLiteral } from '../utils/input-parse.js';
import { TR_TR } from '../locale/locale.js';
import '../y11n-spreadsheet.js';

function data(entries: Record<string, string | Partial<CellData>>): GridData {
  const map: GridData = new Map();
  for (const [key, value] of Object.entries(entries)) {
    const cell = typeof value === 'string' ? { rawValue: value } : value;
    const rawValue = cell.rawValue ?? '';
    map.set(key, { displayValue: rawValue, type: 'text', ...cell, rawValue } as CellData);
  }
  return map;
}

async function createSpreadsheet(locale: string | null = 'tr-TR', rows = 20, cols = 6): Promise<Y11nSpreadsheet> {
  const el = document.createElement('y11n-spreadsheet') as Y11nSpreadsheet;
  el.rows = rows;
  el.cols = cols;
  if (locale) el.locale = locale;
  document.body.appendChild(el);
  await el.updateComplete;
  return el;
}

/** The grid's private edit boundary, for the invariant. */
interface Boundary {
  _interpretInput(key: string, value: string, asList?: boolean): { value: string; format?: unknown; problem?: string };
  _editTextFor(cell: CellData | undefined): string;
}

const shadow = (el: Y11nSpreadsheet) => el.shadowRoot!;
const grid = (el: Y11nSpreadsheet) => shadow(el).querySelector('.ls-grid') as HTMLElement;
const editor = (el: Y11nSpreadsheet) => shadow(el).querySelector('#editor') as HTMLInputElement;
const isEditing = (el: Y11nSpreadsheet) => editor(el).style.display !== 'none';
const statusText = (el: Y11nSpreadsheet) => shadow(el).querySelector('[role="status"]')!.textContent!.trim();
const cellText = (el: Y11nSpreadsheet, key: string) =>
  shadow(el).querySelector(`[data-key="${key}"] .cell-text`)?.textContent ?? '';

async function press(el: Y11nSpreadsheet, key: string, mods: KeyboardEventInit = {}) {
  grid(el).dispatchEvent(new KeyboardEvent('keydown', { key, bubbles: true, composed: true, ...mods }));
  await el.updateComplete;
}
async function pressInEditor(el: Y11nSpreadsheet, key: string, mods: KeyboardEventInit = {}) {
  editor(el).dispatchEvent(new KeyboardEvent('keydown', { key, bubbles: true, composed: true, ...mods }));
  await el.updateComplete;
}
async function typeInEditor(el: Y11nSpreadsheet, value: string) {
  editor(el).value = value;
  editor(el).dispatchEvent(new Event('input', { bubbles: true }));
  await el.updateComplete;
}
async function enterValue(el: Y11nSpreadsheet, value: string) {
  await press(el, 'F2');
  await typeInEditor(el, value);
  await pressInEditor(el, 'Enter');
}
const cell = (el: Y11nSpreadsheet, key: string) => el.getData().get(key);
const raw = (el: Y11nSpreadsheet, key: string) => cell(el, key)?.rawValue ?? '';

afterEach(() => {
  document.body.innerHTML = '';
});

describe('shown text (tr-TR)', () => {
  it('shows numbers in the locale and keeps displayValue canonical', async () => {
    const el = await createSpreadsheet();
    el.setData(
      data({
        '0:0': { rawValue: '1234.5', format: { numberFormat: { type: 'number', decimals: 2, thousandsSep: true } } },
        '1:0': '0.25',
        '2:0': { rawValue: '0.15', format: { numberFormat: { type: 'percent', decimals: 0 } } },
        '3:0': '=A2*2',
        '4:0': '={{1.5;"Ann"}}',
      })
    );
    await el.updateComplete;
    expect(cell(el, '0:0')?.displayValue).toBe('1,234.50');
    expect(el.getShownText('0:0')).toBe('1.234,50');
    expect(cellText(el, '0:0')).toBe('1.234,50');
    expect(el.getShownText('1:0')).toBe('0,25');
    expect(el.getShownText('2:0')).toBe('%15');
    expect(el.getShownText('3:0')).toBe('0,5');
    expect(cell(el, '3:0')?.displayValue).toBe('0.5');
    expect(el.getShownText('4:0')).toBe('1,5; Ann');
    expect(statusText(el)).toBe('A1: 1.234,50');
  });

  it('without a locale shows exactly the display value', async () => {
    const el = await createSpreadsheet(null);
    el.setData(data({ '0:0': '0.25' }));
    await el.updateComplete;
    expect(el.getShownText('0:0')).toBe('0.25');
    expect(shadow(el).querySelector('.ls-wrapper')!.hasAttribute('lang')).toBe(false);
  });

  it('sets lang on the wrapper and fires locale-change', async () => {
    const el = await createSpreadsheet(null);
    const events: unknown[] = [];
    el.addEventListener('locale-change', (e) => events.push((e as CustomEvent).detail));
    el.locale = 'tr';
    await el.updateComplete;
    expect(shadow(el).querySelector('.ls-wrapper')!.getAttribute('lang')).toBe('tr-TR');
    expect(events).toEqual([{ locale: 'tr' }]);
  });

  it('sums the selection in the status bar in the locale', async () => {
    const el = await createSpreadsheet();
    el.setData(data({ '0:0': '1.5', '1:0': '2' }));
    await el.updateComplete;
    await press(el, 'ArrowDown', { shiftKey: true });
    const bar = [...shadow(el).querySelectorAll('.ls-status span')].map((s) => s.textContent).join(' ');
    expect(bar).toContain('3,5');
    expect(bar).toContain('1,75');
  });
});

describe('typed input (tr-TR)', () => {
  const cases: Array<[string, string, NumberFormatOptions | undefined]> = [
    ['1.234,56', '1234.56', { type: 'number', decimals: 2, thousandsSep: true }],
    ['1234,5', '1234.5', undefined],
    ['%15', '0.15', { type: 'percent', decimals: 0 }],
    ['30.11.2026', String(dateToSerial(2026, 10, 30)), { type: 'date', datePattern: 'DD.MM.YYYY' }],
    ['1.200 TL', '1200', { type: 'currency', decimals: 0, currencySymbol: 'TL' }],
    ['=SUM(A1;B1*1,5)', '=SUM(A1,B1*1.5)', undefined],
    ['1.5', '="1.5"', undefined],
    ['Pazartesi', 'Pazartesi', undefined],
  ];
  for (const [typed, stored, format] of cases) {
    it(`${typed} → ${stored}`, async () => {
      const el = await createSpreadsheet();
      await enterValue(el, typed);
      expect(raw(el, '0:0')).toBe(stored);
      expect(cell(el, '0:0')?.format?.numberFormat).toEqual(format);
    });
  }

  it('edits a formula in the locale and an unchanged commit keeps the stored text', async () => {
    const el = await createSpreadsheet();
    el.setData(data({ '0:0': '=SUM(1.5 ,  2)' }));
    await el.updateComplete;
    await press(el, 'F2');
    expect(editor(el).value).toBe('=SUM(1,5 ;  2)');
    await pressInEditor(el, 'Enter');
    expect(raw(el, '0:0')).toBe('=SUM(1.5 ,  2)');
  });

  it('a stray comma keeps the editor open with a Turkish message', async () => {
    const el = await createSpreadsheet();
    await enterValue(el, '=IF(A1>0,1,2)');
    expect(isEditing(el)).toBe(true);
    expect(shadow(el).querySelector('.ls-validation-message')!.textContent).toBe('Bağımsız değişkenleri ; ile ayırın');
    expect(raw(el, '0:0')).toBe('');
  });

  it('lists use the locale separator and decimal comma', async () => {
    const el = await createSpreadsheet();
    await press(el, 'F2');
    await typeInEditor(el, '1,5; Ann; 1.5');
    await pressInEditor(el, 'j', { ctrlKey: true, code: 'KeyJ' });
    await pressInEditor(el, 'Enter');
    expect(raw(el, '0:0')).toBe('={{1.5;"Ann";"1.5"}}');
    await press(el, 'ArrowUp');
    await press(el, 'F2');
    expect(editor(el).value).toBe('1,5; Ann; 1.5');
  });

  it('raw-input still writes plain numbers and formulas canonically, without formats', async () => {
    const el = await createSpreadsheet();
    el.rawInput = true;
    await el.updateComplete;
    await enterValue(el, '1234,5');
    expect(raw(el, '0:0')).toBe('1234.5');
    await enterValue(el, '%15');
    expect(raw(el, '1:0')).toBe('%15');
    await enterValue(el, '=ROUND(1,25;1)');
    expect(raw(el, '2:0')).toBe('=ROUND(1.25,1)');
  });

  it('the public formula converters', async () => {
    const el = await createSpreadsheet();
    expect(el.toLocalFormula('=SUM(A1,1.5)')).toBe('=SUM(A1;1,5)');
    expect(el.toCanonicalFormula('={1\\2;3\\4}')).toBe('={1,2;3,4}');
    el.locale = undefined;
    await el.updateComplete;
    expect(el.toLocalFormula('=SUM(A1,1.5)')).toBe('=SUM(A1,1.5)');
  });
});

describe('the tr editor invariant', () => {
  /** A deterministic pseudo-random sequence */
  function rng(seed: number) {
    return () => {
      seed = (seed * 1103515245 + 12345) & 0x7fffffff;
      return seed / 0x7fffffff;
    };
  }

  it('_interpretInput(_editTextFor(cell)) gives the raw value back, for random cells', async () => {
    const el = await createSpreadsheet('tr-TR', 200, 6);
    const random = rng(42);
    const pick = <T>(items: T[]) => items[Math.floor(random() * items.length)];
    const formats: Array<NumberFormatOptions | undefined> = [
      undefined,
      { type: 'number', decimals: 2, thousandsSep: true },
      { type: 'percent', decimals: 0 },
      { type: 'percent', decimals: 2 },
      { type: 'date', datePattern: 'DD.MM.YYYY' },
      { type: 'date', datePattern: 'YYYY-MM-DD' },
      { type: 'currency', decimals: 2, currencySymbol: '₺' },
    ];
    const formulas = ['=SUM(A1,1.5)', '={1,2;3,4}', '=IF(A1>0,"a,b",2.5)', "='My Sheet'!A1+0.5", '=A1:A3', '=T.TEST(A1:A3,B1:B3,2,1)'];
    const entries: Record<string, Partial<CellData>> = {};
    for (let r = 0; r < 150; r++) {
      const kind = Math.floor(random() * 6);
      let rawValue: string;
      if (kind === 0) rawValue = String(Math.round((random() - 0.5) * 1e6) / 100);
      else if (kind === 1) rawValue = String(Math.round(random() * 60000));
      else if (kind === 2) rawValue = pick(formulas);
      else if (kind === 3) rawValue = pick(['={{"Ann";1.5;TRUE}}', '={{"a;b";2}}', '="1.5"', '="x"']);
      else if (kind === 4) rawValue = pick(['Ann', 'TRUE', 'Salı', 'a.b', '']);
      else rawValue = String(Math.round(random() * 1000) / 1000);
      entries[`${r}:0`] = { rawValue, format: kind === 2 || kind === 3 ? undefined : { numberFormat: pick(formats) } };
    }
    el.setData(data(entries));
    await el.updateComplete;
    const b = el as unknown as Boundary;
    const failures: string[] = [];
    for (const [key, c] of el.getData()) {
      if (c.rawValue === '') continue;
      const text = b._editTextFor(c);
      // On an empty cell (no unchanged-edit rule, no existing format)
      // (a list is edited as its items, which commit as a list again)
      const asList = c.rawValue.startsWith('={{');
      const fresh = b._interpretInput('199:5', text, asList).value;
      // On the cell itself
      const own = b._interpretInput(key, text, asList).value;
      if (fresh !== c.rawValue || own !== c.rawValue) failures.push(`${key} ${c.rawValue} → ${text} → ${fresh} / ${own}`);
    }
    expect(failures).toEqual([]);
  });
});

describe('clipboard in a locale', () => {
  it('writes shown text with the canonical raw value beside it, and reads external text in the locale', () => {
    const manager = new ClipboardManager();
    manager.textOf = (_key, c) => c.displayValue.replace('.', ',');
    manager.readExternal = (text) => canonicalLiteral(text, TR_TR);
    const grid = data({ '0:0': { rawValue: '1.5', displayValue: '1.5', type: 'number' }, '0:1': 'Ann' });
    const m = manager as unknown as {
      serializeRange(d: GridData, r: unknown): string;
      _serializeRangeAsHTML(d: GridData, r: unknown): string;
    };
    const range = { start: { row: 0, col: 0 }, end: { row: 0, col: 1 } };
    expect(m.serializeRange(grid, range)).toBe('1,5\tAnn');
    const html = m._serializeRangeAsHTML(grid, range);
    expect(html).toContain('data-raw="1.5"');
    expect(html).toContain('>1,5</td>');
    // Back into a grid: data-raw wins
    expect(manager.parseHTMLTableWithFormat(html)![0].map((c) => c.value)).toEqual(['1.5', 'Ann']);
    // From outside
    expect(manager.parseTSV('1.234,5\t=SUM(A1;1,5)\t1.5', 0, 0, 10, 10).map((u) => u.value)).toEqual([
      '1234.5',
      '=SUM(A1,1.5)',
      '="1.5"',
    ]);
    expect(
      manager.parseHTMLTableWithFormat('<table><tr><td x:num="1234.5">1.234,50 TL</td><td>2,5</td></tr></table>')![0].map((c) => c.value)
    ).toEqual(['1234.5', '2.5']);
  });
});
