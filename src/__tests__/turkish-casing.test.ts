// @vitest-environment jsdom
import { beforeEach, describe, expect, it } from 'vitest';
import type { CellData, GridData } from '../types.js';
import type { Y11nSpreadsheet } from '../y11n-spreadsheet.js';
import { foldCase } from '../index.js';

function data(entries: Record<string, string>): GridData {
  const map: GridData = new Map();
  for (const [key, rawValue] of Object.entries(entries)) {
    map.set(key, { rawValue, displayValue: rawValue, type: 'text' } as CellData);
  }
  return map;
}

async function createSpreadsheet(entries: Record<string, string> = {}) {
  const el = document.createElement('y11n-spreadsheet') as Y11nSpreadsheet;
  el.rows = 20;
  el.cols = 8;
  el.data = data(entries);
  document.body.appendChild(el);
  await el.updateComplete;
  return el;
}

const raw = (el: Y11nSpreadsheet, key: string) => el.getData().get(key)?.rawValue ?? '';
const display = (el: Y11nSpreadsheet, key: string) => el.getData().get(key)?.displayValue ?? '';
const fire = (el: Y11nSpreadsheet, type: string, detail?: unknown) =>
  el
    .shadowRoot!.querySelector('y11n-name-manager')!
    .dispatchEvent(new CustomEvent(type, { detail, bubbles: true, composed: true }));
const undo = (el: Y11nSpreadsheet) => (el as unknown as { _undo(): void })._undo();

beforeEach(() => {
  document.body.innerHTML = '';
});

describe('Turkish İ and Unicode names in the spreadsheet', () => {
  it('exports foldCase', () => {
    expect(foldCase('İSTANBUL')).toBe('istanbul');
  });

  it('finds sheets ignoring the case of İ', async () => {
    const el = await createSpreadsheet({ '0:0': "='istanbul'!A1*2" });
    el.addSheet('İstanbul', { data: data({ '0:0': '34' }) });
    await el.updateComplete;
    expect(display(el, '0:0')).toBe('68');
    expect(() => el.addSheet('ISTANBUL')).toThrow(RangeError);
    expect(el.getSheetData('istanbul').get('0:0')?.rawValue).toBe('34');
    expect(el.activateSheet('ISTANBUL')).toBe(true);
    expect(el.activeSheet).toBe('İstanbul');
  });

  it('defines, uses, renames and removes a name with Turkish letters', async () => {
    const el = await createSpreadsheet({ '0:0': '100', '0:1': '=A1*KDV_Oranı', '1:1': '=A1*kdv_oranı' });
    el.defineName('KDV_Oranı', '=0.2');
    await el.updateComplete;
    expect([display(el, '0:1'), display(el, '1:1')]).toEqual(['20', '20']);

    await el.openNameManager();
    fire(el, 'name-save', { name: 'Vergi_Oranı', refersTo: '=0.2', sheet: 'Sheet1', previous: 'KDV_Oranı' });
    await el.updateComplete;
    expect([raw(el, '0:1'), raw(el, '1:1')]).toEqual(['=A1*Vergi_Oranı', '=A1*Vergi_Oranı']);
    expect(display(el, '0:1')).toBe('20');

    // Only the case of İ changes: the same name, not a rename
    fire(el, 'name-save', { name: 'VERGİ_ORANı', refersTo: '=0.5', sheet: 'Sheet1', previous: 'Vergi_Oranı' });
    await el.updateComplete;
    expect(el.getNames()).toEqual([{ name: 'VERGİ_ORANı', refersTo: '=0.5', sheet: 'Sheet1' }]);
    expect(raw(el, '0:1')).toBe('=A1*Vergi_Oranı');
    expect(display(el, '0:1')).toBe('50');

    fire(el, 'name-remove', { name: 'vergi_oranı' });
    await el.updateComplete;
    expect(el.getNames()).toEqual([]);
    expect(display(el, '0:1')).toBe('#NAME?');
  });

  it('undoing a row insertion moves a name whose İ changed case since', async () => {
    const el = await createSpreadsheet({ '1:0': '7', '0:1': '=İl' });
    el.defineName('İl', '=A2');
    el.insertRows(0, 1);
    await el.updateComplete;
    expect(el.getNames()).toEqual([{ name: 'İl', refersTo: '=A3', sheet: 'Sheet1' }]);
    await el.openNameManager();
    fire(el, 'name-save', { name: 'il', refersTo: '=A3', sheet: 'Sheet1', previous: 'İl' });
    await el.updateComplete;
    undo(el);
    await el.updateComplete;
    expect(el.getNames()).toEqual([{ name: 'il', refersTo: '=A2', sheet: 'Sheet1' }]);
    expect(display(el, '0:1')).toBe('7');
  });

  it('a Unicode name survives row and sheet changes in formulas', async () => {
    const el = await createSpreadsheet({ '0:0': '5', '4:0': '=A1*Şube2+Satış!A1' });
    el.addSheet('Satış', { data: data({ '0:0': '1' }) });
    el.defineName('Şube2', '=3');
    await el.updateComplete;
    expect(display(el, '4:0')).toBe('16');
    el.insertRows(0, 1);
    await el.updateComplete;
    expect(raw(el, '5:0')).toBe('=A2*Şube2+Satış!A1');
    el.renameSheet('satış', 'Satışlar');
    await el.updateComplete;
    expect(raw(el, '5:0')).toBe('=A2*Şube2+Satışlar!A1');
    expect(display(el, '5:0')).toBe('16');
  });
});
