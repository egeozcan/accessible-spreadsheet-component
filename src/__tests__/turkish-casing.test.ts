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

const display = (el: Y11nSpreadsheet, key: string) => el.getData().get(key)?.displayValue ?? '';

beforeEach(() => {
  document.body.innerHTML = '';
});

describe('Turkish İ in the spreadsheet', () => {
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
});
