// @vitest-environment jsdom
import { afterEach, describe, expect, it } from 'vitest';
import type { CellData, GridData } from '../types.js';
import type { Y11nSpreadsheet } from '../y11n-spreadsheet.js';
import '../y11n-spreadsheet.js';

/** Sheet protection: locked by default, `unlocked` cells stay editable, structure protection for the workbook. */

function data(entries: Record<string, string | Partial<CellData>>): GridData {
  const map: GridData = new Map();
  for (const [key, value] of Object.entries(entries)) {
    const cell = typeof value === 'string' ? { rawValue: value } : value;
    const rawValue = cell.rawValue ?? '';
    const type = rawValue !== '' && !isNaN(Number(rawValue)) ? 'number' : 'text';
    map.set(key, { displayValue: rawValue, type, ...cell, rawValue } as CellData);
  }
  return map;
}

async function createSpreadsheet(rows = 20, cols = 6): Promise<Y11nSpreadsheet> {
  const el = document.createElement('y11n-spreadsheet') as Y11nSpreadsheet;
  el.rows = rows;
  el.cols = cols;
  document.body.appendChild(el);
  await el.updateComplete;
  return el;
}

const grid = (el: Y11nSpreadsheet) => el.shadowRoot!.querySelector('.ls-grid') as HTMLElement;
const range = (r1: number, c1: number, r2: number, c2: number) => ({
  start: { row: r1, col: c1 },
  end: { row: r2, col: c2 },
});

async function press(el: Y11nSpreadsheet, key: string, mods: KeyboardEventInit = {}) {
  grid(el).dispatchEvent(new KeyboardEvent('keydown', { key, bubbles: true, composed: true, ...mods }));
  await el.updateComplete;
}

describe('sheet protection', () => {
  let sheet: Y11nSpreadsheet;

  afterEach(() => sheet?.remove());

  describe('the unlocked flag', () => {
    it('stays on a cell whose value is cleared', async () => {
      sheet = await createSpreadsheet();
      sheet.setData(data({ '0:0': { rawValue: 'a', unlocked: true } }));
      sheet.goTo('A1');
      await press(sheet, 'Delete');
      expect(sheet.getData().get('0:0')).toMatchObject({ rawValue: '', unlocked: true });
    });

    it('moves with its cell when rows are inserted, also between cells of the same value', async () => {
      sheet = await createSpreadsheet();
      sheet.setData(data({ '0:0': 'x', '1:0': { rawValue: 'x', unlocked: true }, '3:0': { rawValue: '', unlocked: true } }));
      sheet.insertRows(0);
      const cells = sheet.getData();
      expect(cells.get('1:0')?.unlocked).toBeUndefined();
      expect(cells.get('2:0')).toMatchObject({ rawValue: 'x', unlocked: true });
      expect(cells.has('3:0')).toBe(false);
      expect(cells.get('4:0')).toMatchObject({ rawValue: '', unlocked: true });
      sheet.undo();
      expect(sheet.getData().get('1:0')).toMatchObject({ rawValue: 'x', unlocked: true });
      expect(sheet.getData().get('0:0')?.unlocked).toBeUndefined();
    });

    it('moves with its cell when sorted, also between cells of the same value', async () => {
      sheet = await createSpreadsheet();
      sheet.setData(data({ '0:0': 'b', '0:1': 'x', '1:0': 'a', '1:1': { rawValue: 'x', unlocked: true } }));
      sheet.sort(range(0, 0, 1, 1), { col: 0 });
      const cells = sheet.getData();
      expect(cells.get('0:1')).toMatchObject({ rawValue: 'x', unlocked: true });
      expect(cells.get('1:1')?.unlocked).toBeUndefined();
    });
  });
});
