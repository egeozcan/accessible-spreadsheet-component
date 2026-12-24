// @vitest-environment jsdom
/** Data tables (`=TABLE(…)`) in the grid: edits, undo, rows inserted, and the stored workbook. */
import { afterEach, describe, expect, it } from 'vitest';
import type { Y11nSpreadsheet } from '../y11n-spreadsheet.js';
import { renderWorkbook } from '../engine/headless.js';
import { mount, raw, shown, type } from './object-helpers.js';

let el: Y11nSpreadsheet;
afterEach(() => el.remove());

/** B1 years, B2 amount, B3 the payment; the table has years across E1:F1 and amounts down D2:D3. */
const CELLS = { '0:1': '4', '1:1': '100', '2:1': '=B2/B1', '0:3': '=B3', '0:4': '1', '0:5': '2', '1:3': '100', '2:3': '200', '1:4': '=TABLE(B1,B2)' };

const table = (rows: number[], cols: number[], first = 1) => rows.map((r) => cols.map((c) => shown(el, `${first + r}:${4 + c}`)));

describe('a data table in the grid', () => {
  it('follows edits of its values, its formula and the cell that ends it, and their undo', async () => {
    el = await mount(CELLS);
    expect(table([0, 1], [0, 1])).toEqual([['100', '50'], ['200', '100']]);

    await type(el, 1, 3, '1000');
    expect(table([0, 1], [0, 1])).toEqual([['1000', '500'], ['200', '100']]);
    await type(el, 3, 3, '300');
    expect(table([2], [0, 1])).toEqual([['300', '150']]);
    await type(el, 2, 1, '=B2/B1+1');
    expect(table([0, 1, 2], [0, 1])).toEqual([['1001', '501'], ['201', '101'], ['301', '151']]);
    // The inputs' own values don't matter to it
    await type(el, 0, 1, '8');
    expect(table([0, 1, 2], [0, 1])).toEqual([['1001', '501'], ['201', '101'], ['301', '151']]);
    expect(shown(el, '2:1')).toBe('13.5');

    for (let i = 0; i < 4; i++) el.undo();
    expect(table([0, 1, 2], [0, 1])).toEqual([['100', '50'], ['200', '100'], ['', '']]);
  });

  it('moves with rows inserted above, and grows no further than its values', async () => {
    el = await mount(CELLS);
    el.insertRows(0, 2);
    await el.updateComplete;
    expect(raw(el, '3:4')).toBe('=TABLE(B3,B4)');
    expect(table([0, 1], [0, 1], 3)).toEqual([['100', '50'], ['200', '100']]);
    el.undo();
    expect(raw(el, '1:4')).toBe('=TABLE(B1,B2)');
    expect(table([0, 1], [0, 1])).toEqual([['100', '50'], ['200', '100']]);
  });

  it('is stored as its formula, and shows the same without a grid', async () => {
    el = await mount(CELLS);
    const workbook = el.getWorkbook();
    expect(workbook.sheets[0].cells['1:4']).toEqual({ rawValue: '=TABLE(B1,B2)' });
    expect(workbook.sheets[0].cells['2:5']).toBeUndefined();
    const cells = new Map(renderWorkbook(workbook)[0].cells.map((c) => [c.key, c.display]));
    for (const key of ['1:4', '1:5', '2:4', '2:5']) expect(cells.get(key)).toBe(shown(el, key));
    el.loadWorkbook(workbook);
    await el.updateComplete;
    expect(table([0, 1], [0, 1])).toEqual([['100', '50'], ['200', '100']]);
  });
});
