// @vitest-environment jsdom
/** What the grid shows after a function was registered, without anything else that draws it. */
import { afterEach, expect, it } from 'vitest';
import '../y11n-spreadsheet.js';
import { cellEl, mount, range } from './object-helpers.js';

afterEach(() => {
  document.body.innerHTML = '';
});

it('registerFunction() draws conditional formats and invalid marks that use the function', async () => {
  const el = await mount({ '0:0': '5', '1:0': '7', '0:1': '=ODDISH(A1)' });
  el.addConditionalFormat({ range: range(0, 0, 1, 0), condition: { type: 'formula', formula: '=ODDISH(A1)' }, format: { bold: true } });
  el.addValidation({ ranges: [range(0, 0, 1, 0)], type: 'custom', formula1: '=NOT(ODDISH(A1))' });
  await el.updateComplete;
  const look = () => ['0:0', '1:0'].map((key) => [cellEl(el, key).style.fontWeight, cellEl(el, key).getAttribute('aria-invalid')]);
  const register = async (odd: (n: number) => boolean) => {
    el.registerFunction('ODDISH', (_ctx, n) => odd(Number(n)));
    await el.updateComplete;
    return look();
  };
  expect(await register((n) => n === 5)).toEqual([['bold', 'true'], ['', null]]);
  expect(cellEl(el, '0:1').textContent).toContain('TRUE');
  expect(await register((n) => n === 7)).toEqual([['', null], ['bold', 'true']]);
  expect(cellEl(el, '0:1').textContent).toContain('FALSE');
});
