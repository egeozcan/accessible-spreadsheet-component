// @vitest-environment jsdom
/** Where the focus goes when someone else takes away what it is on. */
import { beforeEach, describe, expect, it } from 'vitest';
import '../y11n-spreadsheet.js';
import type { Operation } from '../collab/operation-types.js';
import type { Y11nSpreadsheet } from '../y11n-spreadsheet.js';
import { go, mount, press, raw } from './object-helpers.js';

let el: Y11nSpreadsheet;
beforeEach(async () => {
  document.body.innerHTML = '';
  el = await mount({ '0:0': 'a', '2:1': 'b', '4:1': 'c' });
  el.addSheet('Two');
});

const focus = () => el.shadowRoot!.activeElement as HTMLElement | null;
const settle = async () => {
  for (let i = 0; i < 3; i++) await el.updateComplete;
};
async function edit(): Promise<void> {
  await go(el, 2, 1);
  el.focus();
  await press(el, 'F2');
  await settle();
  expect(focus()?.id).toBe('editor');
}
async function receive(op: (sheet: string) => Operation): Promise<void> {
  el.applyRemote({ id: 'ann:1', sequenced: true, source: 'user', applied: true, ops: [op(el.getSheetId('Sheet1'))] });
  await settle();
}

describe('a cell that is edited', () => {
  it.each(['row', 'col'] as const)('whose %s someone else deletes gives the focus to the cell in its place', async (axis) => {
    await edit();
    await receive((sheet) => ({ type: 'structure', sheet, axis, kind: 'delete', index: axis === 'row' ? 2 : 1, count: 1 }));
    expect([focus()?.getAttribute('role'), focus()?.dataset.key]).toEqual(['gridcell', '2:1']);
    expect(el.shadowRoot!.querySelector('[role="log"]')!.textContent).toContain('Edit of B3 cancelled');
    expect(raw(el, axis === 'row' ? '3:1' : '4:1')).toBe(axis === 'row' ? 'c' : '');
  });

  it('whose sheet someone else deletes gives it to the active cell of the sheet shown then', async () => {
    await edit();
    await receive((sheet) => ({ type: 'removeSheet', sheet }));
    expect([el.activeSheet, focus()?.getAttribute('role'), focus()?.dataset.key]).toEqual(['Two', 'gridcell', '0:0']);
  });

  it('keeps the focus in the editor when its row only moves', async () => {
    await edit();
    await receive((sheet) => ({ type: 'structure', sheet, axis: 'row', kind: 'delete', index: 0, count: 1 }));
    expect(focus()?.id).toBe('editor');
  });
});
