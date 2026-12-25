// @vitest-environment jsdom
/** Goal seek, data tables and scenarios in the grid: the API, the dialogs, what is said, undo, protection. */
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import type { LitElement } from 'lit';
import '../components/y11n-toolbar.js';
import type { Y11nToolbar } from '../components/y11n-toolbar.js';
import '../y11n-spreadsheet.js';
import type { Y11nSpreadsheet } from '../y11n-spreadsheet.js';
import type { BeforeScenarioChangeDetail, ObjectsChangeDetail } from '../types.js';
import { cellEl, go, mount, openDialog, press, range, raw, said, shown, status, thereAndBack } from './object-helpers.js';

/** B4 pays B1 back over B3 months at B2 a year. */
const LOAN = {
  '0:0': 'Loan',
  '0:1': '10000',
  '1:0': 'Rate',
  '1:1': { rawValue: '0.06', format: { numberFormat: { type: 'percent', decimals: 1 } } },
  '2:0': 'Months',
  '2:1': '12',
  '3:0': 'Total',
  '3:1': '=B1*(1+B2*B3/12)',
} as const;
/** The rate from 5% to 7% down, 12 and 24 months across; the formula in the corner */
const TABLE = {
  ...LOAN,
  '5:2': '=B4',
  '5:3': '12',
  '5:4': '24',
  '6:2': { rawValue: '0.05', format: { numberFormat: { type: 'percent', decimals: 0 } } },
  '7:2': { rawValue: '0.07', format: { numberFormat: { type: 'percent', decimals: 0 } } },
} as const;

let el: Y11nSpreadsheet;
beforeEach(() => {
  document.body.innerHTML = '';
  vi.spyOn(console, 'warn').mockImplementation(() => {});
});
afterEach(() => vi.restoreAllMocks());

let remote = 0;
/** Change cells from outside: nothing of it is in the undo history. */
function set(cells: Array<{ key: string; value: string }>): void {
  el.applyRemote({ id: `other:${++remote}`, sequenced: true, source: 'user', applied: true, ops: [{ type: 'setCells', sheet: el.getSheetId('Sheet1'), cells }] });
}
const inside = <T extends HTMLElement>(dialog: LitElement, selector: string) => dialog.shadowRoot!.querySelector(selector) as T;
const focused = (dialog: LitElement) => dialog.shadowRoot!.activeElement?.id;
const state = (dialog: LitElement) => inside(dialog, '.status[role="status"]').textContent!.trim();
const button = (dialog: LitElement, text: string) =>
  [...dialog.shadowRoot!.querySelectorAll('button')].find((b) => b.textContent!.trim() === text) as HTMLButtonElement;
const settle = async (dialog: LitElement) => {
  await el.updateComplete;
  await dialog.updateComplete;
};
async function fill(dialog: LitElement, id: string, text: string): Promise<void> {
  const input = inside<HTMLInputElement>(dialog, `#${id}`);
  input.value = text;
  input.dispatchEvent(new Event('input', { bubbles: true }));
  input.dispatchEvent(new Event('change', { bubbles: true }));
  await settle(dialog);
}
async function submit(dialog: LitElement): Promise<void> {
  inside<HTMLFormElement>(dialog, 'form').dispatchEvent(new Event('submit', { bubbles: true, cancelable: true }));
  await settle(dialog);
}
async function click(dialog: LitElement, text: string): Promise<void> {
  button(dialog, text).click();
  await settle(dialog);
}
/** Until the search is over */
async function searched(dialog: LitElement): Promise<void> {
  for (let i = 0; i < 200 && inside(dialog, '#goal-stop'); i++) await new Promise((r) => setTimeout(r, 5));
  await settle(dialog);
}

describe('the Data menu', () => {
  beforeEach(async () => {
    el = await mount(LOAN);
  });

  it('opens with Alt+Shift+D and starts what is chosen', async () => {
    expect(await press(el, 'D', { code: 'KeyD', altKey: true, shiftKey: true })).toBe(true);
    const menu = await openDialog(el, 'y11n-menu');
    expect([...menu.shadowRoot!.querySelectorAll('[role="menuitem"]')].map((i) => i.textContent!.trim())).toEqual(['Data validation…', 'Goal seek…', 'Data table…', 'Scenarios…']);
    menu.dispatchEvent(new CustomEvent('menu-select', { detail: { id: 'goal-seek' } }));
    expect(await openDialog(el, 'y11n-goal-seek-dialog')).toBeTruthy();
  });

  it('leaves Alt+Shift+D to a page that wants it', async () => {
    el.setAttribute('disabled-shortcuts', 'dataMenu');
    await el.updateComplete;
    expect(await press(el, 'D', { code: 'KeyD', altKey: true, shiftKey: true })).toBe(false);
    await el.updateComplete;
    expect(el.shadowRoot!.querySelector('y11n-menu')).toBeNull();
    const toolbar = document.createElement('y11n-toolbar') as Y11nToolbar;
    toolbar.items = 'whatIf';
    toolbar.target = el;
    document.body.append(toolbar);
    await toolbar.updateComplete;
    expect(toolbar.shadowRoot!.innerHTML).not.toContain('Alt+Shift+D');
  });

  it('can be opened as the part for the what-if analysis', async () => {
    expect(el.openDataMenu('whatIf')).toBe(true);
    const menu = await openDialog(el, 'y11n-menu');
    expect((menu as unknown as { label: string }).label).toBe('What-if analysis');
  });

  it('has a toolbar button for that part, which gets the focus back', async () => {
    const toolbar = document.createElement('y11n-toolbar') as Y11nToolbar;
    toolbar.items = 'whatIf';
    toolbar.target = el;
    document.body.appendChild(toolbar);
    await toolbar.updateComplete;
    const item = toolbar.shadowRoot!.querySelector('button')!;
    expect([item.getAttribute('aria-label'), item.getAttribute('aria-haspopup')]).toEqual(['What-if analysis', 'menu']);
    item.focus();
    item.click();
    const menu = await openDialog(el, 'y11n-menu');
    menu.dispatchEvent(new CustomEvent('menu-select', { detail: { id: 'scenarios' } }));
    const dialog = await openDialog(el, 'y11n-scenario-dialog');
    await click(dialog, 'Close');
    expect(document.activeElement).toBe(toolbar);
  });

  it('keeps what only looks at things available in a read-only grid', async () => {
    el.readOnly = true;
    el.openDataMenu();
    const menu = await openDialog(el, 'y11n-menu');
    expect([...menu.shadowRoot!.querySelectorAll('[aria-disabled="true"]')].map((i) => i.textContent!.trim())).toEqual(['Data validation…', 'Data table…']);
  });
});

describe('goalSeek()', () => {
  beforeEach(async () => {
    el = await mount(LOAN);
  });
  const total = { row: 3, col: 1 };
  const rate = { row: 1, col: 1 };

  it('finds a value and writes nothing', () => {
    const before = el.getWorkbook();
    const result = el.goalSeek({ cell: total, value: 11000, changing: rate });
    expect(result).toMatchObject({ found: true, value: 11000 });
    expect(result.x).toBeCloseTo(0.1, 9);
    expect(el.getWorkbook()).toEqual(before);
    expect(el.canUndo).toBe(false);
  });

  it('writes the solution as one undo step with apply, and nothing when there is none', async () => {
    const before = el.getWorkbook();
    el.goalSeek({ cell: total, value: 11000, changing: rate, apply: true });
    expect(shown(el, '3:1')).toBe('11000');
    await thereAndBack(el, before);
    el.undo();
    set([{ key: '5:0', value: '=ABS(B1)' }]);
    expect(el.goalSeek({ cell: { row: 5, col: 0 }, value: -5, changing: { row: 0, col: 1 }, apply: true }).found).toBe(false);
    expect(raw(el, '0:1')).toBe('10000');
  });

  it('works across sheets', () => {
    el.addSheet('Other', { activate: false });
    el.setSheetData('Other', new Map([['0:0', { rawValue: '=Sheet1!B4/2', displayValue: '', type: 'text' }]]));
    expect(el.goalSeek({ cell: { row: 0, col: 0, sheet: 'other' }, value: 5500, changing: rate }).x).toBeCloseTo(0.1, 9);
  });

  it('says what is wrong', () => {
    expect(() => el.goalSeek({ cell: rate, value: 1, changing: total })).toThrow('goalSeek: cell has no formula');
    expect(() => el.goalSeek({ cell: total, value: 1, changing: total })).toThrow('computed by a formula');
    expect(() => el.goalSeek({ cell: total, value: 1, changing: { row: 0, col: 0 } })).toThrow('does not hold a number');
    expect(() => el.goalSeek({ cell: total, value: NaN, changing: rate })).toThrow('must be a number');
    expect(() => el.goalSeek({ cell: { ...total, sheet: 'Nope' }, value: 1, changing: rate })).toThrow('no sheet "Nope"');
    expect(() => el.goalSeek({ cell: total, value: 1, changing: { row: 99, col: 0 } })).toThrow('outside the sheet');
  });
});

describe('the goal seek dialog', () => {
  let dialog: LitElement;
  const open = async () => {
    await go(el, 3, 1);
    expect(await el.openGoalSeek()).toBe(true);
    dialog = await openDialog(el, 'y11n-goal-seek-dialog');
  };
  const seek = async (value: string, changing: string) => {
    await fill(dialog, 'goal-value', value);
    await fill(dialog, 'goal-changing', changing);
    await submit(dialog);
    await searched(dialog);
  };
  beforeEach(async () => {
    el = await mount(LOAN);
    await open();
  });

  it('starts from the active cell, shows the result and keeps it as one undo step', async () => {
    const before = el.getWorkbook();
    expect(inside<HTMLInputElement>(dialog, '#goal-cell').value).toBe('B4');
    await seek('11000', 'B2');
    expect(state(dialog)).toBe('Found: B2 = 10.0% gives B4 = 11000');
    expect(el.getWorkbook()).toEqual(before);
    await click(dialog, 'Keep it');
    expect(el.shadowRoot!.querySelector('y11n-goal-seek-dialog')).toBeNull();
    expect(Number(raw(el, '1:1'))).toBeCloseTo(0.1, 9);
    expect(said(el)).toBe('B2 is now 10.0%');
    expect(el.getSelection().range).toEqual(range(1, 1, 1, 1));
    await thereAndBack(el, before);
  });

  it('forgets a result when something is typed', async () => {
    await seek('11000', 'B2');
    await fill(dialog, 'goal-value', '12000');
    expect(button(dialog, 'Keep it')).toBeUndefined();
    expect(state(dialog)).toBe('');
  });

  it('offers the closest when there is no solution, and nothing when the cell makes no difference', async () => {
    set([{ key: '3:1', value: '=B1*B1+1' }]);
    await seek('0', 'B1');
    expect(state(dialog)).toMatch(/^No solution found\. The closest is B1 = /);
    expect(button(dialog, 'Keep the closest')).toBeDefined();
    await seek('0', 'B3');
    expect(state(dialog)).toBe('No solution found: B4 is 100000001 whatever B3 is');
    expect(inside(dialog, '#goal-keep')).toBeNull();
    set([{ key: '3:1', value: '=B1/0' }]);
    await seek('0', 'B1');
    expect(state(dialog)).toBe('No solution found: B4 gives no number for any value of B1 that was tried');
  });

  it('says at the field what is wrong', async () => {
    const wrong = async (field: string, text: string) => {
      expect(focused(dialog)).toBe(field);
      expect(inside(dialog, `#${field}-error`).textContent).toContain(text);
      expect(inside(dialog, `#${field}`).getAttribute('aria-invalid')).toBe('true');
    };
    await seek('', 'B2');
    await wrong('goal-value', 'Type a number');
    await seek('5', 'B1:B2');
    await wrong('goal-changing', 'Type one cell');
    await seek('5', 'A1');
    await wrong('goal-changing', 'A1 does not hold a number');
    await seek('5', 'B4');
    await wrong('goal-changing', 'B4 is computed by a formula');
    el.addSheet('Other', { activate: false });
    await seek('5', 'Other!A1');
    await wrong('goal-changing', 'Other!A1 is on another sheet');
    await fill(dialog, 'goal-cell', 'B1');
    await seek('5', 'B2');
    await wrong('goal-cell', 'B1 has no formula');
  });

  it('can be stopped, with the focus back on Find, and drops the search when it closes', async () => {
    // A search that never gets anywhere by itself
    const now = vi.spyOn(Date, 'now');
    let time = 0;
    now.mockImplementation(() => (time += 100));
    await fill(dialog, 'goal-value', '11000');
    await fill(dialog, 'goal-changing', 'B2');
    await submit(dialog);
    const stop = inside<HTMLButtonElement>(dialog, '#goal-stop');
    expect(stop).not.toBeNull();
    expect(inside(dialog, 'progress')).not.toBeNull();
    expect(inside(dialog, '#goal-find').getAttribute('aria-disabled')).toBe('true');
    stop.focus();
    stop.click();
    await settle(dialog);
    expect(state(dialog)).toBe('Search stopped');
    expect(focused(dialog)).toBe('goal-find');
    await submit(dialog);
    await click(dialog, 'Close');
    await new Promise((r) => setTimeout(r, 20));
    expect(el.shadowRoot!.querySelector('y11n-goal-seek-dialog')).toBeNull();
    expect(raw(el, '1:1')).toBe('0.06');
  });

  it('stops when the workbook changes meanwhile', async () => {
    let time = 0;
    vi.spyOn(Date, 'now').mockImplementation(() => (time += 100));
    await fill(dialog, 'goal-value', '11000');
    await fill(dialog, 'goal-changing', 'B2');
    await submit(dialog);
    set([{ key: '0:1', value: '20000' }]);
    await searched(dialog);
    expect(state(dialog)).toContain('The workbook changed in the meantime');
  });

  it('searches in a read-only grid without offering to keep the result', async () => {
    el.readOnly = true;
    await seek('11000', 'B2');
    expect(state(dialog)).toContain('Found');
    expect(inside(dialog, '#goal-keep')).toBeNull();
    expect(dialog.shadowRoot!.textContent).toContain('This sheet is read-only');
  });

  it('keeps nothing in a locked cell and says so; an unlocked one of a protected sheet can be undone', async () => {
    el.setSheetProtection('Sheet1', {});
    await seek('11000', 'B2');
    await click(dialog, 'Keep it');
    expect(raw(el, '1:1')).toBe('0.06');
    expect(state(dialog)).toContain('B2 was not changed');
    el.setCellsUnlocked(range(1, 1, 1, 1), true);
    await seek('11000', 'B2');
    await click(dialog, 'Keep it');
    expect(Number(raw(el, '1:1'))).toBeCloseTo(0.1, 9);
    expect(el.undo()).toBe(true);
    expect(raw(el, '1:1')).toBe('0.06');
    expect(el.redo()).toBe(true);
  });

  it('reads and writes numbers as the reader does', async () => {
    el.locale = 'tr-TR';
    await settle(dialog);
    await fill(dialog, 'goal-value', '10.500,5');
    await fill(dialog, 'goal-changing', 'B1');
    await submit(dialog);
    await searched(dialog);
    expect(state(dialog)).toMatch(/^Bulundu: B1 = 9\d+,\d+ olunca B4 = 10500,5$/);
  });
});

describe('data tables', () => {
  beforeEach(async () => {
    el = await mount(TABLE);
  });
  const area = range(5, 2, 7, 4);

  it('are formulas, made by the API as one undo step', async () => {
    const before = el.getWorkbook();
    expect(el.insertDataTable(area, { row: { row: 2, col: 1 }, col: { row: 1, col: 1 } })).toEqual({ row: 6, col: 3 });
    expect(raw(el, '6:3')).toBe('=TABLE(B3,B2)');
    expect([shown(el, '6:3'), shown(el, '6:4'), shown(el, '7:3'), shown(el, '7:4')]).toEqual(['10500', '11000', '10700', '11400']);
    await thereAndBack(el, before);
    expect(() => el.insertDataTable(area, {})).toThrow('insertDataTable: no-input');
    expect(() => el.insertDataTable(range(5, 2, 99, 4), { row: { row: 2, col: 1 } })).toThrow('outside the sheet');
  });

  it('say which values a result is for, only what is new when moving, and when they are left', async () => {
    el.insertDataTable(area, { row: { row: 2, col: 1 }, col: { row: 1, col: 1 } });
    await go(el, 5, 3);
    await go(el, 6, 3);
    expect(status(el)).toBe('Data table, B3 = 12, B2 = 5%, D7: 10500');
    await go(el, 6, 4);
    expect(status(el)).toBe('B3 = 24, E7: 11000');
    await go(el, 7, 4);
    expect(status(el)).toBe('B2 = 7%, E8: 11400');
    await press(el, 'H', { code: 'KeyH', altKey: true, shiftKey: true });
    expect(said(el)).toBe('E8, B3 = 24, B2 = 7%: 11400');
    await go(el, 9, 4);
    expect(status(el)).toBe('Left data table, E10');
  });

  it('say which formula a result is of when there are several', async () => {
    set([
      { key: '5:3', value: '=B4' },
      { key: '5:4', value: '=B4-B1' },
    ]);
    el.insertDataTable(area, { col: { row: 1, col: 1 } });
    expect(raw(el, '6:3')).toBe('=TABLE(,B2)');
    await go(el, 7, 4);
    expect(status(el)).toBe('Data table, B2 = 7%, result of E6, E8: 700');
  });

  it('are made in a dialog that starts from the filled cells', async () => {
    await go(el, 6, 2);
    await el.openDataTableDialog();
    const dialog = await openDialog(el, 'y11n-data-table-dialog');
    expect(inside<HTMLInputElement>(dialog, '#data-table-range').value).toBe('C6:E8');
    await fill(dialog, 'data-table-row', 'B3');
    await fill(dialog, 'data-table-col', 'B2');
    await submit(dialog);
    expect(el.shadowRoot!.querySelector('y11n-data-table-dialog')).toBeNull();
    expect(raw(el, '6:3')).toBe('=TABLE(B3,B2)');
    expect(said(el)).toBe('Data table created, results in D7:E8');
    expect(el.getSelection().range).toEqual(range(6, 3, 7, 4));
  });

  it('are changed and removed from their menu', async () => {
    el.insertDataTable(area, { row: { row: 2, col: 1 }, col: { row: 1, col: 1 } });
    await go(el, 7, 4);
    await press(el, 'F10', { shiftKey: true });
    const menu = await openDialog(el, 'y11n-menu');
    menu.dispatchEvent(new CustomEvent('menu-select', { detail: { id: 'data-table-change' } }));
    const dialog = await openDialog(el, 'y11n-data-table-dialog');
    expect(['range', 'row', 'col'].map((f) => inside<HTMLInputElement>(dialog, `#data-table-${f}`).value)).toEqual(['C6:E8', 'B3', 'B2']);
    // The values across are still there: the table starts a column later
    await fill(dialog, 'data-table-range', 'C6:D8');
    await submit(dialog);
    expect(raw(el, '6:3')).toBe('=TABLE(B3,B2,,1)');
    expect(shown(el, '6:4')).toBe('');
    await go(el, 6, 3);
    await el.openDataTableDialog();
    await click(await openDialog(el, 'y11n-data-table-dialog'), 'Remove data table');
    expect(raw(el, '6:3')).toBe('');
    expect(said(el)).toBe('Data table removed');
  });

  it('explain what is wrong at the field to correct', async () => {
    await go(el, 6, 2);
    await el.openDataTableDialog();
    const dialog = await openDialog(el, 'y11n-data-table-dialog');
    const attempt = async (area: string, row: string, col: string): Promise<[string | undefined, string]> => {
      await fill(dialog, 'data-table-range', area);
      await fill(dialog, 'data-table-row', row);
      await fill(dialog, 'data-table-col', col);
      await submit(dialog);
      const field = focused(dialog);
      return [field, inside(dialog, `#${field}-error`)?.textContent ?? ''];
    };
    el.addSheet('Other', { activate: false });
    set([{ key: '7:4', value: 'x' }]);
    for (const [given, field, text] of [
      [['what', 'B3', ''], 'range', 'Type a range'],
      [['C6:C8', 'B3', ''], 'range', 'at least two rows and two columns'],
      [['C6:E8', '', ''], 'row', 'at least one of the two cells'],
      [['C6:E8', 'B3:B4', ''], 'row', 'Type one cell'],
      [['C6:E8', 'B3', 'Other!B2'], 'col', 'B2 is on another sheet'],
      [['C6:E8', 'B3', 'C7'], 'col', 'C7 is part of the data table'],
      [['G6:H8', 'B3', 'B2'], 'range', 'belongs in G6, which is empty'],
      [['G6:H8', '', 'B2'], 'range', 'above the results, in H6'],
      [['G6:H8', 'B3', ''], 'range', 'to the left of the results, in G7:G8'],
      [['C6:E8', 'B3', 'B2'], 'range', 'E8 is in the way of the results'],
      [['A1:C2', 'B3', 'A9'], 'row', 'There are no values for this cell in'],
    ] as const) {
      if (given[0] === 'A1:C2') set([{ key: '0:1', value: '' }]);
      const [at, message] = await attempt(...(given as unknown as [string, string, string]));
      expect(at, given.join(' ')).toBe(`data-table-${field}`);
      expect(message, given.join(' ')).toContain(text);
    }
    expect(raw(el, '6:3')).toBe('');
  });

  it('are not offered in a read-only grid', async () => {
    el.readOnly = true;
    await go(el, 6, 2);
    expect(await el.openDataTableDialog()).toBe(false);
  });
});

describe('scenarios', () => {
  const best = { name: 'Best', comment: 'If rates fall', cells: [{ cell: { row: 1, col: 1 }, value: '0.03' }, { cell: { row: 2, col: 1 }, value: '6' }] };
  beforeEach(async () => {
    el = await mount(LOAN);
  });

  it('are added, changed, shown and removed by the API, each one undo step', async () => {
    const before = el.getWorkbook();
    const events: ObjectsChangeDetail[] = [];
    el.addEventListener('scenario-change', (e) => events.push((e as CustomEvent<ObjectsChangeDetail>).detail));
    const id = el.addScenario(best);
    expect(el.getScenarios()).toEqual([{ id, ...best }]);
    expect(events).toEqual([{ list: 'scenarios', sheet: 'Sheet1', source: 'programmatic' }]);
    expect(el.updateScenario(id, { name: 'Better', comment: '' })).toBe(true);
    expect(el.getScenarios()[0]).toEqual({ id, name: 'Better', cells: best.cells });
    expect(el.showScenario(id)).toBe(true);
    expect([raw(el, '1:1'), raw(el, '2:1'), shown(el, '3:1')]).toEqual(['0.03', '6', '10150']);
    expect(el.removeScenario(id)).toBe(true);
    expect([el.updateScenario(id, {}), el.showScenario(id), el.removeScenario(id)]).toEqual([false, false, false]);
    await thereAndBack(el, before);
    expect(() => el.addScenario({ name: ' ', cells: best.cells })).toThrow('addScenario.name must not be blank');
    expect(() => el.addScenario({ ...best, cells: [] })).toThrow('must be a list of 1 to 32 cells');
  });

  it('are stored in the workbook and follow their cells', () => {
    el.addScenario(best);
    const copy = document.createElement('y11n-spreadsheet') as Y11nSpreadsheet;
    copy.loadWorkbook(JSON.parse(JSON.stringify(el.getWorkbook())));
    expect(copy.getScenarios()).toEqual(el.getScenarios());
    el.insertRows(0, 1);
    expect(el.getScenarios()[0].cells.map((c) => c.cell.row)).toEqual([2, 3]);
  });

  const open = async () => {
    expect(await el.openScenarioManager()).toBe(true);
    return openDialog(el, 'y11n-scenario-dialog');
  };

  it('are made in the dialog from the selection, with values as typed', async () => {
    const vetoed: BeforeScenarioChangeDetail[] = [];
    el.addEventListener('before-scenario-change', (e) => vetoed.push((e as CustomEvent<BeforeScenarioChangeDetail>).detail));
    el.defineName('rate', '=Sheet1!$B$2');
    await go(el, 1, 1, 2, 1);
    const dialog = await open();
    expect(dialog.shadowRoot!.textContent).toContain('This sheet has no scenarios yet');
    await click(dialog, 'Add…');
    expect(focused(dialog)).toBe('scenario-name');
    expect(inside<HTMLInputElement>(dialog, '#scenario-cells').value).toBe('B2:B3');
    expect([...dialog.shadowRoot!.querySelectorAll('.values label')].map((l) => l.textContent)).toEqual(['rate (B2)', 'B3']);
    expect(inside<HTMLInputElement>(dialog, '#scenario-value-B2').value).toBe('6.0%');
    await submit(dialog);
    expect(focused(dialog)).toBe('scenario-name');
    await fill(dialog, 'scenario-name', 'Worst');
    await fill(dialog, 'scenario-value-B2', '9%');
    await submit(dialog);
    expect(state(dialog)).toBe('Scenario Worst added');
    expect(focused(dialog)).toBe('scenario-add');
    expect(el.getScenarios()).toMatchObject([{ name: 'Worst', cells: [{ value: '0.09' }, { value: '12' }] }]);
    expect(inside(dialog, '#scenario-detail').textContent).toContain('Sets rate = 9.0%, B3 = 12');
    expect(vetoed).toEqual([{ action: 'create', sheet: 'Sheet1', id: undefined, name: 'Worst' }]);
  });

  it('are shown as one undoable edit, edited and deleted in the dialog', async () => {
    el.addScenario(best);
    el.addScenario({ ...best, name: 'Alone', comment: undefined });
    const dialog = await open();
    expect(focused(dialog)).toBe('scenario-list');
    expect([...dialog.shadowRoot!.querySelectorAll('option')].map((o) => o.textContent)).toEqual(['Alone', 'Best']);
    const list = inside<HTMLSelectElement>(dialog, '#scenario-list');
    list.value = [...list.options].find((o) => o.textContent === 'Best')!.value;
    list.dispatchEvent(new Event('change'));
    await settle(dialog);
    await click(dialog, 'Show');
    expect(state(dialog)).toBe('Scenario Best shown, 2 cells changed');
    expect(shown(el, '3:1')).toBe('10150');
    await click(dialog, 'Show');
    expect(state(dialog)).toBe('The cells have the values of Best already');

    await click(dialog, 'Edit…');
    expect(inside(dialog, 'h2').textContent).toBe('Edit scenario: Best');
    await fill(dialog, 'scenario-name', 'alone');
    await submit(dialog);
    expect(inside(dialog, '#scenario-name-error').textContent).toBe('This sheet already has a scenario named alone');
    await fill(dialog, 'scenario-name', 'Good');
    await fill(dialog, 'scenario-cells', 'B2, nonsense!');
    expect(inside(dialog, '#scenario-cells-error').textContent).toContain('Type cells of this sheet');
    await fill(dialog, 'scenario-cells', 'B2; B1');
    expect(inside<HTMLInputElement>(dialog, '#scenario-value-B2').value).toBe('3.0%');
    await submit(dialog);
    expect(focused(dialog)).toBe('scenario-edit');
    expect(el.getScenarios().find((s) => s.name === 'Good')!.cells).toEqual([
      { cell: { row: 1, col: 1 }, value: '0.03' },
      { cell: { row: 0, col: 1 }, value: '10000' },
    ]);

    await click(dialog, 'Delete');
    expect(state(dialog)).toBe('Scenario Good deleted');
    expect(inside(dialog, '#scenario-list')).not.toBeNull();
    button(dialog, 'Delete').focus();
    await click(dialog, 'Delete');
    expect(focused(dialog)).toBe('scenario-add');
    expect(el.getScenarios()).toEqual([]);
    el.undo();
    expect(said(el) || (await el.updateComplete, said(el))).toContain('scenario Alone');
  });

  it('goes back to the list with Escape, and out of it with another', async () => {
    const dialog = await open();
    await click(dialog, 'Add…');
    const escape = () => inside(dialog, '.dialog').dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true, cancelable: true }));
    escape();
    await settle(dialog);
    expect(focused(dialog)).toBe('scenario-add');
    escape();
    await el.updateComplete;
    expect(el.shadowRoot!.querySelector('y11n-scenario-dialog')).toBeNull();
  });

  it('are compared on a new sheet, as values with the formats of their cells', async () => {
    el.addScenario(best);
    el.addScenario({ name: '2025', cells: [{ cell: { row: 1, col: 1 }, value: '0.12' }] });
    await go(el, 3, 1);
    const dialog = await open();
    await click(dialog, 'Summary…');
    expect(inside<HTMLInputElement>(dialog, '#scenario-results').value).toBe('B4');
    await fill(dialog, 'scenario-results', 'A1:C20');
    await submit(dialog);
    expect(inside(dialog, '#scenario-results-error').textContent).toContain('at most 32 result cells');
    await fill(dialog, 'scenario-results', 'B4');
    await submit(dialog);
    await el.updateComplete;
    expect(el.activeSheet).toBe('Scenario summary');
    const text = [0, 1, 2, 3, 4, 5, 6, 7].map((row) => [0, 1, 2, 3].map((col) => shown(el, `${row}:${col}`)));
    expect(text[1]).toEqual(['', 'Current values', '2025', 'Best']);
    const [other, byName] = [2, 3];
    expect(text[0][0]).toBe('Scenario summary');
    expect([text[4][0], text[4][1], text[4][byName], text[4][other]]).toEqual(['B2', '6.0%', '3.0%', '12.0%']);
    expect([text[7][0], text[7][1], text[7][byName], text[7][other]]).toEqual(['B4', '10600', '10150', '11200']);
    expect(said(el)).toBe('Summary of 2 scenarios on the sheet Scenario summary');
    // Its name is text, not a number
    expect(el.getData().get(`1:${other}`)!.type).toBe('text');
    expect(raw(el, '7:1')).toBe('10600');
  });

  it('can be shown on a protected sheet where the cells are unlocked, not changed', async () => {
    el.addScenario(best);
    el.setSheetProtection('Sheet1', {});
    const dialog = await open();
    expect(['Edit…', 'Delete', 'Add…'].map((b) => button(dialog, b).disabled)).toEqual([true, true, true]);
    await click(dialog, 'Show');
    expect(state(dialog)).toContain('Scenario Best was not shown');
    expect(raw(el, '1:1')).toBe('0.06');
    el.setCellsUnlocked(range(1, 1, 2, 1), true);
    await click(dialog, 'Show');
    expect(raw(el, '1:1')).toBe('0.03');
    expect(el.undo()).toBe(true);
    expect(raw(el, '1:1')).toBe('0.06');
  });

  it('can be vetoed by the host', async () => {
    el.addScenario(best);
    el.addEventListener('before-scenario-change', (e) => e.preventDefault());
    const dialog = await open();
    await click(dialog, 'Delete');
    expect(el.getScenarios()).toHaveLength(1);
    expect(state(dialog)).toBe('Nothing was changed');
  });
});

it('returns the focus to the cell the dialogs were opened from', async () => {
  el = await mount(LOAN);
  await go(el, 3, 1);
  cellEl(el, '3:1').focus();
  for (const [open, tag] of [
    [() => el.openGoalSeek(), 'y11n-goal-seek-dialog'],
    [() => el.openDataTableDialog(), 'y11n-data-table-dialog'],
    [() => el.openScenarioManager(), 'y11n-scenario-dialog'],
  ] as const) {
    await open();
    const dialog = await openDialog(el, tag);
    expect(el.shadowRoot!.activeElement).toBe(dialog);
    inside(dialog, '.dialog').dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true, cancelable: true }));
    await el.updateComplete;
    await new Promise((r) => setTimeout(r));
    expect(el.shadowRoot!.activeElement).toBe(cellEl(el, '3:1'));
  }
});
