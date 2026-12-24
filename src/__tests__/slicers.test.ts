// @vitest-environment jsdom
/** Slicers in the grid: what they filter, on this sheet and another, the keyboard, what is said, undo, protection and the dialog. */
import { afterEach, describe, expect, it, vi } from 'vitest';
import type { Y11nSlicer } from '../components/y11n-slicer.js';
import type { Y11nSlicerDialog } from '../components/y11n-slicer-dialog.js';
import type { AddSlicerOptions, FilterChangeDetail } from '../types.js';
import type { Y11nSpreadsheet } from '../y11n-spreadsheet.js';
import { go, mount, openDialog, press, range, raw, said, shown, status, thereAndBack, type } from './object-helpers.js';

const SALES = {
  '0:0': 'Region', '0:1': 'Kind', '0:2': 'Sold',
  '1:0': 'North', '1:1': 'Pen', '1:2': '10',
  '2:0': 'South', '2:1': 'Ink', '2:2': '20',
  '3:0': 'North', '3:1': 'Ink', '3:2': '9',
  '4:0': 'East', '4:1': 'Pen', '4:2': '20',
  '5:1': 'Pad', '5:2': '1',
  '7:2': '=SUBTOTAL(109,Sales[Sold])',
};

const wait = (ms = 0) => new Promise((r) => setTimeout(r, ms));
const hidden = (el: Y11nSpreadsheet) => Array.from({ length: el.rows }, (_, row) => row).filter((row) => el.isRowHidden(row));

async function withTable(cells: Record<string, string> = {}): Promise<Y11nSpreadsheet> {
  const el = await mount({ ...SALES, ...cells });
  el.addTable(range(0, 0, 5, 2), { name: 'Sales' });
  return el;
}

async function slicerEl(el: Y11nSpreadsheet, id: string): Promise<Y11nSlicer> {
  const find = () => el.shadowRoot!.querySelector<Y11nSlicer>(`[data-slicer="${id}"] y11n-slicer`);
  for (let i = 0; i < 100 && !find(); i++) await wait(10);
  await el.updateComplete;
  await find()!.updateComplete;
  return find()!;
}

async function withSlicer(options: Partial<AddSlicerOptions> = {}): Promise<{ el: Y11nSpreadsheet; id: string; slicer: Y11nSlicer }> {
  const el = await withTable();
  const id = el.addSlicer({ table: 'Sales', field: 'Region', cell: { row: 0, col: 5 }, ...options });
  await el.updateComplete;
  return { el, id, slicer: await slicerEl(el, id) };
}

const options = (slicer: Y11nSlicer) => [...slicer.shadowRoot!.querySelectorAll<HTMLElement>('[role="option"]')];
const texts = (slicer: Y11nSlicer) => options(slicer).map((o) => o.querySelector('.text')!.textContent + (o.querySelector('.none') ? ' -' : '') + (o.getAttribute('aria-selected') === 'true' ? ' *' : ''));
const button = (slicer: Y11nSlicer, action: string) => slicer.shadowRoot!.querySelector<HTMLElement>(`[data-action="${action}"]`)!;
const focused = (slicer: Y11nSlicer) => slicer.shadowRoot!.activeElement as HTMLElement | null;

async function focusOn(el: Y11nSpreadsheet, id: string): Promise<Y11nSlicer> {
  expect(el.focusSlicer(id)).toBe(true);
  const slicer = await slicerEl(el, id);
  for (let i = 0; i < 100 && !focused(slicer); i++) await wait(5);
  await el.updateComplete;
  return slicer;
}

async function key(el: Y11nSpreadsheet, slicer: Y11nSlicer, name: string, init: KeyboardEventInit = {}): Promise<void> {
  focused(slicer)!.dispatchEvent(new KeyboardEvent('keydown', { key: name, bubbles: true, composed: true, cancelable: true, ...init }));
  for (let i = 0; i < 3; i++) {
    await el.updateComplete;
    await slicer.updateComplete;
  }
}

afterEach(() => {
  document.body.innerHTML = '';
});

describe('a slicer of a table', () => {
  it('is stored with its defaults, changed and removed, and undone', async () => {
    const el = await withTable();
    const before = el.getWorkbook();
    const id = el.addSlicer({ table: 'sales', field: 'region' });
    const [{ id: table }] = el.getTables();
    expect(el.getSlicers()).toEqual([{ id, source: { table }, field: '=Sales[Region]', anchor: { row: 0, col: 4, dx: 0, dy: 0, width: 192, height: 240 }, columns: 1, sort: 'ascending' }]);
    expect(el.updateSlicer(id, { title: 'Where', columns: 2, cell: { row: 8, col: 0 }, sort: 'descending' })).toBe(true);
    expect(el.getSlicers()[0]).toMatchObject({ title: 'Where', columns: 2, sort: 'descending', anchor: { row: 8, col: 0 } });
    el.updateSlicer(id, { title: undefined });
    expect(el.getSlicers()[0]).not.toHaveProperty('title');
    expect(el.updateSlicer('nope', {})).toBe(false);
    expect(el.removeSlicer(id)).toBe(true);
    expect(el.removeSlicer(id)).toBe(false);
    for (let i = 0; i < 4; i++) el.undo();
    expect(el.getWorkbook()).toEqual(before);
  });

  it('says what is wrong with what it is given', async () => {
    const el = await withTable();
    expect(() => el.addSlicer({ table: 'Nope', field: 'Region' })).toThrow(/no table "Nope"/);
    expect(() => el.addSlicer({ table: 'Sales', field: 'Nope' })).toThrow(/no column "Nope"/);
    expect(() => el.addSlicer({ table: 'Sales', field: 'Region', columns: 0 })).toThrow(RangeError);
    expect(() => el.addSlicer({ field: 'Region' })).toThrow(RangeError);
    expect(el.getSlicers()).toEqual([]);
  });

  it('shows its values, filters by them, and follows the filter of the table', async () => {
    const { el, id, slicer } = await withSlicer();
    const fired: FilterChangeDetail[] = [];
    el.addEventListener('filter-change', (e) => fired.push((e as CustomEvent<FilterChangeDetail>).detail));
    expect(texts(slicer)).toEqual(['East *', 'North *', 'South *', '(Blanks) *']);
    options(slicer)[1].click();
    await el.updateComplete;
    await slicer.updateComplete;
    expect(hidden(el)).toEqual([2, 4, 5]);
    expect(shown(el, '7:2')).toBe('19');
    expect(texts(slicer)).toEqual(['East', 'North *', 'South', '(Blanks)']);
    expect(fired).toHaveLength(1);
    expect(fired[0]).toMatchObject({ source: 'user', columns: [{ col: 0, values: ['North'] }] });
    expect(fired[0]).not.toHaveProperty('sheet');
    // Ctrl+click adds
    options(slicer)[3].dispatchEvent(new MouseEvent('click', { bubbles: true, ctrlKey: true }));
    expect(el.getSlicerSelection(id)).toEqual(['North', '']);

    // The table's own filter is the same one
    el.setColumnFilter(0, ['South'], { table: 'Sales' });
    await el.updateComplete;
    await slicer.updateComplete;
    expect(texts(slicer)).toEqual(['East', 'North', 'South *', '(Blanks)']);
    el.removeFilter({ table: 'Sales' });
    expect(el.getSlicerSelection(id)).toBeNull();
    // Not everything the filter needs is stored with the slicer
    expect(el.setSlicerSelection(id, ['east', 'North'])).toBe(true);
    expect(hidden(el)).toEqual([2, 5]);
    expect(el.setSlicerSelection(id, ['North', 'East'])).toBe(false);
    expect(() => el.setSlicerSelection(id, ['West'])).toThrow(/none of the values/);
    expect(el.setSlicerSelection(id, null)).toBe(true);
    expect(hidden(el)).toEqual([]);
  });

  it('sorts numbers as numbers, and puts what another slicer leaves no rows with last', async () => {
    const { el, slicer } = await withSlicer({ field: 'Sold' });
    const kind = await slicerEl(el, el.addSlicer({ table: 'Sales', field: 'Kind', cell: { row: 0, col: 6 } }));
    expect(texts(slicer)).toEqual(['1 *', '9 *', '10 *', '20 *']);
    options(kind)[0].click();
    await el.updateComplete;
    await slicer.updateComplete;
    expect(texts(slicer)).toEqual(['9 *', '20 *', '1 - *', '10 - *']);
    // Its own choice takes no value away
    await kind.updateComplete;
    expect(texts(kind)).toEqual(['Ink *', 'Pad', 'Pen']);
  });

  it('keeps showing a value that is chosen though no cell has it any longer', async () => {
    const { el, id, slicer } = await withSlicer();
    el.setSlicerSelection(id, ['South']);
    await type(el, 2, 0, 'West');
    await el.updateComplete;
    await slicer.updateComplete;
    expect(texts(slicer)).toEqual(['East', 'North', 'West', '(Blanks)', 'South - *']);
  });

  it('goes with its column, and says so when that or the table is gone', async () => {
    const { el, id, slicer } = await withSlicer();
    const problem = async () => {
      await el.updateComplete;
      await slicer.updateComplete;
      return slicer.shadowRoot!.querySelector('.problem')?.textContent ?? null;
    };
    el.updateTable(el.getTables()[0].id, { name: 'Orders' });
    el.insertColumns(0, 1);
    expect(el.getSlicers()[0].field).toBe('=Orders[Region]');
    expect(await problem()).toBeNull();
    el.deleteColumns(1, 1);
    expect(await problem()).toBe('The column Region of Orders was deleted');
    el.undo();
    expect(await problem()).toBeNull();
    el.removeTable(el.getTables()[0].id);
    expect(await problem()).toBe('Orders was deleted');
    expect(el.setSlicerSelection(id, null)).toBe(false);
    el.undo();
    expect(await problem()).toBeNull();
    expect(texts(slicer)).toHaveLength(4);
  });
});

describe('the keyboard and what is said', () => {
  it('goes to a slicer with Alt+Shift+J, chooses, and says the result once', async () => {
    const { el, slicer } = await withSlicer();
    await go(el, 9, 0);
    expect(await press(el, 'J', { code: 'KeyJ', altKey: true, shiftKey: true })).toBe(true);
    for (let i = 0; i < 100 && !focused(slicer); i++) await wait(5);
    expect(focused(slicer)!.getAttribute('role')).toBe('option');
    await key(el, slicer, 'ArrowDown');
    await key(el, slicer, ' ');
    await key(el, slicer, 'ArrowDown');
    const behind = status(el);
    await key(el, slicer, ' ', { ctrlKey: true });
    expect(hidden(el)).toEqual([4, 5]);
    await wait(600);
    await el.updateComplete;
    expect(said(el)).toBe('Region: 2 of 4 selected, 3 rows shown');
    // Only that: the active cell, which the focus is not on, isn't read
    expect(status(el)).toBe(behind);
    // The focus and the active cell stay where they are, undo too
    expect(focused(slicer)!.querySelector('.text')!.textContent).toBe('South');
    await key(el, slicer, 'z', { ctrlKey: true });
    expect(hidden(el)).toEqual([2, 4, 5]);
    expect(focused(slicer)).not.toBeNull();
    await key(el, slicer, 'a', { ctrlKey: true });
    await wait(600);
    await el.updateComplete;
    expect(said(el)).toBe('Region: all selected, 5 rows shown');
    await key(el, slicer, 'Escape');
    expect(el.shadowRoot!.activeElement?.getAttribute('data-key')).toBe('9:0');
  });

  it('says that a choice was undone, with what is selected then', async () => {
    const { el, id } = await withSlicer();
    const slicer = await focusOn(el, id);
    await key(el, slicer, ' ');
    await key(el, slicer, 'z', { ctrlKey: true });
    await vi.waitFor(() => expect(said(el)).toBe('Undone: filter on Sheet1. Region: all selected, 5 rows shown'));
    await key(el, slicer, 'y', { ctrlKey: true });
    await vi.waitFor(() => expect(said(el)).toBe('Redone: filter on Sheet1. Region: 1 of 4 selected, 1 row shown'));
    // From the cells too
    await key(el, slicer, 'Escape');
    await press(el, 'z', { ctrlKey: true });
    expect(said(el)).toBe('Undone: filter on Sheet1');
  });

  it('adds and takes out with plain keys while "Several" is on', async () => {
    const { el, id, slicer } = await withSlicer();
    button(slicer, 'several').click();
    await el.updateComplete;
    await slicer.updateComplete;
    expect(button(slicer, 'several').getAttribute('aria-pressed')).toBe('true');
    options(slicer)[0].click();
    expect(el.getSlicerSelection(id)).toEqual(['North', 'South', '']);
    await el.updateComplete;
    await slicer.updateComplete;
    button(slicer, 'all').click();
    expect(el.getSlicerSelection(id)).toBeNull();
  });

  it('is moved and sized with the arrows, and removed', async () => {
    const { el, id } = await withSlicer();
    const slicer = await focusOn(el, id);
    button(slicer, 'move').click();
    await wait(20);
    const mode = () => el.shadowRoot!.querySelector<HTMLElement>('.ls-float-mode')!;
    expect(mode().getAttribute('aria-label')).toContain('Moving Region');
    for (const name of ['ArrowDown', 'Enter']) {
      mode().dispatchEvent(new KeyboardEvent('keydown', { key: name, bubbles: true, composed: true, cancelable: true }));
      await el.updateComplete;
    }
    expect(el.getSlicers()[0].anchor.row).toBe(1);
    const asked = vi.fn((e: Event) => e.preventDefault());
    el.addEventListener('before-slicer-change', asked, { once: true });
    button(slicer, 'delete').click();
    expect(el.getSlicers()).toHaveLength(1);
    expect((asked.mock.calls[0][0] as CustomEvent).detail).toEqual({ action: 'remove', sheet: 'Sheet1', id });
    button(slicer, 'delete').click();
    await el.updateComplete;
    expect(el.getSlicers()).toEqual([]);
    expect(said(el)).toBe('Slicer Region removed');
    el.undo();
    expect(el.getSlicers()).toHaveLength(1);
  });

  it('is told of when its sheet is shown and with a cell under it', async () => {
    const { el } = await withSlicer();
    el.addSheet('Two');
    el.activateSheet('Two');
    await el.updateComplete;
    await press(el, 'PageUp', { ctrlKey: true });
    expect(said(el) + status(el)).toContain('1 slicer on this sheet');
    await go(el, 0, 5);
    expect(status(el)).toContain('behind the slicer Region');
  });
});

describe('a slicer on another sheet than its table', () => {
  async function dashboard(): Promise<{ el: Y11nSpreadsheet; id: string; slicer: Y11nSlicer }> {
    const el = await withTable();
    el.addSheet('Board');
    el.activateSheet('Board');
    await el.updateComplete;
    await type(el, 0, 0, '=SUBTOTAL(109,Sales[Sold])');
    const id = el.addSlicer({ table: 'Sales', field: 'Region', cell: { row: 1, col: 1 } });
    await el.updateComplete;
    return { el, id, slicer: await slicerEl(el, id) };
  }

  it('filters it there, and undo stays here', async () => {
    const { el, id, slicer } = await dashboard();
    const fired: FilterChangeDetail[] = [];
    el.addEventListener('filter-change', (e) => fired.push((e as CustomEvent<FilterChangeDetail>).detail));
    expect(shown(el, '0:0')).toBe('60');
    options(slicer)[1].click();
    await el.updateComplete;
    await slicer.updateComplete;
    expect(texts(slicer)).toEqual(['East', 'North *', 'South', '(Blanks)']);
    expect(shown(el, '0:0')).toBe('19');
    expect(fired).toMatchObject([{ sheet: 'Sheet1', hiddenRows: [2, 4, 5] }]);
    expect(hidden(el)).toEqual([]);

    await go(el, 0, 0);
    expect(el.undo()).toBe(true);
    await el.updateComplete;
    expect(el.activeSheet).toBe('Board');
    expect(shown(el, '0:0')).toBe('60');
    expect(said(el) + status(el)).toContain('filter on Sheet1');
    expect(el.redo()).toBe(true);
    expect(el.activeSheet).toBe('Board');
    expect(el.getSlicerSelection(id)).toEqual(['North']);
    el.activateSheet('Sheet1');
    await el.updateComplete;
    expect(hidden(el)).toEqual([2, 4, 5]);
    expect(el.getFilters()).toMatchObject([{ columns: [{ col: 0, values: ['North'] }] }]);
  });

  it('is undone where the rows went when a co-editor inserted some, and without the sheet it was on', async () => {
    const { el, id } = await dashboard();
    el.setSlicerSelection(id, ['South']);
    const sheet = el.getSheetId('Sheet1');
    el.applyRemote({ id: 'other:1', source: 'user', sequenced: true, applied: false, ops: [{ type: 'structure', sheet, axis: 'row', kind: 'insert', index: 0, count: 2 }] });
    el.setSlicerSelection(id, ['North']);
    el.undo();
    expect(el.activeSheet).toBe('Board');
    expect(el.getSlicerSelection(id)).toEqual(['South']);
    el.redo();
    el.removeSheet('Board');
    el.addSheet('Three');
    el.activateSheet('Three');
    el.undo();
    expect(el.activeSheet).toBe('Sheet1');
    expect(hidden(el)).toEqual([3, 5, 6, 7]);
  });

  it('can’t where filtering is protected', async () => {
    const { el, id, slicer } = await dashboard();
    el.setSheetProtection('Sheet1', { allowFilter: false });
    await el.updateComplete;
    await slicer.updateComplete;
    expect(slicer.shadowRoot!.querySelector('[role="listbox"]')!.getAttribute('aria-disabled')).toBe('true');
    options(slicer)[1].click();
    await el.updateComplete;
    expect(el.getSlicerSelection(id)).toBeNull();
    expect(said(el) + status(el)).toMatch(/protected/);
    expect(el.setSlicerSelection(id, ['North'])).toBe(true);
  });
});

describe('a slicer of a pivot table', () => {
  async function withPivot(source = 'Sales'): Promise<{ el: Y11nSpreadsheet; id: string; slicer: Y11nSlicer }> {
    const el = source === 'Sales' ? await withTable() : await mount(SALES);
    el.insertPivotTable({ source, rows: [{ field: 'Region' }], values: [{ field: 'Sold', summary: 'sum' }] }, { sheet: 'Sheet1', cell: { row: 10, col: 0 }, name: 'Totals' });
    const id = el.addSlicer({ pivot: 'Totals', field: 'Kind', cell: { row: 0, col: 5 } });
    await el.updateComplete;
    return { el, id, slicer: await slicerEl(el, id) };
  }

  it('changes the filters in its formula, for everyone', async () => {
    const { el, id, slicer } = await withPivot();
    const before = el.getWorkbook();
    const events: string[] = [];
    for (const type of ['before-pivot-change', 'pivot-change', 'operation']) el.addEventListener(type, () => events.push(type));
    expect(texts(slicer)).toEqual(['Ink *', 'Pad *', 'Pen *']);
    options(slicer)[2].click();
    await el.updateComplete;
    await slicer.updateComplete;
    expect(el.getPivotTable({ row: 10, col: 0 })!.model!.filters).toEqual([{ field: 'Kind', items: ['Pen'] }]);
    expect(texts(slicer)).toEqual(['Ink', 'Pad', 'Pen *']);
    expect(events).toContain('before-pivot-change');
    expect(events).toContain('operation');
    // All but one is stored as that one left out
    options(slicer)[0].dispatchEvent(new MouseEvent('click', { bubbles: true, ctrlKey: true }));
    expect(el.getPivotTable({ row: 10, col: 0 })!.model!.filters).toEqual([{ field: 'Kind', items: ['Pad'], exclude: true }]);
    expect(el.getSlicerSelection(id)).toEqual(['Ink', 'Pen']);
    el.setSlicerSelection(id, null);
    expect(el.getPivotTable({ row: 10, col: 0 })!.model!.filters ?? []).toEqual([]);
    for (let i = 0; i < 3; i++) el.undo();
    expect(el.getWorkbook()).toEqual(before);
  });

  it('knows a column of a plain range by its header cell, and shows what other filters leave', async () => {
    const { el, id, slicer } = await withPivot('Sheet1!A1:C6');
    const field = () => el.getSlicers().find((s) => s.id === id)!.field;
    expect(field()).toMatch(/\$B\$1$/);
    const region = await slicerEl(el, el.addSlicer({ pivot: 'Totals', field: 'Region', cell: { row: 0, col: 6 } }));
    expect(texts(region)).toEqual(['East *', 'North *', 'South *', '(Blanks) *']);
    options(region)[2].click();
    await el.updateComplete;
    await slicer.updateComplete;
    expect(texts(slicer)).toEqual(['Ink *', 'Pad - *', 'Pen - *']);
    el.insertRows(0, 1);
    expect(field()).toMatch(/\$B\$2$/);
    await el.updateComplete;
    await slicer.updateComplete;
    expect(slicer.shadowRoot!.querySelector('.problem')).toBeNull();
  });

  it('can’t change it on a read-only grid, where a table can be filtered', async () => {
    const { el, id, slicer } = await withPivot();
    const table = await slicerEl(el, el.addSlicer({ table: 'Sales', field: 'Region', cell: { row: 0, col: 6 } }));
    el.readOnly = true;
    await el.updateComplete;
    await slicer.updateComplete;
    options(slicer)[0].click();
    expect(el.getSlicerSelection(id)).toBeNull();
    options(table)[1].click();
    expect(hidden(el)).toEqual([2, 4, 5]);
    await table.updateComplete;
    expect(button(table, 'delete')).toBeNull();
  });

  it('explains a formula written by hand, and a pivot table that is gone', async () => {
    const { el, slicer } = await withPivot();
    const formula = raw(el, '10:0');
    await type(el, 10, 0, `${formula.replace(/^=/, '=TAKE(')},2)`);
    await el.updateComplete;
    await slicer.updateComplete;
    expect(slicer.shadowRoot!.querySelector('.problem')?.textContent).toMatch(/written by hand|deleted/);
  });
});

describe('the dialog', () => {
  it('inserts a slicer for each column checked, beside each other, as one step', async () => {
    const el = await withTable();
    const before = el.getWorkbook();
    await go(el, 1, 1);
    expect(await el.openSlicerDialog()).toBe(true);
    const dialog = await openDialog<Y11nSlicerDialog>(el, 'y11n-slicer-dialog');
    const root = dialog.shadowRoot!;
    expect([...root.querySelectorAll('fieldset label')].map((l) => l.textContent!.trim())).toEqual(['Region', 'Kind', 'Sold']);
    root.querySelector<HTMLElement>('#slicer-save')!.click();
    await el.updateComplete;
    await dialog.updateComplete;
    expect(root.textContent).toContain('Choose at least one column');
    for (const i of [0, 1]) root.querySelector<HTMLElement>(`#slicer-field-${i}`)!.click();
    root.querySelector<HTMLElement>('#slicer-save')!.click();
    await el.updateComplete;
    expect(el.shadowRoot!.querySelector('y11n-slicer-dialog')).toBeNull();
    const [a, b] = [...el.getSlicers()].sort((x, y) => x.field.localeCompare(y.field));
    expect([a.field, b.field]).toEqual(['=Sales[Kind]', '=Sales[Region]']);
    expect(a.anchor).not.toEqual(b.anchor);
    el.undo();
    expect(el.getSlicers()).toEqual([]);
    el.redo();
    await thereAndBack(el, el.getWorkbook().sheets[0].tables ? expect.anything() : before);
  });

  it('changes the settings, and says which is wrong', async () => {
    const { el, id } = await withSlicer();
    expect(await el.openSlicerDialog(id)).toBe(true);
    const dialog = await openDialog<Y11nSlicerDialog>(el, 'y11n-slicer-dialog');
    const root = dialog.shadowRoot!;
    const set = (field: string, value: string) => {
      const input = root.querySelector<HTMLInputElement>(`#slicer-${field}`)!;
      input.value = value;
      for (const name of ['input', 'change']) input.dispatchEvent(new Event(name, { bubbles: true }));
    };
    set('columns', '0');
    root.querySelector<HTMLElement>('#slicer-save')!.click();
    await el.updateComplete;
    await dialog.updateComplete;
    expect(root.querySelector('#slicer-columns')!.getAttribute('aria-invalid')).toBe('true');
    set('columns', '3');
    set('title', 'Where');
    root.querySelector<HTMLElement>('#slicer-save')!.click();
    await el.updateComplete;
    expect(el.getSlicers()[0]).toMatchObject({ title: 'Where', columns: 3 });
    expect(said(el)).toBe('Slicer Where changed');
  });

  it('has nothing to insert without a table, and none on a protected sheet', async () => {
    const el = await mount(SALES);
    expect(await el.openSlicerDialog()).toBe(false);
    await el.updateComplete;
    expect(said(el)).toContain('no table or pivot table');
    el.addTable(range(0, 0, 5, 2), { name: 'Sales' });
    expect(el.isCommandAllowed('slicer')).toBe(true);
    el.setSheetProtection('Sheet1', {});
    expect(el.isCommandAllowed('slicer')).toBe(false);
    expect(await el.openSlicerDialog()).toBe(false);
  });
});
