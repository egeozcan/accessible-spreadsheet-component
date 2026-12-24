// @vitest-environment jsdom
/**
 * Rows and columns that move while a dialog, a card or a menu is open: what
 * it is open for, the cells typed in it and unsent comments go along with
 * their cells, and nothing is saved on others that took their place.
 */
import { afterEach, describe, expect, it, vi } from 'vitest';
import type { LitElement } from 'lit';
import type { Workbook } from '../../engine/workbook.js';
import type { CellCoord } from '../../types.js';
import type { Y11nSpreadsheet } from '../../y11n-spreadsheet.js';
import { type World, converged, world } from './harness.js';

// Several grids each: slow on a loaded machine, not wrong
vi.setConfig({ testTimeout: 30_000 });

const INITIAL: Workbook = {
  format: 'y11n-workbook',
  version: 1,
  sheets: [
    {
      id: 'm',
      name: 'Main',
      rows: 40,
      cols: 30,
      cells: Object.fromEntries(
        [
          ['Item', 'Qty', 'Price'],
          ['Pen', '30', '2'],
          ['Ink', '12', '5'],
          ['Cap', '7', '3'],
          ['Sum', '=SUM(B2:B4)'],
        ].flatMap((row, r) => row.map((rawValue, c) => [`${r}:${c}`, { rawValue }]))
      ),
    },
    { id: 'o', name: 'Other', rows: 10, cols: 5, cells: { '0:0': { rawValue: '=Main!B3' } } },
  ],
};

type Internals = {
  _selection: { moveTo(row: number, col: number, extend?: boolean): void };
  _modeAnnouncement: string;
  _remoteAnnouncement: string;
  _isEditing: boolean;
  _dialogs: { isOpen: boolean };
};
const inner = (g: Y11nSpreadsheet) => g as unknown as Internals;
const raw = (w: World, i: number, key: string, sheet = 'Main') => w.clients[i].grid.getSheetData(sheet).get(key)?.rawValue ?? '';
const said = (g: Y11nSpreadsheet) => inner(g)._modeAnnouncement;

async function select(g: Y11nSpreadsheet, r1: number, c1: number, r2 = r1, c2 = c1): Promise<void> {
  inner(g)._selection.moveTo(r1, c1);
  inner(g)._selection.moveTo(r2, c2, true);
  g.requestUpdate();
  await g.updateComplete;
}

const tick = () => new Promise((r) => setTimeout(r, 0));
type Dialog = LitElement & { shadowRoot: ShadowRoot };

async function opened(g: Y11nSpreadsheet, selector: string): Promise<Dialog> {
  for (let i = 0; i < 200; i++) {
    const el = g.shadowRoot!.querySelector<Dialog>(selector);
    if (el) {
      await el.updateComplete;
      await tick();
      return el;
    }
    await tick();
  }
  throw new Error(`${selector} did not open`);
}

const field = (d: Dialog, id: string) => d.shadowRoot.querySelector<HTMLInputElement>(`#${id}`)!;

async function type(d: Dialog, id: string, text: string): Promise<void> {
  const el = field(d, id);
  el.focus();
  el.value = text;
  el.dispatchEvent(new Event('input', { bubbles: true, composed: true }));
  el.dispatchEvent(new Event('change', { bubbles: true, composed: true }));
  await d.updateComplete;
}

async function click(d: Dialog, id: string): Promise<void> {
  field(d, id).click();
  await d.updateComplete;
}

async function submit(d: Dialog): Promise<void> {
  d.shadowRoot.querySelector('form')!.dispatchEvent(new Event('submit', { bubbles: true, cancelable: true }));
  await d.updateComplete;
}

async function pair(): Promise<{ w: World; a: Y11nSpreadsheet; b: Y11nSpreadsheet }> {
  const w = await world(INITIAL, ['Ana', 'Bo']);
  const [a, b] = w.clients.map((c) => c.grid);
  // Two people have two pages: Bo's grid doesn't take the focus of Ana's when nothing has it
  Object.assign(b, { _focusActiveCell: () => {} });
  return { w, a, b };
}

/** Bo inserts a row above row 1, and Ana has it. */
async function rowAbove(w: World): Promise<void> {
  w.clients[1].grid.insertRows(0);
  await w.settle();
  await w.clients[0].grid.updateComplete;
}

async function finish(w: World): Promise<void> {
  await w.settle();
  converged(w, INITIAL);
}

afterEach(() => {
  document.body.innerHTML = '';
});

describe('an unsent comment', () => {
  const comments = (g: Y11nSpreadsheet) => g.getComments().map(({ cell, text }) => [cell, text]);

  it('stays in its card and is sent for its cell when rows are inserted above', async () => {
    const { w, a } = await pair();
    await select(a, 2, 0);
    void a.openComments();
    const card = await opened(a, 'y11n-comment-card');
    await type(card, 'comment-text', 'Which one?');
    await rowAbove(w);
    expect(field(card, 'comment-text').value).toBe('Which one?');
    await click(card, 'comment-send');
    await finish(w);
    expect(comments(w.clients[1].grid)).toEqual([[{ row: 3, col: 0 }, 'Which one?']]);
  });

  it('is there again when the card of its cell is opened after rows were inserted or sorted', async () => {
    const { w, a, b } = await pair();
    await select(a, 1, 0);
    void a.openComments();
    await type(await opened(a, 'y11n-comment-card'), 'comment-text', 'Blue');
    a.shadowRoot!.querySelector('y11n-comment-card')!.dispatchEvent(new CustomEvent('dialog-close'));
    await rowAbove(w);
    // Pen, 30: from row 3 to row 5
    await select(b, 2, 1, 4, 1);
    b.sortSelection('ascending');
    await w.settle();
    const row = [2, 3, 4].find((r) => raw(w, 0, `${r}:0`) === 'Pen')!;
    await select(a, row, 0);
    void a.openComments();
    expect(field(await opened(a, 'y11n-comment-card'), 'comment-text').value).toBe('Blue');
    await finish(w);
  });

  it('is said to be lost with its cell, in an open card and in a closed one', async () => {
    for (const closed of [false, true]) {
      const { w, a, b } = await pair();
      await select(a, 2, 0);
      void a.openComments();
      await type(await opened(a, 'y11n-comment-card'), 'comment-text', 'Blue');
      if (closed) a.shadowRoot!.querySelector('y11n-comment-card')!.dispatchEvent(new CustomEvent('dialog-close'));
      await a.updateComplete;
      b.deleteRows(2);
      await w.settle();
      await a.updateComplete;
      await tick();
      expect(a.shadowRoot!.querySelector('y11n-comment-card')).toBeNull();
      expect(closed ? inner(a)._remoteAnnouncement : said(a)).toContain('Your unsent comment on A3 is lost: Bo deleted row 3');
      expect(a.shadowRoot!.activeElement?.getAttribute('role')).toBe('gridcell');
      if (!closed) {
        a.shadowRoot!.activeElement!.dispatchEvent(new KeyboardEvent('keydown', { key: 'x', bubbles: true, composed: true, cancelable: true }));
        expect(inner(a)._isEditing).toBe(false);
      }
      await finish(w);
      document.body.innerHTML = '';
    }
  });

  it('is on the cell it was opened for when an own insertion is confirmed', async () => {
    const { w, a } = await pair();
    await select(a, 2, 0);
    a.insertRowsAtSelection('above');
    void a.openComments();
    const card = await opened(a, 'y11n-comment-card');
    await w.settle();
    await type(card, 'comment-text', 'Ink?');
    await click(card, 'comment-send');
    await finish(w);
    expect(comments(a)).toEqual([[{ row: 3, col: 0 }, 'Ink?']]);
  });
});

describe('the cells a dialog is open for or names', () => {
  it('get the validation rule where they are now, a new one and a changed one', async () => {
    const { w, a, b } = await pair();
    await select(a, 1, 1, 3, 1);
    void a.openValidationDialog();
    let d = await opened(a, 'y11n-validation-dialog');
    const kind = field(d, 'validation-type') as unknown as HTMLSelectElement;
    kind.value = 'custom';
    kind.dispatchEvent(new Event('change', { bubbles: true }));
    await d.updateComplete;
    await type(d, 'validation-formula', '=B2>Other!A1');
    await rowAbove(w);
    expect(field(d, 'validation-formula').value).toBe('=B3>Other!A1');
    await submit(d);
    await w.settle();
    const range = { start: { row: 2, col: 1 }, end: { row: 4, col: 1 } };
    expect(b.getValidations()).toMatchObject([{ ranges: [range], formula1: '=B3>Other!A1' }]);

    await select(a, 2, 1, 4, 1);
    void a.openValidationDialog();
    d = await opened(a, 'y11n-validation-dialog');
    await type(d, 'validation-formula', '=B3>1');
    await rowAbove(w);
    await submit(d);
    await finish(w);
    expect(b.getValidations()).toMatchObject([{ ranges: [{ start: { row: 3, col: 1 }, end: { row: 5, col: 1 } }], formula1: '=B4>1' }]);
  });

  it('write the formula of a rule anew for the first cell that is left', async () => {
    const { w, a, b } = await pair();
    a.addValidation({ type: 'custom', formula1: '=B2>0', ranges: [{ start: { row: 1, col: 1 }, end: { row: 3, col: 1 } }] });
    await w.settle();
    await select(a, 1, 1, 3, 1);
    void a.openValidationDialog();
    const d = await opened(a, 'y11n-validation-dialog');
    b.deleteRows(1);
    await w.settle();
    expect(field(d, 'validation-formula').value).toBe('=B2>0');
    await submit(d);
    await finish(w);
    expect(b.getValidations()).toMatchObject([{ ranges: [{ start: { row: 1, col: 1 }, end: { row: 2, col: 1 } }], formula1: '=B2>0' }]);
  });

  it('stay the source and the place of a chart, with that section closed', async () => {
    const { w, a, b } = await pair();
    const id = a.addChart({ type: 'column', source: 'A1:B4', cell: { row: 6, col: 4 } });
    await w.settle();
    void a.openChartDialog(id);
    const d = await opened(a, 'y11n-chart-dialog');
    await type(d, 'chart-title', 'Stock');
    await rowAbove(w);
    expect(field(d, 'chart-source').value).toBe('A2:B5');
    await submit(d);
    await finish(w);
    expect(b.getCharts()).toMatchObject([{ title: 'Stock', source: '=A2:B5', anchor: { row: 7, col: 4 } }]);
  });

  it('stay those of sparklines', async () => {
    const { w, a, b } = await pair();
    a.addSparklines({ type: 'line', source: 'B2:C2', range: { start: { row: 1, col: 4 }, end: { row: 3, col: 4 } }, markers: false, axis: 'own' });
    await w.settle();
    await select(a, 1, 4);
    void a.openSparklineDialog();
    const d = await opened(a, 'y11n-sparkline-dialog');
    await rowAbove(w);
    await type(d, 'sparkline-source', field(d, 'sparkline-source').value.replace('C', 'D'));
    await submit(d);
    await finish(w);
    expect(b.getSparklines()).toMatchObject([{ source: '=B3:D3', range: { start: { row: 2, col: 4 }, end: { row: 4, col: 4 } } }]);
  });

  it('become a table, and stay the range of one', async () => {
    const { w, a, b } = await pair();
    await select(a, 0, 0, 3, 2);
    void a.openTableDialog();
    await opened(a, 'y11n-table-dialog');
    await rowAbove(w);
    await submit(await opened(a, 'y11n-table-dialog'));
    await w.settle();
    expect(b.getTables()).toMatchObject([{ range: { start: { row: 1, col: 0 }, end: { row: 4, col: 2 } } }]);
    await select(a, 2, 0);
    void a.openTableDialog();
    const d = await opened(a, 'y11n-table-dialog');
    await rowAbove(w);
    await type(d, 'table-name', 'Stock');
    await submit(d);
    await finish(w);
    expect(b.getTables()).toMatchObject([{ name: 'Stock', range: { start: { row: 2, col: 0 }, end: { row: 5, col: 2 } } }]);
  });

  it('are merged where they are when the question is answered', async () => {
    const { w, a, b } = await pair();
    await select(a, 1, 0, 1, 1);
    void a.mergeSelection('cells');
    const d = await opened(a, 'y11n-merge-dialog');
    await rowAbove(w);
    await click(d, 'merge-confirm');
    await finish(w);
    expect(b.getMergedRanges()).toEqual([{ start: { row: 2, col: 0 }, end: { row: 2, col: 1 } }]);
    expect(raw(w, 1, '2:0')).toBe('Pen');
  });

  it('get the format and the size that were chosen, also when an own insertion is confirmed meanwhile', async () => {
    const { w, a, b } = await pair();
    for (const own of [false, true]) {
      const at = own ? 2 : 1;
      await select(a, at, 1);
      if (own) a.insertRowsAtSelection('above');
      void a.openFormatDialog('font');
      const d = await opened(a, 'y11n-format-dialog');
      if (own) await w.settle();
      else await rowAbove(w);
      d.dispatchEvent(new CustomEvent('format-save', { detail: own ? { format: { italic: true } } : { format: { bold: true } } }));
      await w.settle();
    }
    expect([raw(w, 1, '3:1'), b.getSheetData('Main').get('3:1')?.format]).toEqual(['30', { bold: true, italic: true }]);
    await select(a, 3, 0, 3, 29);
    void a.openSizeDialog('row');
    const d = await opened(a, 'y11n-size-dialog');
    await rowAbove(w);
    await type(d, 'size', '50');
    await submit(d);
    await finish(w);
    expect(b.getRowHeights()).toEqual({ 4: 50 });
  });

  it('stay those of goal seek, what it found included', async () => {
    const { w, a } = await pair();
    await select(a, 4, 1);
    void a.openGoalSeek();
    const d = await opened(a, 'y11n-goal-seek-dialog');
    await type(d, 'goal-changing', 'B2');
    await type(d, 'goal-value', '100');
    await rowAbove(w);
    expect([field(d, 'goal-cell').value, field(d, 'goal-changing').value]).toEqual(['B6', 'B3']);
    await submit(d);
    for (let i = 0; i < 100 && !field(d, 'goal-keep'); i++) await tick();
    await click(d, 'goal-keep');
    await finish(w);
    expect([raw(w, 1, '2:1'), raw(w, 1, '1:1')]).toEqual(['81', 'Qty']);
  });

  it('stay those of a data table', async () => {
    const { w, a } = await pair();
    await write(a, 1, 6, '=B5');
    await write(a, 2, 5, '1');
    await w.settle();
    await select(a, 1, 6);
    void a.openDataTableDialog();
    const d = await opened(a, 'y11n-data-table-dialog');
    await type(d, 'data-table-range', 'F2:G5');
    await type(d, 'data-table-col', '$B$2');
    await rowAbove(w);
    expect([field(d, 'data-table-range').value, field(d, 'data-table-col').value]).toEqual(['F3:G6', '$B$3']);
    await finish(w);
  });

  it('stay those of a scenario, with the values typed for them', async () => {
    const { w, a, b } = await pair();
    const id = a.addScenario({ name: 'Best', cells: [{ cell: { row: 1, col: 1 }, value: '99' }, { cell: { row: 2, col: 1 }, value: '=C3' }] });
    await w.settle();
    void a.openScenarioManager();
    const d = await opened(a, 'y11n-scenario-dialog');
    await click(d, 'scenario-edit');
    await tick();
    await d.updateComplete;
    await type(d, 'scenario-value-B2', '=C2*2');
    await rowAbove(w);
    expect(field(d, 'scenario-cells').value).toBe('B3:B4');
    await submit(d);
    await finish(w);
    expect(b.getScenarios()).toMatchObject([
      { id, cells: [{ cell: { row: 2, col: 1 }, value: '=C3*2' }, { cell: { row: 3, col: 1 }, value: '=C4' }] },
    ]);
  });

  it('stay those of a conditional format and of a name', async () => {
    const { w, a, b } = await pair();
    await select(a, 1, 1, 3, 1);
    void a.openConditionalFormatManager();
    let d = await opened(a, 'y11n-conditional-format-dialog');
    await click(d, 'cf-new');
    await type(d, 'cf-value', '=$C$2');
    await rowAbove(w);
    expect([field(d, 'cf-range').value, field(d, 'cf-value').value]).toEqual(['B3:B5', '=$C$3']);
    await submit(d);
    await w.settle();
    expect(b.getConditionalFormats()).toMatchObject([{ range: { start: { row: 2, col: 1 }, end: { row: 4, col: 1 } }, condition: { value: '=$C$3' } }]);
    d.dispatchEvent(new CustomEvent('cf-close'));
    await select(a, 2, 1, 4, 1);
    void a.openNameManager();
    d = await opened(a, 'y11n-name-manager');
    await click(d, 'name-new');
    await type(d, 'name-name', 'Amounts');
    await rowAbove(w);
    b.renameSheet('Main', 'Stock list');
    await w.settle();
    await submit(d);
    await finish(w);
    expect(b.getNames()).toMatchObject([{ name: 'Amounts', refersTo: "='Stock list'!$B$4:$B$6", sheet: 'Stock list' }]);
  });

  it('stay the source of a pivot table and its place, a new one and a changed one', async () => {
    const { w, a, b } = await pair();
    const { cell } = a.insertPivotTable({ source: 'Main!A1:C4', rows: [{ field: 'Item' }], values: [{ field: 'Qty', summary: 'sum' }] }, { cell: { row: 8, col: 5 } } as never);
    await w.settle();
    await select(a, cell.row, cell.col);
    void a.openPivotDialog();
    const d = await opened(a, 'y11n-pivot-dialog');
    await rowAbove(w);
    expect(d.shadowRoot.textContent).not.toContain('not a table');
    await type(d, 'pivot-name', 'Sold');
    await submit(d);
    await finish(w);
    expect(b.getPivotTables()).toMatchObject([{ cell: { row: 9, col: 5 }, options: { name: 'Sold' } }]);
    expect(b.getPivotTables()[0].formula).toContain('Main!$A$2:$A$5');
  });
});

describe('each text field of a dialog moves only what the dialog will read as cells', () => {
  /** Those that keep their id: the value typed for a cell is named after it */
  const all = (d: Dialog) => [...d.shadowRoot.querySelectorAll<HTMLInputElement>('input[type="text"], input:not([type]), textarea')].filter((el) => !el.readOnly && !el.disabled && !el.id.startsWith('scenario-value'));

  /** Type in every text field of a dialog: `cells` and `formulas` move, the others don't. Returns which fields there are. */
  async function check(open: (g: Y11nSpreadsheet) => unknown, selector: string, cells: readonly string[], formulas: readonly string[], prepare: (d: Dialog, a: Y11nSpreadsheet) => unknown = () => {}, before: (a: Y11nSpreadsheet) => unknown = () => {}): Promise<string[]> {
    const { w, a } = await pair();
    await select(a, 1, 1, 3, 2);
    await before(a);
    await w.settle();
    void open(a);
    const d = await opened(a, selector);
    await prepare(d, a);
    await d.updateComplete;
    const ids = all(d).map((el) => el.id);
    for (const [text, asCells, asFormula] of [
      ['B2', 'B3', 'B3'],
      ['Q4', 'Q5', 'Q5'],
      ['A2 is ok', 'A2 is ok', 'A3 is ok'],
      ['see B2', 'see B2', 'see B3'],
      ['', '', ''],
    ] as const) {
      // One after the other: a dialog can read one field when another changes
      for (const id of ids) {
        if (!field(d, id)) continue;
        const el = field(d, id);
        el.focus();
        el.value = text;
        el.dispatchEvent(new Event('input', { bubbles: true, composed: true }));
        await d.updateComplete;
        await rowAbove(w);
        await d.updateComplete;
        expect([id, field(d, id)?.value]).toEqual([id, cells.includes(id) ? asCells : formulas.includes(id) ? asFormula : text]);
      }
    }
    return ids;
  }

  const pick = async (d: Dialog, id: string, value: string) => {
    const el = field(d, id) as unknown as HTMLSelectElement;
    el.value = value;
    el.dispatchEvent(new Event('change', { bubbles: true }));
    await d.updateComplete;
  };

  it('conditional formats', async () => {
    const open = (g: Y11nSpreadsheet) => g.openConditionalFormatManager();
    const form = (kind: string) => async (d: Dialog) => {
      await click(d, 'cf-new');
      await pick(d, 'cf-kind', kind);
      if (kind === 'cellValue') await pick(d, 'cf-comparison', 'between');
    };
    const selector = 'y11n-conditional-format-dialog';
    expect(await check(open, selector, ['cf-range'], [], form('cellValue'))).toEqual(expect.arrayContaining(['cf-range', 'cf-value', 'cf-value2', 'cf-label']));
    expect(await check(open, selector, ['cf-range'], [], form('text'))).toContain('cf-text');
    expect(await check(open, selector, ['cf-range'], ['cf-formula'], form('formula'))).toContain('cf-formula');
  });

  it('a stored rule with text that looks like a cell is saved with it', async () => {
    const { w, a, b } = await pair();
    a.addConditionalFormat({ range: { start: { row: 1, col: 3 }, end: { row: 9, col: 3 } }, condition: { type: 'cellValue', operator: 'equal', value: 'Q4' }, format: { bold: true } });
    a.addConditionalFormat({ range: { start: { row: 1, col: 4 }, end: { row: 9, col: 4 } }, condition: { type: 'cellValue', operator: 'equal', value: '=Q4' }, format: { bold: true } });
    await w.settle();
    void a.openConditionalFormatManager();
    const d = await opened(a, 'y11n-conditional-format-dialog');
    for (const i of [0, 1]) {
      const edit = [...d.shadowRoot.querySelectorAll<HTMLElement>('button')].filter((el) => /^edit/i.test(el.getAttribute('aria-label') ?? el.textContent!.trim()))[i];
      edit.click();
      await d.updateComplete;
      await rowAbove(w);
      await submit(d);
      await w.settle();
    }
    expect(b.getConditionalFormats().map(({ condition }) => (condition as { value: string }).value).sort()).toEqual(['=Q6', 'Q4']);
    await finish(w);
  });

  it('data validation', async () => {
    const open = (g: Y11nSpreadsheet) => g.openValidationDialog();
    const selector = 'y11n-validation-dialog';
    const of = (type: string) => (d: Dialog) => pick(d, 'validation-type', type);
    const limits = ['validation-min', 'validation-max'];
    expect(await check(open, selector, limits, [], of('decimal'))).toEqual(limits);
    expect(await check(open, selector, [], ['validation-formula'], of('custom'))).toEqual(['validation-formula']);
    expect(await check(open, selector, [], [], of('list'))).toEqual(['validation-values']);
    const cells = async (d: Dialog) => {
      await of('list')(d);
      d.shadowRoot.querySelector<HTMLInputElement>('input[value="cells"]')!.click();
    };
    expect(await check(open, selector, ['validation-reference'], [], cells)).toEqual(['validation-reference']);
    for (const tab of ['prompt', 'error']) {
      const texts = async (d: Dialog) => {
        await of('custom')(d);
        [...d.shadowRoot.querySelectorAll<HTMLElement>('[role="tab"]')][tab === 'prompt' ? 1 : 2].click();
      };
      expect(await check(open, selector, [], [], texts)).toEqual([`validation-${tab}-title`, `validation-${tab}-text`]);
    }
  });

  it('a limit on its way to a number, a date or a time', async () => {
    const { w, a } = await pair();
    await select(a, 1, 1);
    void a.openValidationDialog();
    const d = await opened(a, 'y11n-validation-dialog');
    await pick(d, 'validation-type', 'time');
    for (const [text, now] of [['10:3', '10:3'], ['10:30', '10:30'], ['2026-01-05', '2026-01-05'], ['$B$2', '$B$3'], ['=B2', '=B3'], ['Other!B2', 'Other!B2']]) {
      await type(d, 'validation-min', text);
      await rowAbove(w);
      await d.updateComplete;
      expect(field(d, 'validation-min').value).toBe(now);
    }
  });

  it('goal seek and data tables', async () => {
    expect(await check((g) => g.openGoalSeek(), 'y11n-goal-seek-dialog', ['goal-cell', 'goal-changing'], [])).toEqual(['goal-cell', 'goal-value', 'goal-changing']);
    const table = ['data-table-range', 'data-table-row', 'data-table-col'];
    expect(await check((g) => g.openDataTableDialog(), 'y11n-data-table-dialog', table, [])).toEqual(table);
  });

  it('scenarios', async () => {
    const edit = async (d: Dialog) => {
      await click(d, 'scenario-add');
      await tick();
      await d.updateComplete;
    };
    expect(await check((g) => g.openScenarioManager(), 'y11n-scenario-dialog', ['scenario-cells'], [], edit)).toEqual(expect.arrayContaining(['scenario-name', 'scenario-cells', 'scenario-comment']));
    // The value typed for a cell
    const { w, a, b } = await pair();
    a.addScenario({ name: 'Best', cells: [{ cell: { row: 1, col: 1 }, value: '99' }, { cell: { row: 2, col: 1 }, value: '1' }] });
    await w.settle();
    void a.openScenarioManager();
    const d = await opened(a, 'y11n-scenario-dialog');
    await click(d, 'scenario-edit');
    await tick();
    await d.updateComplete;
    await type(d, 'scenario-value-B2', 'Q4');
    await type(d, 'scenario-value-B3', '=Q4');
    await rowAbove(w);
    await submit(d);
    await finish(w);
    expect(b.getScenarios()[0].cells.map((c) => c.value)).toEqual(['Q4', '=Q5']);
  });

  it('charts, sparklines, tables and pivot tables', async () => {
    const everything = (d: Dialog) => d.shadowRoot.querySelectorAll<HTMLElement>('button[aria-expanded="false"]').forEach((el) => el.click());
    const chart = await check((g) => g.openChartDialog(), 'y11n-chart-dialog', ['chart-source', 'chart-cell'], [], everything);
    expect(chart).toEqual(expect.arrayContaining(['chart-source', 'chart-title', 'chart-cell', 'chart-category-title']));
    expect(await check((g) => g.openSparklineDialog(), 'y11n-sparkline-dialog', ['sparkline-source', 'sparkline-range'], [])).toEqual(['sparkline-source', 'sparkline-range']);
    expect(await check((g) => g.openTableDialog(), 'y11n-table-dialog', ['table-range'], [])).toEqual(['table-name', 'table-range']);
    expect(await check((g) => g.openPivotDialog(), 'y11n-pivot-dialog', ['pivot-source', 'pivot-cell'], [])).toEqual(expect.arrayContaining(['pivot-name']));
  });

  it('names, whose formula needs no "="', async () => {
    const add = (d: Dialog) => click(d, 'name-new');
    expect(await check((g) => g.openNameManager(), 'y11n-name-manager', [], ['name-refers'], add)).toEqual(['name-name', 'name-refers']);
  });

  it('comments', async () => {
    expect(await check((g) => g.openComments(), 'y11n-comment-card', [], [])).toEqual(['comment-text']);
  });
});

describe('what was open for cells that are deleted', () => {
  const OPEN: Array<[string, string, (g: Y11nSpreadsheet) => unknown]> = [
    ['validation', 'y11n-validation-dialog', (g) => g.openValidationDialog()],
    ['Format cells', 'y11n-format-dialog', (g) => g.openFormatDialog()],
    ['row height', 'y11n-size-dialog', (g) => g.openSizeDialog('row')],
    ['Paste Special', '.ls-paste-special', (g) => g.openPasteSpecial()],
    ['the cell menu', 'y11n-menu', (g) => (g as unknown as { _requestCellMenu(e: KeyboardEvent): boolean })._requestCellMenu(new KeyboardEvent('keydown'))],
  ];
  for (const [name, selector, open] of OPEN) {
    it(`closes and says so, and changes nothing else: ${name}`, async () => {
      const { w, a, b } = await pair();
      await select(a, 2, 0);
      a.focus();
      void open(a);
      for (let i = 0; i < 100 && !a.shadowRoot!.querySelector(selector); i++) await tick();
      await tick();
      expect(a.shadowRoot!.querySelector(selector)).not.toBeNull();
      b.deleteRows(2);
      await w.settle();
      await a.updateComplete;
      await tick();
      expect(a.shadowRoot!.querySelector(selector)).toBeNull();
      expect(inner(a)._dialogs.isOpen).toBe(false);
      expect(said(a)).toContain('Bo deleted row 3');
      const focused = a.shadowRoot!.activeElement!;
      expect(focused?.getAttribute('role')).toBe('gridcell');
      focused.dispatchEvent(new KeyboardEvent('keydown', { key: 'x', bubbles: true, composed: true, cancelable: true }));
      expect(inner(a)._isEditing).toBe(false);
      await finish(w);
    });
  }
});

describe('what is open while the workbook is loaded again', () => {
  it('closes, says so, and keeps an unsent comment for its cell', async () => {
    const { w, a } = await pair();
    const again = () => a.loadWorkbook(w.sequencer.workbook(), { preserveView: true, preserveHistory: true });
    await select(a, 2, 0);
    a.focus();
    void a.openComments();
    await type(await opened(a, 'y11n-comment-card'), 'comment-text', 'Blue');
    again();
    await tick();
    expect(a.shadowRoot!.querySelector('y11n-comment-card')).toBeNull();
    expect(said(a)).toContain('What was open has closed: the workbook was reloaded. Your unsent comment on A3 is kept');
    expect(a.shadowRoot!.activeElement?.getAttribute('role')).toBe('gridcell');
    a.shadowRoot!.activeElement!.dispatchEvent(new KeyboardEvent('keydown', { key: 'x', bubbles: true, composed: true, cancelable: true }));
    expect(inner(a)._isEditing).toBe(false);
    void a.openComments();
    expect(field(await opened(a, 'y11n-comment-card'), 'comment-text').value).toBe('Blue');
    await finish(w);
  });
});

describe('popups over the cells', () => {
  const FILTER = { start: { row: 0, col: 0 }, end: { row: 3, col: 2 } };
  const menu = (g: Y11nSpreadsheet) => g.shadowRoot!.querySelector<HTMLElement>('.ls-filter-menu');

  it('keep the filter menu open for its column when one is inserted before it', async () => {
    const { w, a, b } = await pair();
    a.setFilter(FILTER);
    await a.openFilterMenu(1);
    expect(menu(a)!.getAttribute('aria-label')).toContain('Qty');
    b.insertColumns(0);
    await w.settle();
    expect(menu(a)!.getAttribute('aria-label')).toContain('Qty');
    expect(menu(a)!.contains(a.shadowRoot!.activeElement)).toBe(true);
    const box = [...menu(a)!.querySelectorAll<HTMLInputElement>('[data-filter-item]')].find((el) => el.closest('label')!.textContent!.trim() === '30')!;
    box.click();
    await a.updateComplete;
    menu(a)!.querySelector<HTMLElement>('.ls-filter-ok')!.click();
    expect(a.getFilter()).toMatchObject({ columns: [{ col: 2, values: ['7', '12', '49'] }] });
    await finish(w);
  });

  it('close the filter menu with its column, and keep the focus in the grid', async () => {
    const { w, a, b } = await pair();
    a.setFilter(FILTER);
    await a.openFilterMenu(1);
    b.deleteColumns(1);
    await w.settle();
    await a.updateComplete;
    await tick();
    expect(menu(a)).toBeNull();
    expect(a.shadowRoot!.activeElement?.getAttribute('role')).toBe('gridcell');
    expect(said(a)).toContain('Bo deleted column B');
    await finish(w);
  });

  it('close the filter menu when an own undo that waited takes the filter away, and say so', async () => {
    const { w, a } = await pair();
    a.setFilter(FILTER);
    await select(a, 6, 0);
    a.focus();
    a.insertRowsAtSelection('above');
    a.undo();
    a.undo();
    await a.openFilterMenu(1);
    expect(menu(a)).not.toBeNull();
    await w.settle();
    await a.updateComplete;
    await tick();
    expect([menu(a), a.getFilter()]).toEqual([null, null]);
    const focused = a.shadowRoot!.activeElement!;
    expect(focused?.getAttribute('role')).toBe('gridcell');
    expect(said(a)).toContain('what it showed is gone');
    focused.dispatchEvent(new KeyboardEvent('keydown', { key: 'x', bubbles: true, composed: true, cancelable: true }));
    expect(inner(a)._isEditing).toBe(false);
    await finish(w);
  });

  it('keep the values of a cell open, and the focus when they are gone', async () => {
    const { w, a, b } = await pair();
    await write(b, 5, 5, '={{1;2;3}}');
    await w.settle();
    await select(a, 5, 5);
    a.focus();
    await a.showCellValues('5:5');
    const card = () => a.shadowRoot!.querySelector<HTMLElement>('.ls-array-card');
    await rowAbove(w);
    expect(card()!.getAttribute('aria-label')).toContain('F7');
    await write(b, 6, 5, 'x');
    await w.settle();
    await a.updateComplete;
    await tick();
    expect(card()).toBeNull();
    expect(a.shadowRoot!.activeElement?.getAttribute('role')).toBe('gridcell');
    await finish(w);
  });

  it('close the values of a cell deleted together with the row above, and keep the focus', async () => {
    const { w, a, b } = await pair();
    await write(b, 5, 5, '={{1;2;3}}');
    await w.settle();
    await select(a, 5, 5);
    a.focus();
    await a.showCellValues('5:5');
    b.deleteRows(4, 2);
    await w.settle();
    await a.updateComplete;
    await tick();
    expect(a.shadowRoot!.querySelector('.ls-array-card')).toBeNull();
    expect(a.shadowRoot!.activeElement?.getAttribute('role')).toBe('gridcell');
    expect(said(a)).toContain('Bo deleted rows 5 to 6');
    await finish(w);
  });

  it('keep the choices of a cell open and put the one chosen there', async () => {
    const { w, a } = await pair();
    a.addValidation({ type: 'list', values: ['Pen', 'Nib'], ranges: [{ start: { row: 1, col: 0 }, end: { row: 1, col: 0 } }] });
    await w.settle();
    await select(a, 1, 0);
    a.focus();
    (a as unknown as { _openChoicePicker(): void })._openChoicePicker();
    await a.updateComplete;
    await tick();
    await rowAbove(w);
    const picker = a.shadowRoot!.querySelector<HTMLElement>('.ls-choice-picker')!;
    expect(picker).not.toBeNull();
    picker.querySelector('select')!.value = 'Nib';
    picker.querySelector<HTMLElement>('.ls-filter-ok')!.click();
    await finish(w);
    expect([raw(w, 1, '2:0'), raw(w, 1, '1:0')]).toEqual(['Nib', 'Item']);
  });

  it('do in the cell menu what it says for the cell it was opened on', async () => {
    const { w, a, b } = await pair();
    a.addComment({ row: 2, col: 0 }, 'one');
    a.addComment({ row: 3, col: 0 }, 'two');
    await w.settle();
    await select(a, 2, 0);
    a.focus();
    (a as unknown as { _requestCellMenu(e: KeyboardEvent): boolean })._requestCellMenu(new KeyboardEvent('keydown'));
    const m = await opened(a, 'y11n-menu');
    await rowAbove(w);
    m.shadowRoot.querySelector<HTMLElement>('[data-id="delete-comments"]')!.click();
    await finish(w);
    expect(b.getComments().map((c) => c.text)).toEqual(['two']);
  });
});

/** Enter a value as code of the page does. */
async function write(g: Y11nSpreadsheet, row: number, col: number, value: string): Promise<void> {
  const at: CellCoord = { row, col };
  await select(g, at.row, at.col);
  (g as unknown as { _commitRawValue(key: string, value: string): void })._commitRawValue(`${row}:${col}`, value);
  await g.updateComplete;
}

describe('a dialog that is still being loaded', () => {
  const typed = async (a: Y11nSpreadsheet, text: string) => {
    a.focus();
    a.shadowRoot!.querySelector('.ls-grid')!.dispatchEvent(new KeyboardEvent('keydown', { key: 'F2', bubbles: true, composed: true }));
    await a.updateComplete;
    const editor = a.shadowRoot!.querySelector<HTMLTextAreaElement>('#editor')!;
    editor.value = text;
    editor.dispatchEvent(new Event('input', { bubbles: true }));
  };

  it('does not open over what the user began to type meanwhile', async () => {
    const { w, a } = await pair();
    await select(a, 6, 1);
    const asked = a.openComments();
    await typed(a, 'half');
    expect(await asked).toBe(false);
    await a.updateComplete;
    expect(a.shadowRoot!.querySelector('y11n-comment-card')).toBeNull();
    expect([inner(a)._isEditing, a.shadowRoot!.querySelector<HTMLTextAreaElement>('#editor')!.value, raw(w, 0, '6:1')]).toEqual([true, 'half', '']);
    expect(said(a)).toContain('not opened');
  });

  it('gives way to one that was asked for after it', async () => {
    const { a } = await pair();
    await select(a, 1, 0);
    const [first, second] = [a.openComments(), a.openChartDialog()];
    expect([await first, await second]).toEqual([false, true]);
    await a.updateComplete;
    expect(a.shadowRoot!.querySelector('y11n-comment-card')).toBeNull();
    expect(a.shadowRoot!.querySelector('y11n-chart-dialog')).not.toBeNull();
  });
});

describe('a dialog that is still being loaded while the sheet changes', () => {
  const open = (g: Y11nSpreadsheet) => g.shadowRoot!.querySelector('y11n-size-dialog, y11n-chart-dialog');

  it('does not open on another sheet, and says so', async () => {
    const { w, a, b } = await pair();
    await select(a, 1, 0);
    let asked = a.openSizeDialog('row');
    a.activateSheet('Other');
    expect(await asked).toBe(false);
    await a.updateComplete;
    expect([open(a), said(a)]).toEqual([null, 'The dialog was not opened, because what it was for is no longer shown']);
    // Nor when a co-editor deletes the sheet, or the workbook is replaced
    asked = a.openSizeDialog('row');
    b.removeSheet('Other');
    await w.settle();
    expect(await asked).toBe(false);
    asked = a.openSizeDialog('row');
    a.loadWorkbook(a.getWorkbook());
    expect(await asked).toBe(false);
    await a.updateComplete;
    expect(open(a)).toBeNull();
    // The next one opens, with its fields where they belong
    expect(await a.openChartDialog()).toBe(true);
    const d = await opened(a, 'y11n-chart-dialog');
    await type(d, 'chart-source', 'A1:B2');
    await rowAbove(w);
    expect(field(d, 'chart-source').value).toBe('A2:B3');
  });
});

describe('a card that a reload closes', () => {
  it('leaves the text alone that is typed in the formula bar', async () => {
    const { w, a } = await pair();
    await select(a, 6, 1);
    void a.openComments();
    await opened(a, 'y11n-comment-card');
    const bar = a.shadowRoot!.querySelector('y11n-formula-bar')! as LitElement & { draft: string | null };
    const field = bar.shadowRoot!.querySelector<HTMLTextAreaElement>('.formula-input')!;
    field.focus();
    field.value = 'half';
    field.dispatchEvent(new Event('input', { bubbles: true }));
    w.clients[0].session.resync(w.sequencer.snapshot());
    await a.updateComplete;
    await tick();
    expect(a.shadowRoot!.querySelector('y11n-comment-card')).toBeNull();
    expect([bar.draft, raw(w, 0, '6:1')]).toEqual(['half', '']);
  });
});

describe('what an own change that waited does when the server took it', () => {
  it('leaves the edit alone that was begun meanwhile', async () => {
    const { w, a } = await pair();
    await select(a, 0, 0, 3, 2);
    void a.openTableDialog();
    await submit(await opened(a, 'y11n-table-dialog'));
    expect(a.getTables()).toEqual([]);
    await select(a, 6, 1);
    a.focus();
    a.shadowRoot!.querySelector('.ls-grid')!.dispatchEvent(new KeyboardEvent('keydown', { key: 'F2', bubbles: true, composed: true }));
    await a.updateComplete;
    const editor = a.shadowRoot!.querySelector<HTMLTextAreaElement>('#editor')!;
    editor.value = 'half';
    editor.dispatchEvent(new Event('input', { bubbles: true }));
    w.sequencer.process();
    w.clients[0].connection.deliver();
    await a.updateComplete;
    expect(a.getTables()).toHaveLength(1);
    expect([inner(a)._isEditing, a.shadowRoot!.querySelector<HTMLTextAreaElement>('#editor')?.value, raw(w, 0, '6:1')]).toEqual([true, 'half', '']);
    await finish(w);
  });

  it('selects a new table where it is by then', async () => {
    const { w, a, b } = await pair();
    await select(a, 0, 0, 3, 2);
    void a.openTableDialog();
    const d = await opened(a, 'y11n-table-dialog');
    // First at the server; Ana hears of it after she saved
    b.insertRows(0);
    await submit(d);
    await finish(w);
    expect(a.getTables()[0].range.start).toEqual({ row: 1, col: 0 });
    expect(said(a)).toContain('A2:C5');
    expect(a.getTables()[0].range.start).toEqual((a as unknown as { _selection: { activeCell: CellCoord } })._selection.activeCell);
  });
});
