// @vitest-environment jsdom
/**
 * Whatever is open while others change the workbook stays the element it is:
 * each of its controls keeps the focus, the caret and what was typed in it.
 */
import { afterEach, describe, expect, it, vi } from 'vitest';
import type { Workbook } from '../../engine/workbook.js';
import type { SelectionRange } from '../../types.js';
import type { Y11nSpreadsheet } from '../../y11n-spreadsheet.js';
import { type World, world } from './harness.js';

vi.setConfig({ testTimeout: 60_000 });

const INITIAL: Workbook = {
  format: 'y11n-workbook',
  version: 1,
  sheets: [
    {
      id: 'm',
      name: 'Main',
      rows: 60,
      cols: 30,
      cells: Object.fromEntries(
        [
          ['Item', 'Qty', 'Price'],
          ['Pen', '30', '2'],
          ['Ink', '12', '5'],
          ['Cap', '7', '3'],
          ['Sum', '=SUM(B2:B4)', '={{1;2;3}}'],
        ].flatMap((row, r) => row.map((rawValue, c) => [`${r}:${c}`, { rawValue }]))
      ),
    },
    { id: 'o', name: 'Other', rows: 10, cols: 5, cells: { '0:0': { rawValue: '=Main!B3' } } },
  ],
};

const range = (r1: number, c1: number, r2: number, c2: number): SelectionRange => ({ start: { row: r1, col: c1 }, end: { row: r2, col: c2 } });
const tick = () => new Promise((r) => setTimeout(r, 0));

/** What of the grid's own a test reaches for. */
type Internals = {
  _selection: { moveTo(row: number, col: number, extend?: boolean): void };
  _openChoicePicker(): void;
  _commitRawValue(key: string, value: string): boolean;
  _requestCellMenu(e: KeyboardEvent): boolean;
};
const inner = (g: Y11nSpreadsheet) => g as unknown as Internals;

async function select(g: Y11nSpreadsheet, r1: number, c1: number, r2 = r1, c2 = c1): Promise<void> {
  inner(g)._selection.moveTo(r1, c1);
  if (r2 !== r1 || c2 !== c1) inner(g)._selection.moveTo(r2, c2, true);
  g.requestUpdate();
  await g.updateComplete;
}

/** The focused element, inside whatever shadow roots it is. */
function focused(): Element | null {
  let el = document.activeElement;
  while (el?.shadowRoot?.activeElement) el = el.shadowRoot.activeElement;
  return el;
}

const FOCUSABLE = 'button, input, select, textarea, [tabindex]';

/** Everything in an element that can have the focus, shadow roots included. */
function controls(el: Element): HTMLElement[] {
  const out: HTMLElement[] = [];
  for (const root of [el, el.shadowRoot]) {
    for (const child of root?.children ?? []) {
      const { disabled } = child as HTMLInputElement;
      // Not in what is hidden
      if ((child as HTMLElement).hidden) continue;
      if (child.matches(FOCUSABLE) && !disabled) out.push(child as HTMLElement);
      out.push(...controls(child));
    }
  }
  return out;
}

const name = (el: Element) => `${el.tagName.toLowerCase()}#${el.id}.${el.className} ${el.getAttribute('aria-label') ?? el.textContent?.trim().slice(0, 30)}`;

let written = 0;

/** What others do meanwhile, one after the other; none takes away what is open. */
const CHANGES: Array<[string, (g: Y11nSpreadsheet) => unknown]> = [
  ['a row above', (g) => g.insertRows(0)],
  ['a column before', (g) => g.insertColumns(0)],
  ['a sort of other rows', (g) => g.sort(range(40, 0, 44, 2), [{ col: 0, direction: 'descending' }])],
  ['a write', (g) => inner(g)._commitRawValue('45:4', `n${++written}`)],
  ['a new name for the sheet', (g) => g.renameSheet(g.sheets[0], g.sheets[0] === 'Main' ? 'Stock' : 'Main')],
  ['a format', (g) => g.setRangeFormat(range(0, 0, 0, 0), { italic: true })],
  ['a row less above', (g) => g.deleteRows(0)],
];

interface Open {
  name: string;
  selector: string;
  open(g: Y11nSpreadsheet): unknown;
  /** What is in the workbook for it */
  before?(g: Y11nSpreadsheet): unknown;
  /** The cells selected when it is opened */
  at?: [number, number, number?, number?];
  /** Bring up the part of it to test, once it is open */
  then?(el: Element): unknown;
}

const press = (label: string) => (el: Element) => controls(el).find((c) => c.id === label || c.getAttribute('aria-label') === label || c.textContent!.trim() === label)!.click();

const OPEN: Open[] = [
  { name: 'filter menu', selector: '.ls-filter-menu', before: (g) => g.setFilter(range(1, 0, 4, 2)), open: (g) => g.openFilterMenu(1) },
  { name: 'Paste Special', selector: '.ls-paste-special', open: (g) => g.openPasteSpecial() },
  { name: 'values of a cell', selector: '.ls-array-card', at: [5, 2], open: (g) => g.showCellValues('5:2') },
  {
    name: 'choices of a cell',
    selector: '.ls-choice-picker',
    at: [2, 0],
    before: (g) => g.addValidation({ type: 'list', values: ['Pen', 'Nib'], ranges: [range(2, 0, 2, 0)] }),
    open: (g) => inner(g)._openChoicePicker(),
  },
  { name: 'find bar', selector: '.ls-find', open: (g) => g.openFind() },
  { name: 'cell menu', selector: 'y11n-menu', open: (g) => inner(g)._requestCellMenu(new KeyboardEvent('keydown')) },
  { name: 'insert menu', selector: 'y11n-menu', open: (g) => g.openInsertMenu() },
  { name: 'name manager', selector: 'y11n-name-manager', open: (g) => g.openNameManager(), then: press('name-new') },
  { name: 'conditional formats', selector: 'y11n-conditional-format-dialog', open: (g) => g.openConditionalFormatManager(), then: press('cf-new') },
  { name: 'validation', selector: 'y11n-validation-dialog', open: (g) => g.openValidationDialog() },
  { name: 'format', selector: 'y11n-format-dialog', open: (g) => g.openFormatDialog() },
  { name: 'format, borders', selector: 'y11n-format-dialog', open: (g) => g.openFormatDialog('border') },
  { name: 'size', selector: 'y11n-size-dialog', open: (g) => g.openSizeDialog('row') },
  { name: 'comment', selector: 'y11n-comment-card', before: (g) => g.addComment({ row: 2, col: 1 }, 'one'), open: (g) => g.openComments() },
  { name: 'all comments', selector: 'y11n-comments-dialog', before: (g) => g.addComment({ row: 2, col: 1 }, 'one'), open: (g) => g.openAllComments() },
  { name: 'goal seek', selector: 'y11n-goal-seek-dialog', open: (g) => g.openGoalSeek() },
  { name: 'data table', selector: 'y11n-data-table-dialog', at: [2, 0, 4, 2], open: (g) => g.openDataTableDialog() },
  {
    name: 'scenarios',
    selector: 'y11n-scenario-dialog',
    before: (g) => g.addScenario({ name: 'Best', cells: [{ cell: { row: 2, col: 1 }, value: '99' }] }),
    open: (g) => g.openScenarioManager(),
  },
  {
    name: 'a scenario',
    selector: 'y11n-scenario-dialog',
    before: (g) => g.addScenario({ name: 'Best', cells: [{ cell: { row: 2, col: 1 }, value: '99' }, { cell: { row: 3, col: 1 }, value: '9' }] }),
    open: (g) => g.openScenarioManager(),
    then: press('scenario-edit'),
  },
  {
    name: 'chart',
    selector: 'y11n-chart-dialog',
    at: [1, 0, 4, 1],
    open: (g) => g.openChartDialog(),
    then: (el) => el.shadowRoot!.querySelectorAll<HTMLElement>('button[aria-expanded="false"]').forEach((b) => b.click()),
  },
  { name: 'sparkline', selector: 'y11n-sparkline-dialog', open: (g) => g.openSparklineDialog() },
  { name: 'table', selector: 'y11n-table-dialog', at: [1, 0, 4, 2], open: (g) => g.openTableDialog() },
  { name: 'pivot table', selector: 'y11n-pivot-dialog', at: [1, 0, 4, 2], open: (g) => g.openPivotDialog() },
  { name: 'slicer', selector: 'y11n-slicer-dialog', at: [2, 0], before: (g) => g.addTable(range(1, 0, 4, 2)), open: (g) => g.openSlicerDialog() },
  { name: 'merge', selector: 'y11n-merge-dialog', at: [2, 0, 2, 1], open: (g) => g.mergeSelection('cells') },
];

async function opened(w: World, { before, at = [2, 1], open, selector, then }: Open): Promise<Element> {
  const a = w.clients[0].grid;
  // One row and one column are spare, to be deleted again
  a.insertRows(0);
  await before?.(a);
  await w.settle();
  await select(a, ...at);
  a.focus();
  void open(a);
  const find = () => a.shadowRoot!.querySelector(selector);
  for (let i = 0; i < 300 && !find(); i++) await tick();
  const el = find()!;
  expect(el).not.toBeNull();
  await (el as { updateComplete?: Promise<unknown> }).updateComplete;
  await tick();
  await then?.(el);
  await (el as { updateComplete?: Promise<unknown> }).updateComplete;
  await tick();
  return el;
}

async function pair(): Promise<World> {
  const w = await world(INITIAL, ['Ana', 'Bo']);
  Object.assign(w.clients[1].grid, { _focusActiveCell: () => {} });
  return w;
}

afterEach(() => {
  document.body.innerHTML = '';
});

describe('what is open keeps the focus and what is typed in it when others change the workbook', () => {
  for (const what of OPEN) {
    it(what.name, async () => {
      const w = await pair();
      const [a, b] = w.clients.map((c) => c.grid);
      const el = await opened(w, what);
      const count = controls(el).length;
      expect(count).toBeGreaterThan(0);
      const lost: string[] = [];
      for (let i = 0; i < count; i++) {
        const control = controls(el)[i];
        if (!control) continue;
        control.focus();
        if (focused() !== control) continue;
        const field = (control instanceof HTMLInputElement && ['text', 'search'].includes(control.type)) || control instanceof HTMLTextAreaElement ? (control as HTMLInputElement) : null;
        if (field && !field.readOnly) {
          field.value = 'some text';
          field.dispatchEvent(new Event('input', { bubbles: true, composed: true }));
          await tick();
          field.setSelectionRange(2, 4);
        }
        for (const k of [i, i + 3]) {
          const [change, make] = CHANGES[k % CHANGES.length];
          make(b);
          await w.settle();
          await a.updateComplete;
          await tick();
          const now = focused();
          const caret = field && !field.readOnly ? [field.value, field.selectionStart, field.selectionEnd] : null;
          if (now !== control) lost.push(`${change}: ${name(control)} -> ${now ? name(now) : null}`);
          else if (caret) expect([change, name(control), ...caret]).toEqual([change, name(control), 'some text', 2, 4]);
          expect(a.shadowRoot!.querySelector(what.selector), change).toBe(el);
          if (now !== control) break;
        }
      }
      expect(lost).toEqual([]);
    });
  }
});

describe('what is picked in the choices of a cell', () => {
  it('stays picked when others write there, and when it moves', async () => {
    const w = await pair();
    const [a, b] = w.clients.map((c) => c.grid);
    const el = await opened(w, OPEN.find((o) => o.name === 'choices of a cell')!);
    el.querySelector('select')!.value = 'Nib';
    for (const make of [() => inner(b)._commitRawValue('2:0', 'Ink'), () => b.insertRows(0)]) {
      make();
      await w.settle();
      await a.updateComplete;
      expect([el.isConnected, el.querySelector('select')!.value]).toEqual([true, 'Nib']);
    }
  });
});

describe('what is open keeps the focus when the control that has it goes away', () => {
  const CF = { range: range(1, 1, 4, 1), condition: { type: 'cellValue', operator: 'greaterThan', value: '1' }, format: { bold: true } } as const;
  const array = (raw: string) => (g: Y11nSpreadsheet) => inner(g)._commitRawValue('5:2', raw);
  const GONE: Array<Open & { gone: (g: Y11nSpreadsheet) => unknown }> = [
    { name: 'a nested value', selector: '.ls-array-card', at: [5, 2], before: array('={{1,{2;3}}}'), open: (g) => g.showCellValues('5:2'), then: (el) => expect(el.querySelector('.ls-array-nested')).not.toBeNull(), gone: array('={{4;5;6}}') },
    { name: 'a comment', selector: 'y11n-comment-card', before: (g) => g.addComment({ row: 2, col: 1 }, 'one'), open: (g) => g.openComments(), gone: (g) => g.removeComment(g.getComments()[0].id) },
    { name: 'a comment of all', selector: 'y11n-comments-dialog', before: (g) => g.addComment({ row: 2, col: 1 }, 'one'), open: (g) => g.openAllComments(), gone: (g) => g.removeComment(g.getComments()[0].id) },
    {
      name: 'a scenario',
      selector: 'y11n-scenario-dialog',
      before: (g) => g.addScenario({ name: 'Best', cells: [{ cell: { row: 2, col: 1 }, value: '99' }] }),
      open: (g) => g.openScenarioManager(),
      gone: (g) => g.removeScenario(g.getScenarios()[0].id),
    },
    { name: 'a rule', selector: 'y11n-conditional-format-dialog', before: (g) => g.addConditionalFormat(CF), open: (g) => g.openConditionalFormatManager(), gone: (g) => g.removeConditionalFormat(g.getConditionalFormats()[0].id) },
    { name: 'a name', selector: 'y11n-name-manager', before: (g) => g.setNames([{ name: 'Rate', refersTo: '=B3' }]), open: (g) => g.openNameManager(), gone: (g) => g.setNames([]) },
    { name: 'a rule of a cell', selector: 'y11n-validation-dialog', before: (g) => g.addValidation({ type: 'list', values: ['30'], ranges: [range(2, 1, 2, 1)] }), open: (g) => g.openValidationDialog(), gone: (g) => g.removeValidation(g.getValidations()[0].id) },
    { name: 'a table', selector: 'y11n-table-dialog', at: [2, 1], before: (g) => g.addTable(range(1, 0, 4, 2)), open: (g) => g.openTableDialog(), gone: (g) => g.removeTable(g.getTables()[0].name) },
  ];
  for (const what of GONE) {
    it(what.name, async () => {
      let i = 0;
      for (; ; i++) {
        const w = await pair();
        const [a, b] = w.clients.map((c) => c.grid);
        const control = controls(await opened(w, what))[i];
        if (!control) break;
        control.focus();
        if (focused() === control) {
          what.gone(b);
          await w.settle();
          await a.updateComplete;
          for (let n = 0; n < 5; n++) await tick();
          const el = a.shadowRoot!.querySelector(what.selector);
          const now = focused();
          // Still in it, or on the cells when it closed
          expect([name(control), el ? controls(el).includes(now as HTMLElement) : now?.getAttribute('role')], `${now && name(now)}`).toEqual([name(control), el ? true : 'gridcell']);
        }
        document.body.innerHTML = '';
      }
      expect(i).toBeGreaterThan(0);
    });
  }
});

describe('the focus in the sheet tabs when others delete that sheet', () => {
  for (const sheets of [2, 3]) {
    for (const doing of ['on the tab', 'renaming, nothing typed', 'renaming'] as const) {
      it(`${doing}, of ${sheets} sheets`, async () => {
        const w = await pair();
        const [a, b] = w.clients.map((c) => c.grid);
        if (sheets === 3) b.addSheet('Third');
        await w.settle();
        a.activateSheet('Other');
        await a.updateComplete;
        const tabs = a.shadowRoot!.querySelector('y11n-sheet-tabs')!;
        const tab = [...tabs.shadowRoot!.querySelectorAll<HTMLElement>('[role="tab"]')][1];
        tab.focus();
        if (doing !== 'on the tab') {
          tabs.startRename(Number(tab.dataset.sheetId));
          await tabs.updateComplete;
          const field = focused() as HTMLInputElement;
          expect(field.className).toBe('rename-input');
          if (doing === 'renaming') {
            field.value = 'Zed';
            field.dispatchEvent(new Event('input', { bubbles: true, composed: true }));
          }
        }
        b.removeSheet('Other');
        await w.settle();
        await a.updateComplete;
        await tick();
        const now = focused()!;
        // The bar goes with the last but one sheet; a name being typed goes nowhere, like the text of a cell
        expect(now.getAttribute('role')).toBe(sheets === 3 && doing !== 'renaming' ? 'tab' : 'gridcell');
        const said = (a as unknown as { _modeAnnouncement: string })._modeAnnouncement;
        if (doing === 'renaming') {
          expect(said).toBe('The name Zed was not given: Bo deleted the sheet Other. What you type is ignored until you press an arrow key, Enter, F2 or Escape');
          now.dispatchEvent(new KeyboardEvent('keydown', { key: 'x', bubbles: true, composed: true, cancelable: true }));
          await a.updateComplete;
          expect((a as unknown as { _isEditing: boolean })._isEditing).toBe(false);
        } else expect(said).not.toContain('ignored');
        expect(a.sheets).toEqual(sheets === 3 ? ['Main', 'Third'] : ['Main']);
      });
    }
  }
});
