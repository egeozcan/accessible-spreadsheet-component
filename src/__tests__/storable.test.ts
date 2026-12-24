// @vitest-environment jsdom
/** Nothing the grid accepts is refused when the workbook is loaded or a transaction is read: what is too long, too large or not a format is refused at once. */
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import type { LitElement } from 'lit';
import '../y11n-spreadsheet.js';
import type { Y11nSpreadsheet } from '../y11n-spreadsheet.js';
import { applyOperations } from '../collab/apply.js';
import { parseOperations } from '../collab/operations.js';
import type { Operation, Transaction } from '../collab/operation-types.js';
import { DEFAULT_WORKBOOK_LIMITS, parseWorkbook } from '../engine/workbook.js';
import type { CellFormat, ConditionalFormatRuleInput } from '../types.js';
import { adjustFormulaForStructureChange } from '../utils/references.js';
import { go, gridData, mount, press, range, raw, said, type } from './object-helpers.js';

const TEXT = 'x'.repeat(32_768);
const FORMULA = `=${'1+'.repeat(4096)}1`;
/** Longer than any that is stored */
const ENDLESS = `=${'1+'.repeat(16_384)}1`;

let el: Y11nSpreadsheet;
let sent: Transaction[];
let text: string;
beforeEach(async () => {
  document.body.innerHTML = '';
  Object.defineProperty(navigator, 'clipboard', {
    configurable: true,
    value: { readText: async () => text, read: async () => Promise.reject(new Error('no read()')), writeText: async (t: string) => void (text = t) },
  });
  el = await mount({ '0:0': '5', '1:0': 'a' });
  sent = [];
  el.addEventListener('operation', (e) => sent.push((e as CustomEvent).detail.transaction));
});
afterEach(() => {
  Reflect.deleteProperty(navigator, 'clipboard');
  vi.restoreAllMocks();
});
/** The workbook loads, and what was sent is read. */
const storable = () => {
  parseWorkbook(JSON.parse(JSON.stringify(el.getWorkbook())));
  for (const tx of sent) parseOperations(JSON.parse(JSON.stringify(tx)));
};
const editor = () => el.shadowRoot!.querySelector<HTMLTextAreaElement>('#editor');
const paste = async (row: number, col: number, given: string) => {
  text = given;
  await go(el, row, col);
  await el.paste();
  await el.updateComplete;
};

describe('text that is too long', () => {
  it.each([
    ['text', TEXT, 'A cell holds at most 32,767 characters'],
    ['a formula', FORMULA, 'A formula has at most 8,192 characters'],
  ])('is refused when it is typed, with the editor open (%s)', async (_what, typed, message) => {
    await type(el, 0, 0, typed);
    expect([editor()?.value === typed, raw(el, '0:0'), el.shadowRoot!.querySelector('#editor-error')?.textContent]).toEqual([true, '5', message]);
    expect(said(el)).toContain(message);
    storable();
  });

  it('is left out of a paste, which says so', async () => {
    await paste(3, 0, `ok\n${TEXT}\n${FORMULA}\nend`);
    expect([raw(el, '3:0'), raw(el, '4:0'), raw(el, '5:0'), raw(el, '6:0')]).toEqual(['ok', '', '', 'end']);
    expect(said(el)).toContain('2 values were rejected: A cell holds at most 32,767 characters');
    storable();
  });

  it('is left out when the page puts it into a change', async () => {
    const logged = vi.spyOn(console, 'error').mockImplementation(() => undefined);
    el.addEventListener('before-change', (e) => {
      for (const change of (e as CustomEvent).detail.changes) if (change.cellId === '3:0') change.value = TEXT;
    });
    await paste(3, 0, 'a\nb');
    expect([raw(el, '3:0'), raw(el, '4:0'), logged.mock.calls.length]).toEqual(['', 'b', 1]);
    storable();
  });

  it('is left out of a fill', async () => {
    // As long as it can be: one row down, a reference has a character more
    const formula = `=${'A9+'.repeat(2730)}1`;
    el.setData(gridData({ '0:0': formula }));
    expect(formula).toHaveLength(8192);
    await go(el, 0, 0, 1, 0);
    await press(el, 'd', { ctrlKey: true, code: 'KeyD' });
    expect(raw(el, '1:0')).toBe('');
    expect(said(el)).toContain('A formula has at most 8,192 characters');
    storable();
  });

  it.each([
    ['setData', () => el.setData(gridData({ '0:0': TEXT }))],
    ['setSheetData', () => el.setSheetData('Other', gridData({ '0:0': ENDLESS }))],
    ['setSheetsData', () => el.setSheetsData({ Sheet1: gridData({ '0:0': 'new' }), Other: gridData({ '0:0': TEXT }) })],
    ['addSheet', () => void el.addSheet('More', { data: gridData({ '0:0': TEXT }) })],
    ['fromCSV', () => el.fromCSV(`new,${TEXT}`)],
    ['defineName', () => el.defineName('rate', FORMULA)],
    ['setNames', () => el.setNames([{ name: 'a', refersTo: '=1' }, { name: 'rate', refersTo: ENDLESS }])],
  ])('is refused by %s, which changes nothing', (method, call) => {
    el.addSheet('Other');
    const before = el.getWorkbook();
    expect(call).toThrow(RangeError);
    expect(call).toThrow(method);
    expect(el.getWorkbook()).toEqual(before);
    storable();
  });

  it('is refused by convertToList when the list would be', () => {
    el.setData(gridData({ '0:0': 'a,'.repeat(3000) }));
    expect(() => el.convertToList(range(0, 0, 0, 0))).toThrow(RangeError);
    storable();
  });

  it('keeps the data property from being taken over, which the console says', async () => {
    const logged = vi.spyOn(console, 'error').mockImplementation(() => undefined);
    el.data = gridData({ '0:0': 'new', '4:0': TEXT });
    await el.updateComplete;
    expect([raw(el, '0:0'), raw(el, '4:0')]).toEqual(['5', '']);
    expect(logged.mock.calls[0][0]).toContain('data: the text for A5 has more than 32767 characters');
    storable();
    el.data = gridData({ '0:0': 'new' });
    await el.updateComplete;
    expect(raw(el, '0:0')).toBe('new');
  });

  it('is taken for a local sheet, whose cells are not stored', () => {
    el.addSheet('Rows', { local: true, data: gridData({ '0:0': TEXT }) });
    el.replaceSheetData(el.getSheetId('Rows'), gridData({ '0:0': `${TEXT}y` }));
    expect(el.getSheetData('Rows').get('0:0')!.rawValue).toHaveLength(32_769);
    storable();
    expect(() => el.setSheetLocal('Rows', false)).toThrow(RangeError);
    expect(el.getSheetInfo()[1].local).toBe(true);
  });

  it('is refused from a co-editor, as a transaction that is not valid', () => {
    const tx = { id: 'other:1', sequenced: false, source: 'user' as const, applied: true, ops: [{ type: 'setCells' as const, sheet: el.getSheetId('Sheet1'), cells: [{ key: '0:0', value: TEXT }] }] };
    expect(() => el.applyRemote(tx)).toThrow('must be at most 32767 characters');
    expect(raw(el, '0:0')).toBe('5');
  });
});

describe('formats', () => {
  it.each([
    [{ indent: 99 }, 'indent'],
    [{ fontSize: 1000 }, 'fontSize'],
    [{ numberFormat: { type: 'custom', code: '[Nope' } }, 'numberFormat.code'],
    [{ numberFormat: { type: 'number', decimals: 30 } }, 'numberFormat.decimals'],
    [{ textColor: 'var(--brand)' }, 'textColor'],
    [{ borders: { top: { style: 'thin', color: 'url(x)' } } }, 'borders.top.color'],
    [{ borders: { top: { style: 'wavy' } } }, 'borders.top'],
    [{ textAlign: 'justify' }, 'textAlign'],
  ] as Array<[CellFormat, string]>)('%j is refused everywhere', (format, what) => {
    const before = el.getWorkbook();
    for (const [method, call] of [
      ['setCellFormat', () => el.setCellFormat('0:0', format)],
      ['setRangeFormat', () => el.setRangeFormat(range(0, 0, 1, 1), format)],
      ['formatSelection', () => el.formatSelection(format)],
      ['setData', () => el.setData(gridData({ '0:0': { rawValue: '1', format } }))],
    ] as Array<[string, () => void]>) {
      expect(call).toThrow(RangeError);
      expect(call).toThrow(method);
      expect(call).toThrow(what);
    }
    expect(el.getWorkbook()).toEqual(before);
  });

  it('are removed with undefined and null as before', () => {
    el.setCellFormat('0:0', { textColor: 'red', borders: { top: { style: 'thin' }, left: { style: 'thin' } } });
    el.setCellFormat('0:0', { textColor: undefined, borders: { top: null } });
    expect(el.getCellFormat('0:0')).toEqual({ borders: { left: { style: 'thin' } } });
    el.setRangeFormat(range(0, 0, 0, 0), { borders: null });
    expect(el.getCellFormat('0:0')).toBeUndefined();
    storable();
  });

  it('are refused for cells that are not on the sheet', () => {
    for (const key of ['20:0', '0:8', '-1:0', 'A1', '0', '1:2:3']) expect(() => el.setCellFormat(key, { bold: true })).toThrow(`setCellFormat: "${key}" is not a cell of the sheet`);
    expect(() => el.setRangeFormat(range(0, 0, 20, 0), { bold: true })).toThrow('setRangeFormat: the range is outside the grid');
    expect(() => el.setRangeFormat({ start: { row: 0, col: 0 }, end: { row: 0.5, col: 0 } }, { bold: true })).toThrow(RangeError);
    el.setRangeFormat({ start: { row: 1, col: 1 }, end: { row: 0, col: 0 } }, { bold: true });
    expect(el.getCellFormat('1:0')).toEqual({ bold: true });
    storable();
  });

  it('of lines around the selection are refused', () => {
    expect(() => el.setSelectionBorders('all', { style: 'thin', color: 'var(--x)' })).toThrow(RangeError);
    storable();
  });
});

describe('the rest of what is stored', () => {
  it.each([
    ['color', { condition: { type: 'cellValue', operator: 'greaterThan', value: 1 }, format: { textColor: 'var(--x)' } }],
    ['bar color', { condition: { type: 'dataBar', color: 'oklch(0.5 0.1 20)' } }],
    ['text', { condition: { type: 'text', operator: 'contains', text: 'x'.repeat(33_000) } }],
    ['id', { id: 'x'.repeat(200), condition: { type: 'duplicates' } }],
  ])('a conditional format is refused for its %s', (_what, rule) => {
    const input = { range: range(0, 0, 1, 1), ...rule } as ConditionalFormatRuleInput;
    expect(() => el.addConditionalFormat(input)).toThrow(RangeError);
    expect(() => el.setConditionalFormats([input])).toThrow(RangeError);
    const id = el.addConditionalFormat({ range: range(0, 0, 1, 1), condition: { type: 'duplicates' } });
    if (!('id' in rule)) expect(() => el.updateConditionalFormat(id, input)).toThrow(RangeError);
    storable();
  });

  it('a sheet has at most 1,000 conditional formats', async () => {
    const rule = (): ConditionalFormatRuleInput => ({ range: range(0, 0, 0, 0), condition: { type: 'duplicates' } });
    expect(() => el.setConditionalFormats(Array.from({ length: 1001 }, rule))).toThrow(RangeError);
    el.setConditionalFormats(Array.from({ length: 1000 }, rule));
    expect(() => el.addConditionalFormat(rule())).toThrow('addConditionalFormat: a sheet has at most 1000 conditional formats');
    expect(el.applyConditionalFormatPreset('duplicates')).toBeNull();
    await el.updateComplete;
    expect(said(el)).toBe('The sheet can’t have more conditional formats');
    storable();
  });

  it('ids, sizes, names and meta are refused when a workbook could not have them', () => {
    const big = { x: 'y'.repeat(70_000) };
    expect(() => el.addSheet('A', { id: 'a b' })).toThrow(RangeError);
    expect(() => el.addSheet('A', { meta: big })).toThrow(RangeError);
    expect(() => el.addSheet('A', { rows: 2_000_000 })).toThrow(RangeError);
    expect(() => el.addSheet('A', { cols: NaN })).toThrow(RangeError);
    expect(() => el.setSheetMeta('Sheet1', big)).toThrow(RangeError);
    expect(() => el.addSheet('A', { rows: 5, data: gridData({ '5:0': '1' }) })).toThrow('addSheet: "5:0" is not a cell of the sheet');
    expect(() => el.defineName('n'.repeat(300), '=1')).toThrow(RangeError);
    expect(() => el.insertRows(0, 1_048_570)).toThrow('insert rows: the sheet can\'t have more rows');
    expect(() => el.setFilter(range(0, 0, 1, 0), [{ col: 0, values: [TEXT] }])).toThrow(RangeError);
    expect(() => el.setData(new Map([['A1', { rawValue: '1', displayValue: '', type: 'text' }]]))).toThrow('setData: "A1" is not a cell of the sheet');
    storable();
  });

  it('the number of rows and columns stays one a sheet can have', async () => {
    el.rows = 5_000_000;
    el.cols = NaN;
    await el.updateComplete;
    expect([el.rows, el.cols]).toEqual([1_048_576, 1]);
    storable();
  });

  it('filters and conditional formats of a sheet made smaller, as far as they are on it', async () => {
    el.setData(gridData({ '0:0': 'a', '0:1': 'b', '1:0': '1', '1:1': '2', '5:0': 'c', '6:0': '3' }));
    el.addTable(range(5, 0, 6, 0), { name: 'T' });
    el.setFilter(range(5, 0, 6, 0));
    el.setFilter(range(0, 0, 3, 1));
    el.setColumnFilter(1, ['2']);
    const condition = { type: 'formula', formula: '=A1>0' } as const;
    el.addConditionalFormat({ range: range(0, 0, 9, 1), condition, format: { bold: true } });
    el.addConditionalFormat({ range: range(5, 0, 9, 1), condition, format: { bold: true } });
    Object.assign(el, { rows: 3, cols: 1 });
    await el.updateComplete;
    storable();
    const [sheet] = el.getWorkbook().sheets;
    expect(sheet.filter).toEqual({ range: range(0, 0, 2, 0), columns: [] });
    expect(sheet.tableFilters).toBeUndefined();
    expect(sheet.conditionalFormats!.map((rule) => rule.range)).toEqual([range(0, 0, 2, 0)]);
  });
});

describe('a new name that would make a formula too long', () => {
  const full = (ref: string) => {
    const times = Math.floor(8190 / (ref.length + 1));
    return `=${`${ref}+`.repeat(times)}1`;
  };
  const message = 'Nothing changed: a formula would get longer than 8,192 characters';

  it.each([
    ['renameSheet', full('Sheet1!A9'), () => el.renameSheet('Sheet1', 'Sheet number one')],
    ['removeTable', full('SUM(T[a])'), () => void el.removeTable(el.getTables()[0].id)],
    ['updateTable', full('SUM(T[a])'), () => void el.updateTable(el.getTables()[0].id, { name: 'Table_of_things' })],
  ])('is refused by %s', async (_method, formula, call) => {
    el.setData(gridData({ '0:0': 'x', '1:0': formula, '9:0': '1', '0:2': 'a', '1:2': '1' }));
    el.addTable(range(0, 2, 1, 2), { name: 'T' });
    const before = el.getWorkbook();
    expect(call).toThrow('a formula would get longer than 8192 characters');
    expect(el.getWorkbook()).toEqual(before);
    storable();
  });

  it('is refused to the user, who is told', async () => {
    el.setData(gridData({ '3:0': full('Sheet1!A9') }));
    el.defineName('n', '=1');
    el.addSheet('Two');
    await el.updateComplete;
    el.shadowRoot!.querySelector('y11n-sheet-tabs')!.dispatchEvent(new CustomEvent('sheet-rename', { detail: { id: 1, name: 'Sheet number one' } }));
    await el.updateComplete;
    expect(el.sheets).toEqual(['Sheet1', 'Two']);
    expect(said(el)).toBe(message);
    el.setData(gridData({ '3:0': '=Sheet1!A9' }));
    el.shadowRoot!.querySelector('y11n-sheet-tabs')!.dispatchEvent(new CustomEvent('sheet-rename', { detail: { id: 1, name: 'Other' } }));
    expect(el.sheets).toEqual(['Other', 'Two']);
    el.setData(gridData({ '3:0': `="${'x'.repeat(8187)}"&n` }));
    await el.openNameManager();
    await el.updateComplete;
    el.shadowRoot!.querySelector('y11n-name-manager')!.dispatchEvent(new CustomEvent('name-save', { detail: { name: 'longer', refersTo: '=1', previous: 'n' } }));
    expect(el.getNames().map((n) => n.name)).toEqual(['n']);
    storable();
  });
});

describe('a formula that moving references make longer than can be entered', () => {
  const FULL = `=${'A9+'.repeat(2730)}1`;
  const LONGER = `=${'A10+'.repeat(2730)}1`;

  it('is stored and computed, and undone', async () => {
    el.setData(gridData({ '0:1': `=${'A9+'.repeat(1000)}1`, '1:1': FULL, '8:0': '5' }));
    await go(el, 2, 0);
    expect(el.insertRowsAtSelection()).toBe(true);
    await el.updateComplete;
    expect([raw(el, '1:1'), el.getData().get('0:1')!.displayValue]).toEqual([LONGER, '5001']);
    storable();
    // What was stored can be put back into a grid as it is
    el.loadWorkbook(el.getWorkbook());
    el.setData(el.getData());
    el.setNames([{ name: 'n', refersTo: LONGER }]);
    expect(raw(el, '1:1')).toBe(LONGER);
    el.insertRows(2, 1000);
    storable();
    el.undo();
    expect(raw(el, '1:1')).toBe(LONGER);
    el.redo();
    storable();
  });

  it('and is refused when it is entered', async () => {
    await type(el, 0, 0, LONGER);
    expect(raw(el, '0:0')).toBe('5');
    expect(() => el.defineName('n', LONGER)).toThrow('more than 8192 characters');
    expect(() => el.fromCSV(LONGER)).toThrow('more than 8192 characters');
  });

  it('is entered again when a cut is pasted: that is refused, said, and undone', async () => {
    el.setData(gridData({ '0:0': LONGER, '9:0': '1' }));
    await go(el, 0, 0);
    await el.cut();
    await go(el, 1, 1);
    await el.paste();
    await el.updateComplete;
    expect(raw(el, '1:1')).toBe('');
    expect(said(el)).toContain('A formula has at most 8,192 characters');
    el.undo();
    expect(raw(el, '0:0')).toBe(LONGER);
    storable();
  });

  it('is never longer than is stored: the longest of the shortest references', () => {
    // Two rows become two of seven digits
    const formula = `=${Array(2048).fill('1:1').join(' ')}`;
    expect(formula).toHaveLength(8192);
    el.setData(gridData({ '0:1': formula }));
    const last = { type: 'structure', sheet: 's', axis: 'row', kind: 'insert', index: 0, count: 1_048_575 } as const;
    const moved = adjustFormulaForStructureChange(formula, last);
    expect(moved.slice(0, 17)).toBe('=1048576:1048576 ');
    expect(moved).toHaveLength(DEFAULT_WORKBOOK_LIMITS.formulaLength);
    // Only code can store one that would be: it shows an error rather than being lost with the workbook
    expect(adjustFormulaForStructureChange(`=${'A9+'.repeat(10_000)}1`, { ...last, index: 3, count: 100 })).toBe('=#REF!');
  });

  it('is the same for everyone when others change what it uses: with a name it would be too long for, it keeps the old one', async () => {
    const formula = `=${'SUM(T[a])+'.repeat(819)}1`;
    const other = await mount({});
    el.setData(gridData({ '0:0': 'a', '1:0': '1', '0:2': formula, '1:2': '=SUM(T[a])' }));
    el.addTable(range(0, 0, 1, 0), { name: 'T' });
    const before = el.getWorkbook();
    other.loadWorkbook(before);
    const id = before.sheets[0].id;
    const ops: Operation[] = [
      { type: 'renameTable', sheet: id, table: el.getTables()[0].id, from: 'T', to: 'Table_of_things' },
      { type: 'structure', sheet: id, axis: 'row', kind: 'insert', index: 0, count: 200 },
      { type: 'sort', sheet: id, range: range(200, 2, 201, 2), keys: [{ col: 2, direction: 'ascending' }], hasHeader: false, targets: [200, 201], order: [201, 200] },
      { type: 'renameSheet', sheet: id, name: 'Other' },
    ];
    const tx = { id: 'them:1', sequenced: true, source: 'user' as const, applied: false, ops };
    for (const grid of [el, other]) grid.applyRemote(parseOperations(JSON.parse(JSON.stringify(tx))));
    expect(raw(el, '201:2')).toBe(formula);
    expect(raw(el, '200:2')).toBe('=SUM(Table_of_things[a])');
    expect(other.getWorkbook()).toEqual(el.getWorkbook());
    expect(applyOperations(before, [tx])).toEqual(el.getWorkbook());
    storable();
  });
});

describe('texts of dialogs that are too long', () => {
  type Case = [name: string, dialog: string, open: () => unknown, field: string, max: number, prepare?: (root: ShadowRoot) => Promise<void>];
  const settle = async (root: ShadowRoot) => {
    await (root.host as LitElement).updateComplete;
    await el.updateComplete;
  };
  const enter = async (root: ShadowRoot, id: string, value: string) => {
    const field = root.querySelector<HTMLInputElement>(`#${id}`)!;
    field.value = value;
    for (const type of ['input', 'change']) field.dispatchEvent(new Event(type, { bubbles: true }));
    await settle(root);
  };
  const click = async (root: ShadowRoot, id: string) => {
    root.querySelector<HTMLElement>(`#${id}`)!.click();
    await settle(root);
  };

  it.each<Case>([
    ['a table', 'y11n-table-dialog', () => el.openTableDialog(), 'table-name', 0],
    ['a pivot table', 'y11n-pivot-dialog', () => el.openPivotDialog(), 'pivot-name', 255, async (root) => {
      await enter(root, 'use-0', 'rows');
      await enter(root, 'use-1', 'values');
    }],
    ['a chart', 'y11n-chart-dialog', () => el.openChartDialog(), 'chart-title', 255],
    ['the description of a chart', 'y11n-chart-dialog', () => el.openChartDialog(), 'chart-alt', 2000],
    ['an axis', 'y11n-chart-dialog', () => el.openChartDialog(), 'chart-value-title', 255, (root) => click(root, 'chart-axes')],
    ['a series', 'y11n-chart-dialog', () => el.openChartDialog(), 'chart-series-0-name', 255, (root) => click(root, 'chart-series')],
    ['a slicer', 'y11n-slicer-dialog', () => el.openSlicerDialog((el.addTable(range(0, 0, 2, 1), { name: 'T' }), el.addSlicer({ table: 'T', field: 'a' }))), 'slicer-title', 255],
    ['an input message', 'y11n-validation-dialog', () => el.openValidationDialog(), 'validation-prompt-title', 255, (root) => click(root, 'validation-tab-prompt')],
    ['an error message', 'y11n-validation-dialog', () => el.openValidationDialog(), 'validation-error-text', 2000, (root) => click(root, 'validation-tab-error')],
    ['the comment of a scenario', 'y11n-scenario-dialog', () => el.openScenarioManager(), 'scenario-comment', 2000, async (root) => {
      await click(root, 'scenario-add');
      await enter(root, 'scenario-name', 'Best');
    }],
    ['a comment', 'y11n-comment-card', () => el.openComments(), 'comment-text', 32_767],
  ])('%s: said at the field, and nothing is stored', async (_name, dialog, open, field, max, prepare) => {
    el.setData(gridData({ '0:0': 'a', '0:1': 'b', '1:0': 'x', '1:1': '1', '2:0': 'y', '2:1': '2' }));
    await go(el, 0, 0, 2, 1);
    void open();
    await vi.waitFor(() => expect(el.shadowRoot!.querySelector(dialog)?.shadowRoot?.querySelector('input, textarea, button')).toBeTruthy());
    const root = el.shadowRoot!.querySelector(dialog)!.shadowRoot!;
    await settle(root);
    await prepare?.(root);
    await enter(root, field, 'x'.repeat(Math.max(max, 255) + 1));
    const before = el.getWorkbook();
    (root.querySelector<HTMLElement>('button[type=submit]') ?? root.querySelector<HTMLElement>('button.primary'))!.click();
    await settle(root);
    const input = root.querySelector(`#${field}`)!;
    expect(input.getAttribute('aria-invalid')).toBe('true');
    expect(root.activeElement).toBe(input);
    if (max > 0) expect(root.textContent!.replace(/,/g, '')).toContain(`at most ${max} characters`);
    expect(el.getWorkbook()).toEqual(before);
  });
});

describe('a command that writes an object a workbook can’t have', () => {
  const chart = (title: string) => ({ id: 'c', type: 'column', source: '=A1:B2', seriesIn: 'auto', headers: 'auto', legend: 'auto', dataLabels: false, title, anchor: { row: 0, col: 0, dx: 0, dy: 0, width: 200, height: 200 } });
  const run = (op: object, source: string) => (el as unknown as { _runCommand(run: object): boolean })._runCommand({ command: { sheet: el.getSheetId('Sheet1'), plan: () => [{ sheet: el.getSheetId('Sheet1'), ...op }] }, source });

  it.each([
    [{ type: 'setObject', list: 'charts', object: chart('x'.repeat(256)) }, 'charts.title must be at most 255 characters'],
    [{ type: 'setObject', list: 'comments', object: { id: 'c', cell: { row: 5000, col: 0 }, author: { name: 'A' }, text: 'Hm', at: '2026-01-05T14:30:00Z' } }, 'comments.cell must be a cell of the sheet'],
    [{ type: 'setTable', table: { id: 't', name: 'A1', range: range(0, 0, 2, 1), totalsRow: false } }, 'tables.name is not a valid name'],
  ])('is not made, whatever its feature forgot (%#)', async (op, wrong) => {
    const before = el.getWorkbook();
    expect(run(op, 'user')).toBe(false);
    await el.updateComplete;
    expect(said(el)).toBe('Nothing changed, as it couldn’t be saved with the workbook');
    expect(() => run(op, 'programmatic')).toThrow(wrong);
    expect(el.getWorkbook()).toEqual(before);
  });

  it('is made when it can', () => {
    expect(run({ type: 'setObject', list: 'charts', object: chart('Sales') }, 'user')).toBe(true);
    storable();
  });
});

it('what the paste event brings is checked like a clipboard that can be read', async () => {
  const denied = async () => Promise.reject(new Error('NotAllowedError'));
  Object.defineProperty(navigator, 'clipboard', { configurable: true, value: { read: denied, readText: denied } });
  const html = `<table><tr><td style="color: oklch(0.627955 0.257683 29.2339)">a</td><td style="color: var(--x)">b</td><td>${'x'.repeat(32_768)}</td></tr></table>`;
  await go(el, 3, 0);
  await press(el, 'v', { ctrlKey: true });
  const clipboardData = { getData: (type: string) => (type === 'text/html' ? html : '') };
  el.shadowRoot!.querySelector('.ls-grid')!.dispatchEvent(Object.assign(new Event('paste', { bubbles: true }), { clipboardData }));
  await vi.waitFor(() => expect(raw(el, '3:0')).toBe('a'));
  await el.updateComplete;
  expect([el.getCellFormat('3:0'), el.getCellFormat('3:1'), raw(el, '3:2')]).toEqual([{ textColor: '#ff0000' }, undefined, '']);
  expect(said(el)).toContain('A cell holds at most 32,767 characters');
  storable();
});

it('colors of other color spaces are pasted as sRGB, and those of a page are left out', async () => {
  const cell = (style: string) => `<td style="${style}">x</td>`;
  const html = `<table><tr>${cell('color: oklch(0.627955 0.257683 29.2339); background-color: lab(100 0 0)')}${cell('color: var(--brand); font-weight: bold')}${cell('border: 1px solid color-mix(in srgb, red, blue)')}</tr></table>`;
  Object.defineProperty(navigator, 'clipboard', {
    configurable: true,
    value: { readText: async () => 'x\tx\tx', read: async () => [{ types: ['text/html'], getType: async () => ({ text: async () => html }) }] },
  });
  await go(el, 3, 0);
  await el.paste();
  expect(el.getCellFormat('3:0')).toEqual({ textColor: '#ff0000', backgroundColor: '#ffffff' });
  expect(el.getCellFormat('3:1')).toEqual({ bold: true });
  expect(el.getCellFormat('3:2')?.borders?.top).toEqual({ style: 'thin' });
  storable();
});
