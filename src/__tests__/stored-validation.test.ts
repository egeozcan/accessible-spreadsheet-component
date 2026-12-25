// @vitest-environment jsdom
/** Validation stored in the workbook, in the grid: entering, pasting, lists, messages, invalid cells, the dialog, undo. */
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import type { LitElement } from 'lit';
import '../components/y11n-toolbar.js';
import type { Y11nToolbar } from '../components/y11n-toolbar.js';
import '../y11n-spreadsheet.js';
import type { Y11nSpreadsheet } from '../y11n-spreadsheet.js';
import { HeadlessWorkbook } from '../engine/headless.js';
import type { BeforeValidationChangeDetail, ObjectsChangeDetail, SheetValidation, ValidationErrorDetail } from '../types.js';
import { cellEl, go, mount, openDialog, press, range, raw, said, shown, status, thereAndBack, type } from './object-helpers.js';

let el: Y11nSpreadsheet;
beforeEach(() => {
  document.body.innerHTML = '';
});
afterEach(() => {
  Reflect.deleteProperty(navigator, 'clipboard');
  vi.restoreAllMocks();
});

/** A clipboard that gives back what was written, or `text`. */
function clipboard(text?: string): void {
  let held = text ?? '';
  Object.defineProperty(navigator, 'clipboard', {
    configurable: true,
    value: {
      readText: async () => held,
      read: async () => Promise.reject(new Error('no read()')),
      writeText: async (t: string) => void (held = t),
    },
  });
}

const q = <T extends HTMLElement = HTMLElement>(selector: string) => el.shadowRoot!.querySelector<T>(selector);
const editor = () => q<HTMLInputElement>('#editor')!;
const editing = () => (el as unknown as { _isEditing: boolean })._isEditing;
const active = () => (el as unknown as { _selection: { activeCell: { row: number; col: number } } })._selection.activeCell;
const inside = <T extends HTMLElement>(dialog: LitElement, selector: string) => dialog.shadowRoot!.querySelector(selector) as T;
const settle = async () => {
  await new Promise((r) => setTimeout(r));
  await el.updateComplete;
};
const message = () => q('.ls-input-message')?.textContent!.replace(/\s+/g, ' ').trim();
let remote = 0;
/** Write a cell from outside: nothing of it is in the undo history. */
function put(key: string, value: string): void {
  el.applyRemote({ id: `other:${++remote}`, sequenced: true, source: 'user', applied: true, ops: [{ type: 'setCells', sheet: el.getSheetId('Sheet1'), cells: [{ key, value }] }] });
}
const A = range(0, 0, 9, 0);
const whole = (error?: SheetValidation['error']) => ({ ranges: [A], type: 'whole' as const, formula1: '=1', formula2: '=10', ...(error ? { error } : {}) });

describe('entering values', () => {
  beforeEach(async () => {
    el = await mount({ '0:0': '5', '0:2': 'Pen', '1:2': 'Ink' });
  });

  it('refuses what a rule stops, with the editor open and the message beside it', async () => {
    el.addValidation(whole());
    const errors: ValidationErrorDetail[] = [];
    el.addEventListener('validation-error', (e) => errors.push((e as CustomEvent).detail));
    await type(el, 0, 0, '12');
    expect([editing(), raw(el, '0:0'), editor().getAttribute('aria-invalid')]).toEqual([true, '5', 'true']);
    expect(q('#editor-error')!.textContent).toBe('Enter a whole number between 1 and 10');
    expect(errors).toEqual([{ errors: [{ cellId: '0:0', value: '12', message: 'Enter a whole number between 1 and 10' }], operation: 'edit' }]);
    await type(el, 0, 0, '7');
    expect([editing(), raw(el, '0:0')]).toEqual([false, '7']);
  });

  it('says the title and text of the rule', async () => {
    el.addValidation(whole({ style: 'stop', title: 'Rating', text: 'From 1 to 10' }));
    await type(el, 0, 0, '12');
    expect(q('#editor-error')!.textContent).toBe('Rating: From 1 to 10');
  });

  it('judges a formula by its result, and a rule about its own cell by what is typed', async () => {
    el.addValidation(whole());
    await type(el, 0, 0, '=2*4');
    expect(shown(el, '0:0')).toBe('8');
    await type(el, 0, 0, '=2*40');
    expect(editing()).toBe(true);
    await press(el, 'Escape');
    el.addValidation({ ranges: [A], type: 'custom', formula1: '=COUNTIF($A$1:$A$10,A1)=1' });
    await type(el, 1, 0, '8');
    expect([editing(), raw(el, '1:0')]).toEqual([true, '']);
    await type(el, 1, 0, '9');
    expect(raw(el, '1:0')).toBe('9');
  });

  it('asks about a value a rule warns of, with the text kept', async () => {
    el.addValidation(whole({ style: 'warning', title: 'Unusual', text: 'Mostly 1 to 10' }));
    await type(el, 0, 0, '12');
    let dialog = await openDialog(el, 'y11n-input-warning');
    expect(inside(dialog, '[role="alertdialog"]').getAttribute('aria-modal')).toBe('true');
    expect(inside(dialog, 'h2').textContent).toBe('Unusual');
    expect(inside(dialog, '#dialog-text').textContent!.replace(/\s+/g, ' ').trim()).toBe('You entered 12 in A1. Mostly 1 to 10');
    expect(dialog.shadowRoot!.activeElement!.id).toBe('input-edit');
    expect(raw(el, '0:0')).toBe('5');

    // Edit: the text as it was
    inside(dialog, '#input-edit').click();
    await settle();
    expect([q('y11n-input-warning'), editing(), editor().value]).toEqual([null, true, '12']);
    expect(el.shadowRoot!.activeElement).toBe(editor());

    // Cancel, also with Escape: the cell as it was
    editor().dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true, composed: true }));
    dialog = await openDialog(el, 'y11n-input-warning');
    inside(dialog, '[role="alertdialog"]').dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true, composed: true }));
    await settle();
    expect([q('y11n-input-warning'), editing(), raw(el, '0:0'), active()]).toEqual([null, false, '5', { row: 0, col: 0 }]);
    expect(el.shadowRoot!.activeElement).toBe(cellEl(el, '0:0'));

    // Keep: written, and on to the next cell as Enter does
    await type(el, 0, 0, '12');
    dialog = await openDialog(el, 'y11n-input-warning');
    inside(dialog, '#input-keep').click();
    await settle();
    expect([editing(), raw(el, '0:0'), active()]).toEqual([false, '12', { row: 1, col: 0 }]);
    expect(el.shadowRoot!.activeElement).toBe(cellEl(el, '1:0'));
    expect(cellEl(el, '0:0').getAttribute('aria-invalid')).toBe('true');
    el.undo();
    expect(raw(el, '0:0')).toBe('5');
  });

  it('goes back to the formula bar when rows of a co-editor move the cell a question is about, to the grid when its row goes', async () => {
    el.addValidation(whole({ style: 'warning' }));
    const rows = (kind: 'insert' | 'delete', index: number) =>
      el.applyRemote({ id: `other:${++remote}`, sequenced: true, source: 'user', applied: true, ops: [{ type: 'structure', sheet: el.getSheetId('Sheet1'), axis: 'row', kind, index, count: 1 }] });
    const bar = q('y11n-formula-bar')!;
    const field = bar.shadowRoot!.querySelector<HTMLTextAreaElement>('.formula-input')!;
    const ask = async () => {
      field.focus();
      field.value = '99';
      field.dispatchEvent(new Event('input', { bubbles: true, composed: true }));
      field.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true, composed: true, cancelable: true }));
      await openDialog(el, 'y11n-input-warning');
    };
    await go(el, 1, 0);
    await ask();
    rows('insert', 0);
    await settle();
    expect([q('y11n-input-warning'), active(), field.value, el.shadowRoot!.activeElement]).toEqual([null, { row: 2, col: 0 }, '99', bar]);
    await ask();
    rows('delete', 2);
    await settle();
    expect([q('y11n-input-warning'), field.value, el.shadowRoot!.activeElement]).toEqual([null, '', cellEl(el, '2:0')]);
  });

  it('keeps a value of a rule that warns when the focus goes elsewhere, and says so', async () => {
    el.addValidation(whole({ style: 'warning' }));
    await go(el, 0, 0);
    await press(el, 'F2');
    editor().value = '12';
    editor().dispatchEvent(new Event('input', { bubbles: true }));
    editor().dispatchEvent(new FocusEvent('blur'));
    await settle();
    expect([raw(el, '0:0'), said(el), q('y11n-input-warning')]).toEqual(['12', 'Kept, but not valid: Enter a whole number between 1 and 10', null]);
  });

  it('keeps a value a rule only informs of, with the message until the next move', async () => {
    el.addValidation(whole({ style: 'information', text: 'Mostly 1 to 10' }));
    cellEl(el, '0:0').focus();
    await type(el, 0, 0, '12');
    expect([raw(el, '0:0'), said(el)]).toEqual(['12', 'Kept, but not valid: Mostly 1 to 10']);
    await settle();
    expect(message()).toBe('A1: Mostly 1 to 10');
    await press(el, 'ArrowDown');
    expect(message()).toBeUndefined();
  });

  it('asks the host first and last, and lets clearing through', async () => {
    el.validationRules = [{ sheet: el.getSheetId('Sheet1'), range: range(0, 0, 0, 0), type: 'number', min: 3 }];
    el.addValidation(whole({ style: 'information' }));
    const asked: string[] = [];
    el.validateCell = (_id, value) => (asked.push(value), value === '99' ? 'Never' : null);
    await type(el, 0, 0, '2');
    expect(q('#editor-error')!.textContent).toBe('Enter a number of at least 3');
    expect(asked).toEqual([]);
    // A refusal wins over a rule that would keep it
    await type(el, 0, 0, '99');
    expect(q('#editor-error')!.textContent).toBe('Never');
    await press(el, 'Escape');
    await go(el, 0, 0);
    await press(el, 'Delete');
    expect(raw(el, '0:0')).toBe('');
  });

  it('checks the formula bar: refuses, or asks and goes on there', async () => {
    const id = el.addValidation(whole());
    await go(el, 0, 0);
    const bar = q('y11n-formula-bar') as LitElement;
    const input = bar.shadowRoot!.querySelector<HTMLInputElement>('.formula-input')!;
    const enter = async (text: string) => {
      input.focus();
      input.value = text;
      input.dispatchEvent(new Event('input', { bubbles: true }));
      input.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true, composed: true }));
      await settle();
    };
    await enter('12');
    expect([raw(el, '0:0'), said(el)]).toEqual(['5', 'Invalid value: Enter a whole number between 1 and 10']);
    el.updateValidation(id, { error: { style: 'warning' } });
    await enter('12');
    let dialog = await openDialog(el, 'y11n-input-warning');
    inside(dialog, '#input-edit').click();
    await settle();
    expect([bar.shadowRoot!.activeElement, input.value, raw(el, '0:0')]).toEqual([input, '12', '5']);
    input.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true, composed: true }));
    dialog = await openDialog(el, 'y11n-input-warning');
    inside(dialog, '#input-keep').click();
    await settle();
    expect(raw(el, '0:0')).toBe('12');
  });

  it('fills the selection with Ctrl+Enter only where it may', async () => {
    el.addValidation({ ...whole(), ranges: [range(1, 0, 1, 0)] });
    await go(el, 0, 0, 2, 0);
    await press(el, 'F2');
    editor().value = '40';
    editor().dispatchEvent(new Event('input', { bubbles: true }));
    editor().dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', ctrlKey: true, bubbles: true, composed: true }));
    await settle();
    expect([raw(el, '0:0'), raw(el, '1:0'), raw(el, '2:0')]).toEqual(['40', '', '40']);
  });
});

describe('pasting and filling', () => {
  beforeEach(async () => {
    el = await mount({ '0:0': '5' });
  });

  it('leaves out what a rule stops and counts it', async () => {
    el.addValidation(whole());
    clipboard('3\n40\n50\n=1+1');
    await go(el, 0, 0);
    await el.paste();
    await el.updateComplete;
    expect(['0:0', '1:0', '2:0', '3:0'].map((k) => raw(el, k))).toEqual(['3', '', '', '=1+1']);
    expect(said(el)).toBe('2 values were rejected: Enter a whole number between 1 and 10');
  });

  it('keeps and counts what a rule warns or informs of', async () => {
    el.addValidation(whole({ style: 'warning' }));
    clipboard('3\n40\n50');
    await go(el, 0, 0);
    await el.paste({ mode: 'values' });
    await el.updateComplete;
    expect(raw(el, '2:0')).toBe('50');
    expect(said(el)).toBe('2 values kept that are not valid: Enter a whole number between 1 and 10');
    expect(q('y11n-input-warning')).toBeNull();
  });

  it('checks a paste as a whole', async () => {
    el.addValidation({ ranges: [A], type: 'custom', formula1: '=COUNTIF($A$1:$A$10,A1)=1' });
    clipboard('5\n6\n7');
    await go(el, 1, 0);
    await el.paste();
    await el.updateComplete;
    // 5 is in A1 already
    expect(['1:0', '2:0', '3:0'].map((k) => raw(el, k))).toEqual(['', '6', '7']);
  });

  it('checks a fill', async () => {
    el.addValidation({ ...whole(), ranges: [range(1, 0, 9, 0)] });
    await el.updateComplete;
    put('0:0', '11');
    await go(el, 0, 0, 2, 0);
    await press(el, 'd', { ctrlKey: true, code: 'KeyD' });
    expect([raw(el, '1:0'), said(el)]).toEqual(['', '2 values were rejected: Enter a whole number between 1 and 10']);
  });

  it('takes rules along with copied cells, in the same undo step', async () => {
    clipboard();
    const id = el.addValidation({ ranges: [range(0, 0, 0, 0)], type: 'custom', formula1: '=A1<10' });
    const before = el.getWorkbook();
    await go(el, 0, 0);
    await el.copy();
    await go(el, 2, 3);
    await el.paste();
    await el.updateComplete;
    expect(el.getValidations()).toEqual([{ id, ranges: [range(0, 0, 0, 0), range(2, 3, 2, 3)], type: 'custom', formula1: '=A1<10' }]);
    expect(raw(el, '2:3')).toBe('5');
    await type(el, 2, 3, '20');
    expect(editing()).toBe(true);
    await press(el, 'Escape');
    el.undo();
    expect(el.getWorkbook()).toEqual(before);
    el.redo();
    expect([raw(el, '2:3'), el.getValidations()[0].ranges.length]).toEqual(['5', 2]);
  });

  it('pastes only the rules, on another sheet as a rule of its own, and takes them away where there are none', async () => {
    clipboard();
    el.addValidation({ ranges: [range(0, 0, 0, 0)], type: 'custom', formula1: '=A1<10' });
    await go(el, 0, 0, 1, 0);
    await el.copy();
    el.addSheet('Other');
    el.addValidation({ sheet: 'Other', ranges: [range(4, 1, 6, 1)], type: 'whole', formula1: '=1', formula2: '=2' });
    el.activeSheet = 'Other';
    await go(el, 3, 1);
    await el.paste({ mode: 'validation' });
    await el.updateComplete;
    expect(el.getValidations('Other').map(({ id: _id, ...rule }) => rule)).toEqual(
      expect.arrayContaining([
        { ranges: [range(3, 1, 3, 1)], type: 'custom', formula1: '=B4<10' },
        { ranges: [range(5, 1, 6, 1)], type: 'whole', formula1: '=1', formula2: '=2' },
      ])
    );
    expect([raw(el, '3:1'), said(el)]).toEqual(['', 'Pasted data validation']);
  });

  it('says when there is no rule to paste', async () => {
    clipboard('text');
    await go(el, 0, 0);
    await el.paste({ mode: 'validation' });
    await el.updateComplete;
    expect(said(el)).toBe('The copied cells have no data validation to paste');
  });
});

describe('lists in cells', () => {
  const open = async () => {
    await press(el, 'ArrowDown', { altKey: true });
    return q<HTMLSelectElement>('#validation-choices');
  };
  const pick = async (label: string) => {
    const select = q<HTMLSelectElement>('#validation-choices')!;
    select.value = label;
    select.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true, composed: true }));
    await el.updateComplete;
  };
  const labels = () => [...q<HTMLSelectElement>('#validation-choices')!.options].map((o) => o.value);

  beforeEach(async () => {
    el = await mount({ '0:4': 'Pen', '1:4': 'Ink', '3:4': { rawValue: '0.1', format: { numberFormat: { type: 'percent', decimals: 0 } } }, '4:4': '00123' });
  });

  it('offers the values of a rule, stored as what they stand for', async () => {
    el.addValidation({ ranges: [A], type: 'list', values: ['Open', '10%', '2026-01-05'] });
    await go(el, 0, 0);
    expect(cellEl(el, '0:0').getAttribute('aria-haspopup')).toBe('dialog');
    expect(status(el)).toContain('Alt+Down to choose a value');
    await open();
    expect(labels()).toEqual(['Open', '10%', '2026-01-05']);
    await pick('10%');
    expect([raw(el, '0:0'), shown(el, '0:0')]).toEqual(['0.1', '10%']);
    expect(cellEl(el, '0:0').getAttribute('aria-invalid')).toBeNull();
    // Typed, it is the same value
    await type(el, 1, 0, '2026-01-05');
    expect(shown(el, '1:0')).toBe('2026-01-05');
    await type(el, 2, 0, 'Shut');
    expect(q('#editor-error')!.textContent).toBe('Choose one of: Open, 10%, 2026-01-05');
  });

  it('offers cells, a name, or cells of another sheet, as they are shown', async () => {
    const id = el.addValidation({ ranges: [A], type: 'list', formula1: '=$E$1:$E$5' });
    await go(el, 0, 0);
    await open();
    expect(labels()).toEqual(['Pen', 'Ink', '10%', '123']);
    await pick('10%');
    expect(shown(el, '0:0')).toBe('10%');
    el.defineName('Things', '=Sheet1!$E$1:$E$2');
    el.updateValidation(id, { formula1: '=Things' });
    await go(el, 1, 0);
    await open();
    expect(labels()).toEqual(['Pen', 'Ink']);
    await pick('Ink');
    expect(raw(el, '1:0')).toBe('Ink');
    el.addSheet('Lists', { data: new Map([['0:0', { rawValue: 'Red', displayValue: '', type: 'text' }]]) });
    el.updateValidation(id, { formula1: '=Lists!$A$1:$A$3' });
    await go(el, 2, 0);
    await open();
    expect(labels()).toEqual(['Red']);
  });

  it('offers a list that depends on another cell, and says when there is none', async () => {
    put('0:0', 'E1:E2');
    el.addValidation({ ranges: [range(0, 1, 5, 1)], type: 'list', formula1: '=INDIRECT(A1)' });
    await go(el, 0, 1);
    await open();
    expect(labels()).toEqual(['Pen', 'Ink']);
    await pick('Pen');
    await go(el, 1, 1);
    expect(await open()).toBeNull();
    expect(said(el)).toBe('The list for this cell has no values');
  });

  it('offers none in the cell when the rule says so, or the cell is locked', async () => {
    const id = el.addValidation({ ranges: [A], type: 'list', values: ['a'], dropdown: false });
    await go(el, 0, 0);
    expect([cellEl(el, '0:0').getAttribute('aria-haspopup'), await open()]).toEqual([null, null]);
    el.updateValidation(id, { dropdown: undefined });
    await el.updateComplete;
    expect(q('.ls-choice-button')).not.toBeNull();
    el.setSheetProtection('Sheet1', {});
    await el.updateComplete;
    expect(q('.ls-choice-button')).toBeNull();
  });

  it('shows and reads choices in the reader’s locale', async () => {
    el.locale = 'tr-TR';
    el.addValidation({ ranges: [A], type: 'list', values: ['1.5', '10%', '2026-01-05'] });
    await go(el, 0, 0);
    await open();
    expect(labels()).toEqual(['1,5', '%10', '05.01.2026']);
    await pick('05.01.2026');
    expect(raw(el, '0:0')).toBe('46027');
    await type(el, 1, 0, '1,5');
    expect(raw(el, '1:0')).toBe('1.5');
  });
});

describe('messages and invalid cells', () => {
  beforeEach(async () => {
    el = await mount({ '0:0': '5', '1:0': '50', '3:0': '60', '4:0': '=SEQUENCE(2,1,9,9)' });
  });

  it('shows the input message beside the active cell, says it, and closes it with Escape', async () => {
    el.addValidation({ ...whole(), prompt: { title: 'Rating', text: 'From 1 to 10' } });
    cellEl(el, '0:0').focus();
    await go(el, 0, 0);
    expect(message()).toBe('RatingFrom 1 to 10');
    expect(status(el)).toBe('A1: 5, Rating: From 1 to 10');
    await press(el, 'Escape');
    expect([message(), active()]).toEqual([undefined, { row: 0, col: 0 }]);
    await go(el, 1, 0);
    expect(message()).toBe('RatingFrom 1 to 10');
    // As data, never as markup
    el.updateValidation(el.getValidations()[0].id, { prompt: { text: '<b>x</b>' } });
    await el.updateComplete;
    expect([q('.ls-input-message b'), message()]).toEqual([null, '<b>x</b>']);
  });

  it('marks cells whose value breaks the rule, spilled ones too, and goes through them', async () => {
    el.addValidation(whole());
    await el.updateComplete;
    const cell = cellEl(el, '1:0');
    expect([cell.getAttribute('aria-invalid'), cell.querySelector('.ls-object-label')!.textContent]).toEqual(['true', ', not valid: Enter a whole number between 1 and 10']);
    expect(cell.querySelector('.ls-invalid-mark')!.getAttribute('aria-hidden')).toBe('true');
    expect(cellEl(el, '0:0').getAttribute('aria-invalid')).toBeNull();
    expect(el.getInvalidCells().map(({ cell: { row, col } }) => `${row}:${col}`)).toEqual(['1:0', '3:0', '5:0']);
    await go(el, 0, 0);
    expect(el.openDataMenu()).toBe(true);
    const menu = await openDialog(el, 'y11n-menu');
    expect(menu.shadowRoot!.textContent).toContain('Next invalid cell (3)');
    menu.dispatchEvent(new CustomEvent('menu-select', { detail: { id: 'next-invalid' } }));
    await settle();
    expect([active(), said(el)]).toEqual([{ row: 1, col: 0 }, 'Invalid cell 1 of 3']);
    expect(status(el)).toContain('not valid: Enter a whole number');
    for (const row of [3, 5, 1]) {
      expect(el.goToInvalidCell()).toBe(true);
      expect(active().row).toBe(row);
    }
    put('1:0', '5');
    await el.updateComplete;
    expect(cellEl(el, '1:0').getAttribute('aria-invalid')).toBeNull();
    el.clearValidation(A);
    expect([el.getInvalidCells(), el.goToInvalidCell()]).toEqual([[], false]);
    await el.updateComplete;
    expect(said(el)).toBe('No invalid cells on this sheet');
  });

  it('leaves out what is stored under a merged cell, as a workbook without a grid does', async () => {
    el.addValidation(whole());
    // A co-editor's merge can come over cells with values
    const sheet = el.getWorkbook().sheets[0].id;
    el.applyRemote({ id: 'b:1', ops: [{ type: 'setObject', sheet, list: 'merges', object: { id: 'mg', range: range(3, 0, 5, 0) } }], sequenced: false, source: 'user', applied: true });
    const headless = HeadlessWorkbook.load(el.getWorkbook());
    const refs = () => el.getInvalidCells().map(({ cell: { row, col } }) => `${row}:${col}`);
    expect(refs()).toEqual(['1:0', '3:0']);
    expect(headless.validate().map((c) => c.cell.key)).toEqual(refs());
    el.hideRows(3, 1);
    expect(refs()).toEqual(['1:0', '3:0']);
  });

  it('follows what a rule refers to', async () => {
    el.addValidation({ ranges: [A], type: 'whole', operator: 'lessThan', formula1: '=$C$1' });
    put('0:2', '100');
    await el.updateComplete;
    expect(el.getInvalidCells()).toEqual([]);
    put('0:2', '55');
    await el.updateComplete;
    expect(cellEl(el, '3:0').getAttribute('aria-invalid')).toBe('true');
    expect(el.getInvalidCells().map((c) => c.message)).toEqual(['Enter a whole number less than 55']);
  });

  it('reads what the cells are compared with once for all of them, and again after a change', async () => {
    const read = new Set<unknown>();
    el.registerFunction('ONCEIN', (_ctx, values, value) => {
      read.add(values);
      return (values as { values: unknown[] }).values.filter((v) => v === value).length === 1;
    }, { args: ['array', 'value'] });
    el.addValidation({ ranges: [A], type: 'custom', formula1: '=ONCEIN($A$1:$A$10,A1)' });
    const invalid = () => el.getInvalidCells().map(({ cell: { row } }) => row);
    put('7:0', '50');
    await el.updateComplete;
    // The cells that are drawn, all of them, and conditional formats like it
    el.setConditionalFormats([{ range: A, condition: { type: 'formula', formula: '=ONCEIN($A$1:$A$10,A1)' }, format: { bold: true } }]);
    read.clear();
    put('2:0', '5');
    await el.updateComplete;
    expect(invalid()).toEqual([0, 1, 2, 7]);
    expect(read.size).toBe(1);
    put('2:0', '6');
    await el.updateComplete;
    expect(invalid()).toEqual([1, 7]);
    expect(read.size).toBe(2);
  });

  it('gives the marks of all cells together no more than the budget', async () => {
    let now = 1e12;
    vi.spyOn(Date, 'now').mockImplementation(() => now);
    let calls = 0;
    el.registerFunction('SLOW', () => {
      now += 40;
      calls++;
      return true;
    });
    el.calcBudget = 100;
    el.addValidation({ ranges: [A], type: 'custom', formula1: '=SLOW()' });
    await el.updateComplete;
    expect(calls).toBeLessThanOrEqual(3);
    expect(() => el.getInvalidCells()).toThrow('take too long');
  });

  it('describes the rule of a cell', async () => {
    el.addValidation({ ...whole(), prompt: { text: 'Stars' } });
    expect(el.describeCell({ row: 1, col: 0 })).toContain('validation: Enter a whole number between 1 and 10, input message: Stars, not valid: Enter a whole number between 1 and 10');
  });
});

describe('the dialog', () => {
  beforeEach(async () => {
    el = await mount({ '0:0': '5', '1:0': '50' });
  });

  const open = async () => {
    expect(await el.openValidationDialog()).toBe(true);
    return openDialog(el, 'y11n-validation-dialog');
  };
  const done = async (dialog: LitElement) => {
    await settle();
    await dialog.updateComplete;
  };
  async function choose(dialog: LitElement, id: string, value: string): Promise<void> {
    const field = inside<HTMLInputElement>(dialog, `#${id}`);
    field.value = value;
    field.dispatchEvent(new Event('input', { bubbles: true }));
    field.dispatchEvent(new Event('change', { bubbles: true }));
    await done(dialog);
  }
  async function press(dialog: LitElement, id: string): Promise<void> {
    if (id === 'validation-save') inside(dialog, 'form').dispatchEvent(new Event('submit', { bubbles: true, cancelable: true }));
    else inside(dialog, `#${id}`).click();
    await done(dialog);
  }
  const rules = () => el.getValidations().map(({ id: _id, ...rule }) => rule);

  it('makes a rule for the selected cells, one undo step, which can be refused', async () => {
    await go(el, 0, 0, 4, 0);
    const before = el.getWorkbook();
    const changes: ObjectsChangeDetail[] = [];
    el.addEventListener('validation-change', (e) => changes.push((e as CustomEvent).detail));
    const asked: BeforeValidationChangeDetail[] = [];
    el.addEventListener('before-validation-change', (e) => {
      asked.push((e as CustomEvent).detail);
      if (asked.length === 1) e.preventDefault();
    });
    const dialog = await open();
    expect(dialog.shadowRoot!.activeElement!.id).toBe('validation-type');
    await choose(dialog, 'validation-type', 'whole');
    await choose(dialog, 'validation-min', '1');
    await choose(dialog, 'validation-max', 'C1');
    await press(dialog, 'validation-tab-error');
    expect(inside(dialog, '#validation-error-text-hint').textContent).toBe('Without one: Enter a whole number between 1 and C1');
    inside(dialog, 'input[value="warning"]').click();
    await press(dialog, 'validation-tab-prompt');
    await choose(dialog, 'validation-prompt-text', 'Stars');
    await press(dialog, 'validation-save');
    expect([rules(), inside(dialog, '[role="status"]').textContent!.trim()]).toEqual([[], 'The rule could not be saved']);
    await press(dialog, 'validation-save');
    expect(q('y11n-validation-dialog')).toBeNull();
    expect(rules()).toEqual([
      { ranges: [range(0, 0, 4, 0)], type: 'whole', formula1: '=1', formula2: '=C1', prompt: { text: 'Stars' }, error: { style: 'warning' } },
    ]);
    expect(said(el)).toBe('Data validation set for A1:A5');
    expect(asked[1]).toMatchObject({ action: 'set', sheet: 'Sheet1', ranges: [range(0, 0, 4, 0)] });
    expect(changes).toEqual([{ list: 'validations', sheet: 'Sheet1', source: 'user' }]);
    await thereAndBack(el, before);
    expect(said(el)).toContain('data validation');
  });

  it('says what is wrong at the field, and goes to its tab', async () => {
    await go(el, 0, 0);
    const dialog = await open();
    const fault = async (id: string) => {
      await press(dialog, 'validation-tab-error');
      await press(dialog, 'validation-save');
      expect(dialog.shadowRoot!.activeElement!.id).toBe(id);
      expect(inside(dialog, `#${id}`).getAttribute('aria-invalid')).toBe('true');
      return inside(dialog, `#${id}-error`).textContent;
    };
    await choose(dialog, 'validation-type', 'decimal');
    expect(await fault('validation-min')).toBe('Enter a value');
    await choose(dialog, 'validation-min', 'ten');
    expect(await fault('validation-min')).toBe('Enter a number, a cell or a formula starting with =');
    await choose(dialog, 'validation-min', '10');
    await choose(dialog, 'validation-max', '2');
    expect(await fault('validation-max')).toBe('The maximum is less than the minimum');
    await choose(dialog, 'validation-max', '=1+');
    expect(await fault('validation-max')).toContain('can’t be read');
    await choose(dialog, 'validation-type', 'list');
    expect(await fault('validation-values')).toBe('Enter at least one value');
    inside(dialog, 'input[value="cells"]').click();
    await done(dialog);
    await choose(dialog, 'validation-reference', 'nothing here');
    expect(await fault('validation-reference')).toContain('Enter cells such as A1:A9');
    await choose(dialog, 'validation-type', 'custom');
    await choose(dialog, 'validation-formula', '=NoSuchName>1');
    expect(await fault('validation-formula')).toContain('#NAME?');
    await choose(dialog, 'validation-formula', '=A1<10');
    await press(dialog, 'validation-save');
    expect(rules()).toEqual([{ ranges: [range(0, 0, 0, 0)], type: 'custom', formula1: '=A1<10' }]);
  });

  it('changes a part of the cells, or all with the rule, whose formulas follow', async () => {
    const id = el.addValidation({ ranges: [range(0, 0, 9, 0)], type: 'custom', formula1: '=B1>1' });
    await go(el, 2, 0);
    let dialog = await open();
    const formula = () => inside<HTMLInputElement>(dialog, '#validation-formula').value;
    expect(formula()).toBe('=B3>1');
    await choose(dialog, 'validation-formula', '=B3>2');
    inside(dialog, '#validation-everywhere').click();
    await press(dialog, 'validation-save');
    expect(el.getValidations()).toEqual([{ id, ranges: [range(0, 0, 9, 0)], type: 'custom', formula1: '=B1>2' }]);
    dialog = await open();
    await choose(dialog, 'validation-formula', '=B3>3');
    await press(dialog, 'validation-save');
    expect(rules()).toEqual(
      expect.arrayContaining([
        { ranges: [range(0, 0, 1, 0), range(3, 0, 9, 0)], type: 'custom', formula1: '=B1>2' },
        { ranges: [range(2, 0, 2, 0)], type: 'custom', formula1: '=B3>3' },
      ])
    );
    await go(el, 1, 0, 2, 0);
    dialog = await open();
    expect(dialog.shadowRoot!.textContent).toContain('have different rules');
    await press(dialog, 'validation-remove');
    expect(rules()).toEqual([{ ranges: [range(0, 0, 0, 0), range(3, 0, 9, 0)], type: 'custom', formula1: '=B1>2' }]);
    expect(said(el)).toBe('Data validation removed from A2:A3');
  });

  it('writes and reads limits, lists and formulas in the reader’s language', async () => {
    el.locale = 'tr-TR';
    await go(el, 0, 0);
    let dialog = await open();
    await choose(dialog, 'validation-type', 'date');
    expect(inside(dialog, '#validation-min-hint').textContent).toContain('01.01.2026');
    await choose(dialog, 'validation-operator', 'greaterThan');
    await choose(dialog, 'validation-min', '05.01.2026');
    await press(dialog, 'validation-save');
    expect(rules()).toEqual([{ ranges: [range(0, 0, 0, 0)], type: 'date', operator: 'greaterThan', formula1: '=46027' }]);
    dialog = await open();
    expect(inside<HTMLInputElement>(dialog, '#validation-min').value).toBe('05.01.2026');
    await choose(dialog, 'validation-type', 'custom');
    await choose(dialog, 'validation-formula', '=IF(A1>1,5;TRUE;FALSE)');
    await press(dialog, 'validation-save');
    expect(rules()[0].formula1).toBe('=IF(A1>1.5,TRUE,FALSE)');
    dialog = await open();
    expect(inside<HTMLInputElement>(dialog, '#validation-formula').value).toBe('=IF(A1>1,5;TRUE;FALSE)');
    await choose(dialog, 'validation-type', 'list');
    await choose(dialog, 'validation-values', '1,5\n%10\n\nElma ');
    await press(dialog, 'validation-save');
    expect(rules()[0].values).toEqual(['1.5', '10%', 'Elma']);
  });

  it('is refused in a read-only grid and on a protected sheet', async () => {
    el.setSheetProtection('Sheet1', {});
    expect(await el.openValidationDialog()).toBe(false);
    await el.updateComplete;
    expect(said(el)).toBe('Cannot change data validation: Sheet1 is protected');
    el.setSheetProtection('Sheet1', null);
    el.readOnly = true;
    expect(await el.openValidationDialog()).toBe(false);
  });

  it('opens from the toolbar and gives the focus back', async () => {
    const toolbar = document.createElement('y11n-toolbar') as Y11nToolbar;
    toolbar.items = 'validation';
    toolbar.target = el;
    document.body.appendChild(toolbar);
    await toolbar.updateComplete;
    const item = toolbar.shadowRoot!.querySelector('button')!;
    item.focus();
    item.click();
    const dialog = await openDialog(el, 'y11n-validation-dialog');
    await press(dialog, 'validation-cancel');
    expect(document.activeElement).toBe(toolbar);
  });
});

describe('the API', () => {
  it('adds, changes, removes and lists rules, and says what is wrong', async () => {
    el = await mount({});
    const id = el.addValidation(whole());
    expect(() => el.addValidation({ ranges: [range(0, 0, 99, 0)], type: 'any' })).toThrow(RangeError);
    expect(() => el.updateValidation(id, { formula1: 'x' })).toThrow(RangeError);
    expect(el.updateValidation(id, { type: 'list', values: ['a'] })).toBe(true);
    expect(el.getValidations()).toEqual([{ id, ranges: [A], type: 'list', values: ['a'] }]);
    expect([el.updateValidation('no', {}), el.removeValidation('no'), el.removeValidation(id), el.getValidations()]).toEqual([false, false, true, []]);
    el.undo();
    expect(el.getValidations()).toHaveLength(1);
  });
});
