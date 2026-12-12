// @vitest-environment jsdom
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import type { BeforeChangeDetail, ValidationErrorDetail, ValidationRule, Y11nSpreadsheet } from '../index.js';
import { DEFAULT_WORKBOOK_LIMITS } from '../engine.js';
import '../y11n-spreadsheet.js';

const range = (row = 0, col = 0, lastRow = row, lastCol = col) => ({
  start: { row, col },
  end: { row: lastRow, col: lastCol },
});

let el: Y11nSpreadsheet;
let sheet: string;
const query = <T extends HTMLElement = HTMLElement>(selector: string) => el.shadowRoot!.querySelector<T>(selector)!;
const editor = () => query<HTMLInputElement>('#editor');
const log = () => query('[role="log"]').textContent!.trim();
const status = () => query('[role="status"]').textContent!.trim();
const raw = (key = '0:0') => el.getData().get(key)?.rawValue ?? '';

async function press(key: string, mods: KeyboardEventInit = {}, target: HTMLElement = query('[role="grid"]')) {
  target.dispatchEvent(new KeyboardEvent('keydown', { key, bubbles: true, cancelable: true, ...mods }));
  await el.updateComplete;
}

async function enter(value: string) {
  await press('F2');
  editor().value = value;
  editor().dispatchEvent(new Event('input', { bubbles: true }));
  await press('Enter', {}, editor());
}

function paste(text: string, valuesOnly = false) {
  Object.defineProperty(navigator, 'clipboard', { configurable: true, value: { readText: async () => text } });
  return el.paste({ mode: valuesOnly ? 'values' : 'all' });
}

beforeEach(async () => {
  el = document.createElement('y11n-spreadsheet') as Y11nSpreadsheet;
  el.rows = 10;
  el.cols = 4;
  document.body.append(el);
  await el.updateComplete;
  sheet = el.getSheetId(el.activeSheet);
});

afterEach(() => {
  document.body.replaceChildren();
  Reflect.deleteProperty(navigator, 'clipboard');
});

describe('host validation rules', () => {
  it('uses the first matching rule, then validateCell, then before-change, and exempts clearing', async () => {
    el.validationRules = [
      { sheet, range: range(), type: 'list', values: ['Open', 'Done'] },
      { sheet, range: range(0, 0, 3), type: 'number', min: 1 },
    ];
    const validate = vi.fn((_id: string, value: string) => value === 'Done' ? 'Not yet' : null);
    el.validateCell = validate;
    const batches: BeforeChangeDetail[] = [];
    el.addEventListener('before-change', e => batches.push((e as CustomEvent).detail));

    await enter('open');
    expect(editor().getAttribute('aria-invalid')).toBe('true');
    expect(query('#editor-error').textContent).toMatch(/Open.*Done/);
    expect(validate).not.toHaveBeenCalled();
    await press('Escape', {}, editor());
    await enter('Done');
    expect(log()).toBe('Invalid value: Not yet');
    expect(batches).toHaveLength(0);
    await press('Escape', {}, editor());
    await enter('Open');
    expect(raw()).toBe('Open');
    expect(batches[0].changes).toEqual([{ cellId: '0:0', value: 'Open', oldValue: '' }]);
    await press('ArrowUp');
    await press('Delete');
    expect(raw()).toBe('');
    expect(validate.mock.calls).toEqual([['0:0', 'Done'], ['0:0', 'Open']]);
    expect(el.undo()).toBe(true);
    expect(raw()).toBe('Open');
  });

  it('shows localized limits before input and validates the stored number, including both endpoints', async () => {
    el.locale = 'tr-TR';
    el.validationRules = [{ sheet, range: range(0, 0, 3), type: 'number', min: -1.5, max: 2.75 }];
    const validate = vi.fn(() => null);
    el.validateCell = validate;
    await el.updateComplete;
    expect(status()).toMatch(/-1,5.*2,75/);
    expect(query('[part="status-bar"]').textContent).toContain('2,75');
    await enter('2,76');
    expect(log()).toMatch(/^Geçersiz değer.*-1,5.*2,75/);
    expect(validate).not.toHaveBeenCalled();
    await press('Escape', {}, editor());
    await enter('2,75');
    await enter('-1,5');
    expect(validate.mock.calls).toEqual([['0:0', '2.75'], ['1:0', '-1.5']]);
    expect(el.getShownText('1:0')).toBe('-1,5');
    expect(raw('1:0')).toBe('-1.5');
  });

  it('validates formula-bar commits and refuses formulas, whitespace and non-finite numbers', async () => {
    el.validationRules = [{ sheet, range: range(), type: 'number', max: 0 }];
    const errors: ValidationErrorDetail[] = [];
    el.addEventListener('validation-error', e => errors.push((e as CustomEvent).detail));
    for (const value of ['=0', '  ', '-Infinity', '1', '0']) {
      query('y11n-formula-bar').dispatchEvent(new CustomEvent('formula-bar-commit', { detail: { cellRef: 'A1', value } }));
    }
    expect(errors.map(e => e.errors[0].value)).toEqual(['=0', '  ', '-Infinity', '1']);
    expect(errors[0].errors[0].message).toContain('at most 0');
    expect(raw()).toBe('0');
  });

  it('keeps only valid, unlocked paste targets and reports each rejection in order', async () => {
    el.locale = 'tr-TR';
    el.validationRules = [
      { sheet, range: range(0, 0, 2), type: 'number', min: 1.5 },
      { sheet, range: range(0, 1, 2, 1), type: 'list', values: ['Evet', 'Hayır'] },
    ];
    el.setSheetProtection(el.activeSheet, {});
    el.setCellsUnlocked(range(0, 0, 1, 1), true);
    const errors: ValidationErrorDetail[] = [];
    el.addEventListener('validation-error', e => errors.push((e as CustomEvent).detail));
    const validate = vi.fn(() => null);
    el.validateCell = validate;
    await el.updateComplete;
    await paste('1,2\tEvet\n1,5\twrong\n1,8\tHayır');
    await el.updateComplete;
    expect(validate.mock.calls).toEqual([['0:1', 'Evet'], ['1:0', '1.5']]);
    expect(errors).toHaveLength(1);
    expect(errors[0].operation).toBe('paste');
    expect(errors[0].errors.map(e => e.cellId)).toEqual(['0:0', '1:1']);
    expect(log()).toContain('2 değer reddedildi');
    expect(raw('0:1')).toBe('Evet');
    expect(raw('1:0')).toBe('1.5');
    expect(raw('2:0')).toBe('');
    expect(el.undo()).toBe(true);
    expect(raw('0:1')).toBe('');
    expect(raw('1:0')).toBe('');
  });

  it('edits the choice label even when its stored text formula is also a choice', async () => {
    el.validationRules = [{ sheet, range: range(), type: 'list', values: ['=2+2', '="=2+2"'] }];
    await enter('=2+2');
    el.goTo('A1');
    await el.updateComplete;
    expect(el.getShownText('0:0')).toBe('=2+2');
    const changed = vi.fn();
    el.addEventListener('before-change', changed);
    await press('F2');
    const draft = editor().value;
    await press('Enter', {}, editor());
    expect(el.getShownText('0:0')).toBe('=2+2');
    expect(draft).toBe('=2+2');
    expect(changed).not.toHaveBeenCalled();
    el.goTo('A1');
    await el.updateComplete;
    expect(query('y11n-formula-bar').getAttribute('raw-value')).toBe('=2+2');
    await enter('="=2+2"');
    expect(el.getShownText('0:0')).toBe('="=2+2"');
  });

  it.each(['TSV', 'HTML'])('distinguishes a pasted %s label from a stored text formula', async kind => {
    el.validationRules = [{ sheet, range: range(), type: 'list', values: ['0012', '="0012"'] }];
    await enter('0012');
    el.goTo('A1');
    await el.updateComplete;
    if (kind === 'TSV') {
      await paste('="0012"');
    } else {
      const html = '<table><tr><td>="0012"</td></tr></table>';
      const item = { types: ['text/html'], getType: async () => ({ text: async () => html }) };
      Object.defineProperty(navigator, 'clipboard', { configurable: true, value: { read: async () => [item] } });
      await el.paste({ mode: 'values' });
    }
    expect(el.getShownText('0:0')).toBe('="0012"');
    el.undo();
    expect(el.getShownText('0:0')).toBe('0012');
  });

  it('rejects an unlisted text formula as input but accepts the same bytes from an internal copy', async () => {
    // Both the label and a twice-quoted version are allowed, but the once-quoted label is not.
    el.validationRules = [{ sheet, range: range(0, 0, 0, 1), type: 'list', values: ['0012', '="=""0012"""'] }];
    const rejected = vi.fn();
    el.addEventListener('validation-error', rejected);
    await paste('="0012"');
    expect(raw()).toBe('');
    await enter('="0012"');
    expect(rejected).toHaveBeenCalledTimes(2);
    expect(raw()).toBe('');
    await press('Escape', {}, editor());

    await enter('0012');
    let text = '';
    const clipboard = { writeText: async (value: string) => { text = value; }, readText: async () => text };
    Object.defineProperty(navigator, 'clipboard', { configurable: true, value: clipboard });
    el.goTo('A1');
    await el.copy();
    el.goTo('B1');
    await el.paste();
    expect(el.getShownText('0:1')).toBe('0012');
    expect(rejected).toHaveBeenCalledTimes(2);
  });

  it('matches pasted choices exactly before normalizing Turkish numbers', async () => {
    el.locale = 'tr-TR';
    el.validationRules = [
      { sheet, range: range(), type: 'list', values: ['1,5', '1.5'] },
      { sheet, range: range(0, 1), type: 'list', values: ['1,5'] },
      { sheet, range: range(0, 2), type: 'list', values: ['1.5'] },
      { sheet, range: range(0, 3), type: 'number', min: 1.5 },
    ];
    const errors: ValidationErrorDetail[] = [];
    el.addEventListener('validation-error', e => errors.push((e as CustomEvent).detail));
    await paste('1,5\t1,5\t1,5\t1,5');
    expect(el.getShownText('0:0')).toBe('1,5');
    expect(raw('0:1')).toBe('1,5');
    expect(raw('0:2')).toBe('');
    expect(errors[0].errors[0]).toMatchObject({ cellId: '0:2', value: '1,5' });
    expect(raw('0:3')).toBe('1.5');
  });

  it.each(['TSV', 'HTML'])('uses each transposed %s destination to decide whether to read a label or number', async kind => {
    el.locale = 'tr-TR';
    el.validationRules = [
      { sheet, range: range(2, 1), type: 'list', values: ['1,5'] },
      { sheet, range: range(2, 2), type: 'number', max: 2 },
    ];
    el.goTo('B3');
    const html = '<table><tr><td x:num="1.5">1,5</td></tr><tr><td x:num="1.5">1,5</td></tr></table>';
    const item = { types: ['text/html'], getType: async () => ({ text: async () => html }) };
    const clipboard = kind === 'HTML' ? { read: async () => [item] } : { readText: async () => '1,5\n1,5' };
    Object.defineProperty(navigator, 'clipboard', { configurable: true, value: clipboard });
    await el.paste({ transpose: true, mode: 'values' });
    expect(raw('2:1')).toBe('1,5');
    expect(raw('2:2')).toBe('1.5');
  });

  it('skips invalid fill destinations, leaving them out of undo and before-change', async () => {
    el.validationRules = [
      { sheet, range: range(1, 0), type: 'number', min: 10 },
      { sheet, range: range(2, 0), type: 'list', values: ['New'] },
    ];
    el.fromCSV('5\n2\nOld');
    const before: BeforeChangeDetail[] = [];
    el.addEventListener('before-change', e => before.push((e as CustomEvent).detail));
    el.goTo('A1:A4');
    await press('d', { ctrlKey: true });
    expect(before[0].changes.map(c => c.cellId)).toEqual(['3:0']);
    expect(log()).toContain('2 values were rejected');
    expect([raw('1:0'), raw('2:0'), raw('3:0')]).toEqual(['2', 'Old', '5']);
    expect(el.undo()).toBe(true);
    expect(raw('3:0')).toBe('');
  });

  it('keeps the rejection audible on Paste Values and preserves accepted text labels', async () => {
    el.validationRules = [{ sheet, range: range(0, 0, 1), type: 'list', values: ['0012', 'Other'] }];
    await paste('0012\nwrong', true);
    await el.updateComplete;
    expect(el.getShownText('0:0')).toBe('0012');
    expect(raw('1:0')).toBe('');
    expect(log()).toContain('Invalid value');
  });

  it('checks Ctrl+Enter destinations independently', async () => {
    el.validationRules = [
      { sheet, range: range(0, 0), type: 'number', min: 4 },
      { sheet, range: range(1, 0), type: 'number', max: 3 },
    ];
    el.goTo('A1:A3');
    await el.updateComplete;
    await press('4');
    await press('Enter', { ctrlKey: true }, editor());
    expect([raw(), raw('1:0'), raw('2:0')]).toEqual(['4', '', '4']);
    expect(log()).toContain('at most 3');
  });

  it('validates the Ctrl+Enter origin once and shifts formulas only for non-choice targets', async () => {
    el.validationRules = [{ sheet, range: range(0, 1), type: 'list', values: ['=A2', '=B2'] }];
    const validate = vi.fn(() => null);
    el.validateCell = validate;
    el.goTo('A1:C1');
    await el.updateComplete;
    await press('F2');
    editor().value = '=A2';
    editor().dispatchEvent(new Event('input', { bubbles: true }));
    await press('Enter', { ctrlKey: true }, editor());
    expect(el.getShownText('0:1')).toBe('=A2');
    expect(validate.mock.calls).toEqual([['0:0', '=A2'], ['0:1', '="=A2"'], ['0:2', '=C2']]);
  });

  it('follows a sheet through renames and keeps rules out of saved workbooks', async () => {
    const before = el.getWorkbook();
    el.validationRules = [{ sheet, range: range(), type: 'list', values: ['One'] }];
    expect(el.getWorkbook()).toEqual(before);
    el.renameSheet(el.activeSheet, 'Renamed');
    el.addSheet('Other');
    el.activeSheet = 'Other';
    await enter('Two');
    expect(raw()).toBe('Two');
    el.activeSheet = 'Renamed';
    await enter('Two');
    expect(raw()).toBe('');
    expect(query('#editor-error').textContent).toContain('One');
  });

  it('rejects unusable rules at assignment and keeps the previous ones', () => {
    el.validationRules = [{ sheet, range: range(), type: 'number', min: 0 }];
    const bad: ValidationRule[] = [
      { sheet, range: range(), type: 'list', values: [] },
      { sheet, range: range(), type: 'list', values: [''] },
      { sheet, range: range(), type: 'number', max: NaN },
      { sheet, range: range(), type: 'number', max: 1, min: 2 },
      { sheet, range: range(-1), type: 'number', min: 0 },
    ];
    for (const rule of bad) expect(() => { el.validationRules = [rule]; }).toThrow(RangeError);
    expect(el.validationRules[0]).toMatchObject({ min: 0 });
  });

  it('checks the stored length of choice labels including escaped quotes and the literal wrapper', () => {
    const { formulaLength, rawValueLength } = DEFAULT_WORKBOOK_LIMITS;
    const label = '="' + 'x'.repeat(formulaLength - 6);
    const set = (value: string) => {
      el.validationRules = [{ sheet, range: range(), type: 'list', values: [value] }];
    };
    expect(() => set(label)).not.toThrow();
    expect(() => set(label + 'x')).toThrow(RangeError);
    expect(() => set('x'.repeat(rawValueLength))).not.toThrow();
    expect(() => set('x'.repeat(rawValueLength + 1))).toThrow(RangeError);
  });
});

describe('single-choice picker', () => {
  beforeEach(async () => {
    el.validationRules = [{ sheet, range: range(), type: 'list', values: ['Open', 'Done', '=2+2', '0012'] }];
    await el.updateComplete;
  });

  const open = () => press('ArrowDown', { altKey: true });
  const list = () => query<HTMLSelectElement>('[role="dialog"] select');

  it('exposes options, respects cell-edit-start, validateCell and before-change, and commits one undoable edit', async () => {
    expect(status()).toContain('Alt+Down');
    el.addEventListener('cell-edit-start', e => e.preventDefault(), { once: true });
    await open();
    expect(list()).toBeNull();
    el.validateCell = (_id, value) => value === 'Open' ? 'No' : null;
    await open();
    expect(Array.from(list().options, o => o.textContent)).toEqual(['Open', 'Done', '=2+2', '0012']);
    await press('Enter', {}, list());
    expect(log()).toContain('Invalid value: No');
    expect(raw()).toBe('');
    el.addEventListener('before-change', e => e.preventDefault(), { once: true });
    await open();
    list().selectedIndex = 1;
    await press('Enter', {}, list());
    expect(raw()).toBe('');
    await open();
    list().selectedIndex = 2;
    await press('Enter', {}, list());
    expect(el.getShownText('0:0')).toBe('=2+2');
    expect(el.undo()).toBe(true);
    await el.updateComplete;
    expect(raw()).toBe('');
    await enter('0012');
    expect(el.getShownText('0:0')).toBe('0012');
  });

  it('drops a stale picker on rule replacement, sheet switch or protection change', async () => {
    await open();
    expect(list()).toBeTruthy();
    el.validationRules = [{ sheet, range: range(), type: 'list', values: ['New'] }];
    await el.updateComplete;
    expect(list()).toBeNull();
    await open();
    expect(list().options[0].textContent).toBe('New');
    el.addSheet('Other');
    el.activeSheet = 'Other';
    await el.updateComplete;
    expect(list()).toBeNull();
    el.activeSheet = 'Sheet1';
    await open();
    el.setSheetProtection('Sheet1', {});
    await el.updateComplete;
    expect(list()).toBeNull();
    expect(status()).not.toContain('Alt+Down');
    await open();
    expect(list()).toBeNull();
    expect(log()).toContain('locked');
  });

  it('leaves Alt+Down to the filter on a header with a separate shortcut for its choices', async () => {
    el.setFilter(range(0, 0, 3));
    await el.updateComplete;
    expect(status()).toContain('Alt+Shift+L');
    await open();
    expect(query('#filter-search')).toBeTruthy();
    await press('Escape', {}, query('#filter-search'));
    await press('L', { altKey: true, shiftKey: true, code: 'KeyL' });
    expect(list()).toBeTruthy();
    await press('Escape', {}, list());
    expect(raw()).toBe('');
  });
});
