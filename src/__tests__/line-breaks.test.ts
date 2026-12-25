// @vitest-environment jsdom
/** Line breaks in cells: typed in the editor and the formula bar, kept, copied, said and found. */
import { afterEach, describe, expect, it, vi } from 'vitest';
import type { Y11nFormulaBar } from '../components/y11n-formula-bar.js';
import { ClipboardManager } from '../controllers/clipboard-manager.js';
import type { Y11nSpreadsheet } from '../y11n-spreadsheet.js';
import { cellEl, go, mount, press } from './object-helpers.js';

afterEach(() => {
  document.body.innerHTML = '';
  vi.restoreAllMocks();
});

const editor = (el: Y11nSpreadsheet) => el.shadowRoot!.querySelector<HTMLTextAreaElement>('#editor')!;
const bar = (el: Y11nSpreadsheet) => el.shadowRoot!.querySelector<Y11nFormulaBar>('y11n-formula-bar')!;
const field = (el: Y11nSpreadsheet) => bar(el).shadowRoot!.querySelector<HTMLTextAreaElement>('.formula-input')!;
const said = (el: Y11nSpreadsheet) => el.shadowRoot!.querySelector('[role=log]')!.textContent!.trim();
const raw = (el: Y11nSpreadsheet, key: string) => el.getData().get(key)?.rawValue;
const format = (el: Y11nSpreadsheet, key: string) => el.getData().get(key)?.format;

async function key(el: Y11nSpreadsheet, target: HTMLElement, name: string, init: KeyboardEventInit = {}): Promise<KeyboardEvent> {
  const event = new KeyboardEvent('keydown', { key: name, bubbles: true, composed: true, cancelable: true, ...init });
  target.dispatchEvent(event);
  await el.updateComplete;
  await el.updateComplete;
  return event;
}

/** Type at the caret; a line break is Alt+Enter. */
async function type(el: Y11nSpreadsheet, target: HTMLTextAreaElement, text: string): Promise<void> {
  for (const [i, line] of text.split('\n').entries()) {
    if (i > 0) await key(el, target, 'Enter', { altKey: true });
    target.setRangeText(line, target.selectionStart, target.selectionEnd, 'end');
    target.dispatchEvent(new Event('input', { bubbles: true, composed: true }));
    await el.updateComplete;
  }
}

async function edit(el: Y11nSpreadsheet, row: number, col: number, text: string, commit: KeyboardEventInit = {}): Promise<void> {
  await go(el, row, col);
  await press(el, 'F2');
  editor(el).select();
  await type(el, editor(el), text);
  await key(el, editor(el), 'Enter', commit);
}

describe('line breaks in the inline editor', () => {
  it('starts a new line at the caret with Alt+Enter, and wraps the cell, in one undo step', async () => {
    const el = await mount({ '0:0': 'AnnBob' });
    await go(el, 0, 0);
    await press(el, 'F2');
    editor(el).setSelectionRange(3, 3);
    await key(el, editor(el), 'Enter', { altKey: true });
    expect(editor(el).value).toBe('Ann\nBob');
    expect(editor(el).selectionStart).toBe(4);
    expect(said(el)).toBe('New line');
    expect(raw(el, '0:0')).toBe('AnnBob');
    await key(el, editor(el), 'Enter');
    expect(raw(el, '0:0')).toBe('Ann\nBob');
    expect(format(el, '0:0')).toEqual({ wrap: true });
    el.undo();
    expect([raw(el, '0:0'), format(el, '0:0')]).toEqual(['AnnBob', undefined]);
  });

  it('keeps the format it had, and leaves the wrap alone when no line break came in', async () => {
    const el = await mount({});
    el.setCellFormat('0:0', { bold: true });
    await edit(el, 0, 0, 'a\nb');
    expect(format(el, '0:0')).toEqual({ bold: true, wrap: true });
    el.setCellFormat('0:0', { bold: true, wrap: false });
    await edit(el, 0, 0, 'c\nd');
    expect(format(el, '0:0')?.wrap).toBeFalsy();
    await edit(el, 0, 0, 'c\nd\ne');
    expect(format(el, '0:0')).toMatchObject({ bold: true, wrap: true });
  });

  it('never reads text with a line break as a number, a date or a list', async () => {
    const el = await mount({ '3:0': '={{"Ann";"Bob"}}' });
    for (const text of ['15%\n', '2026-01-05\n', '$1\n$2']) {
      await edit(el, 0, 0, text);
      expect(raw(el, '0:0')).toBe(text);
    }
    await edit(el, 4, 0, 'Cy,\nDee, Eve');
    expect(raw(el, '4:0')).toBe('Cy,\nDee, Eve');
    el.locale = 'tr-TR';
    await edit(el, 0, 0, '1,5\n2');
    expect(raw(el, '0:0')).toBe('1,5\n2');
  });

  it('writes them into every selected cell with Ctrl+Enter', async () => {
    const el = await mount({});
    await go(el, 0, 0, 1, 0);
    await press(el, 'F2');
    await type(el, editor(el), 'a\nb');
    await key(el, editor(el), 'Enter', { ctrlKey: true });
    for (const at of ['0:0', '1:0']) expect([raw(el, at), format(el, at)]).toEqual(['a\nb', { wrap: true }]);
  });

  it('keeps formulas as typed, through moves and in the reader’s syntax, and does not wrap them', async () => {
    const el = await mount({ '0:0': '1', '1:0': '2' });
    await edit(el, 0, 1, '=IF(A1>0,\n  A1,\n  A2)');
    expect([raw(el, '0:1'), format(el, '0:1'), el.getData().get('0:1')?.displayValue]).toEqual(['=IF(A1>0,\n  A1,\n  A2)', undefined, '1']);
    el.insertRows(0, 1);
    expect(raw(el, '1:1')).toBe('=IF(A2>0,\n  A2,\n  A3)');
    el.locale = 'tr-TR';
    await go(el, 1, 1);
    await press(el, 'F2');
    expect(editor(el).value).toBe('=IF(A2>0;\n  A2;\n  A3)');
    await key(el, editor(el), 'Enter');
    expect(raw(el, '1:1')).toBe('=IF(A2>0,\n  A2,\n  A3)');
  });

  it('leaves other line breaks as they are when nothing was changed', async () => {
    const el = await mount({ '0:0': 'a\r\nb' });
    await go(el, 0, 0);
    expect(field(el).value).toBe('a\nb');
    await press(el, 'F2');
    expect(editor(el).value).toBe('a\nb');
    await key(el, editor(el), 'Enter');
    await go(el, 0, 0);
    await key(el, field(el), 'Enter');
    field(el).dispatchEvent(new FocusEvent('blur'));
    expect(raw(el, '0:0')).toBe('a\r\nb');
    expect(el.canUndo).toBe(false);
  });

  it('moves the caret with Up and Down between lines, and picks a reference where there is none', async () => {
    const el = await mount({});
    await go(el, 3, 3);
    await press(el, 'F2');
    await type(el, editor(el), '=A1+\n');
    // From the second line the first one is above: the browser moves the caret
    expect((await key(el, editor(el), 'ArrowUp')).defaultPrevented).toBe(false);
    expect((await key(el, editor(el), 'ArrowDown')).defaultPrevented).toBe(true);
    expect(editor(el).value).toBe('=A1+\nD5');
    // Once a reference is being picked, the arrows go on with it
    expect((await key(el, editor(el), 'ArrowUp')).defaultPrevented).toBe(true);
    expect(editor(el).value).toBe('=A1+\nD4');
  });

  it('commits with Alt+Enter where the shortcut is switched off', async () => {
    const el = await mount({});
    el.disabledShortcuts = ['lineBreak'];
    await go(el, 0, 0);
    await press(el, 'F2');
    editor(el).value = 'a';
    editor(el).dispatchEvent(new Event('input', { bubbles: true }));
    await key(el, editor(el), 'Enter', { altKey: true });
    expect(raw(el, '0:0')).toBe('a');
    expect(bar(el).lineBreaks).toBe(false);
  });

  it('leaves keys to an input method, and commits with the Enter of a touch keyboard', async () => {
    const el = await mount({});
    await go(el, 0, 0);
    await press(el, 'F2');
    editor(el).value = '日本';
    editor(el).dispatchEvent(new Event('input', { bubbles: true }));
    for (const init of [{ isComposing: true }, { keyCode: 229 }]) {
      for (const name of ['Enter', 'Escape', 'Tab', 'ArrowDown']) expect((await key(el, editor(el), name, init)).defaultPrevented).toBe(false);
    }
    expect(raw(el, '0:0')).toBeUndefined();
    const enter = new InputEvent('beforeinput', { inputType: 'insertLineBreak', bubbles: true, cancelable: true });
    editor(el).dispatchEvent(enter);
    expect(enter.defaultPrevented).toBe(true);
    expect(raw(el, '0:0')).toBe('日本');
  });
});

describe('line breaks in the formula bar', () => {
  it('shows them, and starts a new line with Alt+Enter', async () => {
    const el = await mount({ '0:0': 'a\nb' });
    await go(el, 0, 0);
    expect(field(el).tagName).toBe('TEXTAREA');
    expect(field(el).value).toBe('a\nb');
    field(el).focus();
    field(el).setSelectionRange(3, 3);
    await type(el, field(el), '\nc');
    expect(said(el)).toBe('New line');
    expect(raw(el, '0:0')).toBe('a\nb');
    await key(el, field(el), 'Enter');
    expect([raw(el, '0:0'), format(el, '0:0')]).toEqual(['a\nb\nc', { wrap: true }]);
  });

  it('leaves Enter to an input method, and commits with that of a touch keyboard', async () => {
    const el = await mount({});
    await go(el, 0, 0);
    field(el).focus();
    await type(el, field(el), 'かな');
    expect((await key(el, field(el), 'Enter', { isComposing: true })).defaultPrevented).toBe(false);
    expect(raw(el, '0:0')).toBeUndefined();
    field(el).dispatchEvent(new InputEvent('beforeinput', { inputType: 'insertLineBreak', bubbles: true, cancelable: true }));
    expect(raw(el, '0:0')).toBe('かな');
  });
});

describe('pasting into a field', () => {
  async function paste(text: string): Promise<{ value: string; own: boolean }> {
    const el = await mount({});
    await go(el, 0, 0);
    await press(el, 'F2');
    const event = Object.assign(new Event('paste', { bubbles: true, cancelable: true }), { clipboardData: { getData: () => text } });
    editor(el).dispatchEvent(event);
    await el.updateComplete;
    return { value: editor(el).value, own: event.defaultPrevented };
  }

  it('drops only the line end that comes with one copied cell', async () => {
    expect(await paste('12\r\n')).toEqual({ value: '12', own: true });
    // The browser pastes everything else as it is
    for (const text of ['12', 'a\nb', 'a\nb\n', '\n']) expect((await paste(text)).own).toBe(false);
  });
});

describe('line breaks elsewhere', () => {
  it('are said as pauses, and Describe cell counts the lines', async () => {
    const el = await mount({ '0:1': 'Street\nand number', '1:1': '4 Main St\nFloor 2' });
    el.headerRow = 0;
    await go(el, 1, 1);
    await el.updateComplete;
    expect(el.shadowRoot!.querySelector('.sr-only[role=status]')!.textContent).toContain('B2: 4 Main St, Floor 2');
    expect(el.describeCell()).toContain('B2, Street, and number: 4 Main St, Floor 2, text in 2 lines');
  });

  it('are found with a space, and show only where the text wraps', async () => {
    const el = await mount({ '0:0': 'Ann\nLee' });
    expect(el.findCells('ann lee')).toEqual(['0:0']);
    expect(el.findCells('n\nL')).toEqual(['0:0']);
    expect(el.findCells('annlee')).toEqual([]);
    expect(cellEl(el, '0:0').style.whiteSpace).toBe('');
    el.setCellFormat('0:0', { wrap: true });
    await el.updateComplete;
    expect(cellEl(el, '0:0').style.whiteSpace).toBe('pre-line');
  });

  it('are quoted in CSV, and read back', async () => {
    const el = await mount({ '0:0': 'a\n"b"', '0:1': 'c' });
    const csv = el.toCSV();
    expect(csv).toBe('"a\n""b""",c');
    const other = await mount({});
    other.fromCSV(csv);
    expect(raw(other, '0:0')).toBe('a\n"b"');
  });

  it('are <br> in copied HTML, and read from the HTML of others', () => {
    const manager = new ClipboardManager();
    const cell = (rawValue: string) => ({ rawValue, displayValue: rawValue, type: 'text' as const });
    const write = (manager as unknown as { _serializeRangeAsHTML(data: unknown, range: unknown): string })._serializeRangeAsHTML.bind(manager);
    const html = write(new Map([['0:0', cell('a <b>\nc\n')]]), { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } });
    expect(html).toContain('>a &lt;b&gt;<br>c<br></td>');
    expect(manager.parseHTMLTableWithFormat(html)![0][0].value).toBe('a <b>\nc\n');
    // As Excel writes it: the source is wrapped too, which is only a space
    const excel = '<table><tr><td>one<br>\r\n    two and\r\n    more</td><td>x<br/>y</td></tr></table>';
    expect(manager.parseHTMLTableWithFormat(excel)![0].map(({ value }) => value)).toEqual(['one\ntwo and more', 'x\ny']);
  });
});
