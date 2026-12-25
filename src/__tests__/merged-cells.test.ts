// @vitest-environment jsdom
/** Merged cells in the grid: what is drawn and said, the keyboard, editing, clipboard, fills, formats, commands, protection and undo. */
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import type { BeforeMergeChangeDetail } from '../types.js';
import type { Y11nMergeDialog } from '../components/y11n-merge-dialog.js';
import type { PasteSpecialOptions } from '../grid/parts/paste-special.js';
import type { Y11nSpreadsheet } from '../y11n-spreadsheet.js';
import { cellEl, go, mount, openDialog, press, range, raw, said, status, thereAndBack, type } from './object-helpers.js';

const CELLS = { '0:0': 'Title', '1:0': '1', '1:1': '2', '1:2': '3', '2:0': '4', '2:1': '5', '2:2': '6', '3:0': 'end' };

const at = (el: Y11nSpreadsheet, row: number, col: number) => el.shadowRoot!.querySelector<HTMLElement>(`[data-row="${row}"][data-col="${col}"]`);
const active = (el: Y11nSpreadsheet) => {
  const { row, col } = el.shadowRoot!.querySelector<HTMLElement>('.active-cell')!.dataset;
  return `${row}:${col}`;
};
const selected = (el: Y11nSpreadsheet) => {
  const { start, end } = el.getSelection().range;
  return `${start.row}:${start.col}-${end.row}:${end.col}`;
};
const merged = (el: Y11nSpreadsheet) => el.getMergedRanges().map(({ start, end }) => `${start.row}:${start.col}-${end.row}:${end.col}`);

/** A value written by somebody else, who doesn't ask what is merged here. */
function remote(el: Y11nSpreadsheet, key: string, value: string): void {
  const { id: sheet } = el.getWorkbook().sheets[0];
  el.applyRemote({ id: 'other:1', sequenced: false, applied: true, source: 'user', ops: [{ type: 'setCells', sheet, cells: [{ key, value }] }] });
}

/** The title over A1:C1, with numbers below. */
async function withTitle(cells: Parameters<typeof mount>[0] = CELLS): Promise<Y11nSpreadsheet> {
  const el = await mount(cells);
  el.mergeCells(range(0, 0, 0, 2));
  await el.updateComplete;
  return el;
}

let html: string | null;
let text: string;

/** What is copied is there as text, and as HTML when it is asked for. */
beforeEach(() => {
  html = null;
  text = '';
  Object.defineProperty(navigator, 'clipboard', {
    configurable: true,
    value: {
      readText: async () => text,
      read: async () => {
        if (html === null) throw new Error('no HTML');
        const written = html;
        return [{ types: ['text/html'], getType: async () => ({ text: async () => written }) }];
      },
      write: async (items: Array<{ parts: Record<string, Blob> }>) => {
        text = await items[0].parts['text/plain'].text();
        html = await items[0].parts['text/html'].text();
      },
      writeText: async (t: string) => void (text = t),
    },
  });
  vi.stubGlobal('ClipboardItem', class { constructor(readonly parts: Record<string, Blob>) {} });
});

afterEach(() => {
  vi.unstubAllGlobals();
  document.body.innerHTML = '';
});

describe('a merged cell', () => {
  it('is one cell in the grid, as large as those it covers', async () => {
    const el = await mount(CELLS);
    el.mergeCells(range(0, 0, 1, 2));
    await el.updateComplete;
    const cell = at(el, 0, 0)!;
    expect(cell.getAttribute('aria-colspan')).toBe('3');
    expect(cell.getAttribute('aria-rowspan')).toBe('2');
    expect(cell.getAttribute('aria-colindex')).toBe('2');
    expect(cell.style.width).toBe('300px');
    expect(cell.style.height).toBe('56px');
    expect(cell.style.marginBottom).toBe('-28px');
    for (const [row, col] of [[0, 1], [0, 2], [1, 0], [1, 2]]) expect(at(el, row, col)).toBeNull();
    expect(at(el, 0, 3)!.getAttribute('aria-colspan')).toBeNull();
    expect(raw(el, '1:1')).toBe('');
  });

  it('is said with its cells, and counts as one', async () => {
    const el = await withTitle();
    await go(el, 0, 0);
    expect(status(el)).toBe('A1: Title, merged A1 to C1');
    expect(selected(el)).toBe('0:0-0:2');
    expect(el.shadowRoot!.querySelector('y11n-formula-bar')!.getAttribute('cell-ref')).toBe('A1');
    expect(el.describeCell({ row: 0, col: 2 })).toContain('merged A1 to C1');
    el.locale = 'tr';
    await el.updateComplete;
    expect(status(el)).toBe('A1: Title, birleştirilmiş, A1 ile C1 arası');
  });

  it('is shown on the first visible cell when a line is hidden, with what the first cell has', async () => {
    const el = await mount(CELLS);
    el.mergeCells(range(1, 0, 3, 1));
    el.hideRows(1, 1);
    await el.updateComplete;
    expect(at(el, 2, 0)!.dataset.key).toBe('1:0');
    expect(at(el, 2, 0)!.textContent).toContain('1');
    expect(at(el, 2, 0)!.getAttribute('aria-rowspan')).toBe('2');
    expect(el.mergeAt({ row: 3, col: 1 })).toEqual({ range: range(1, 0, 3, 1), anchor: { row: 1, col: 0 }, display: { row: 2, col: 0 }, rows: 2, cols: 2 });
    await type(el, 2, 0, 'new');
    expect(raw(el, '1:0')).toBe('new');
    expect(raw(el, '2:0')).toBe('');
    await go(el, 2, 0);
    expect(el.getSelection().activeCell).toEqual({ row: 1, col: 0 });
    await press(el, 'Delete');
    expect(raw(el, '1:0')).toBe('');
  });

  it('says and marks values that code or a co-editor put under it', async () => {
    const el = await withTitle();
    await go(el, 0, 0);
    remote(el, '0:1', 'under');
    await el.updateComplete;
    expect(status(el)).toBe('A1: Title, merged A1 to C1, hides 1 value');
    expect(at(el, 0, 0)!.querySelector('.ls-hides-mark')).not.toBeNull();
    expect(at(el, 0, 0)!.querySelector('.ls-object-label')!.textContent).toBe(', hides 1 value');
    // Clearing the cell leaves what nobody saw
    await press(el, 'Delete');
    expect([raw(el, '0:0'), raw(el, '0:1')]).toEqual(['', 'under']);
    expect(el.unmergeSelection()).toBe(true);
    await el.updateComplete;
    expect(at(el, 0, 1)!.textContent).toContain('under');
  });

  it('gives its value as a heading to every column it covers', async () => {
    const el = await withTitle();
    el.headerRow = 0;
    await go(el, 2, 2);
    expect(el.describeCell()).toMatch(/^C3, Title: 6/);
  });

  it('has the comment and the rule of its first cell', async () => {
    const el = await withTitle();
    el.addComment({ row: 0, col: 0 }, 'Hi');
    el.addValidation({ ranges: [range(0, 0, 0, 0)], type: 'list', formula1: '="Title,Other"' });
    await go(el, 0, 0);
    expect(at(el, 0, 0)!.querySelector('.ls-comment-mark')).not.toBeNull();
    expect(at(el, 0, 0)!.querySelector('.ls-choice-button')).not.toBeNull();
    expect(status(el)).toContain('1 comment');
    await press(el, 'ArrowDown', { altKey: true });
    await vi.waitFor(() => expect(el.shadowRoot!.querySelector('.ls-choice-picker')).not.toBeNull());
  });

  it('takes the focus of a cell it covers, also when somebody else merges', async () => {
    const el = await mount(CELLS);
    await go(el, 1, 1);
    at(el, 1, 1)!.focus();
    const { id: sheet } = el.getWorkbook().sheets[0];
    el.applyRemote({ id: 'other:1', sequenced: false, applied: true, source: 'user', ops: [{ type: 'setObject', sheet, list: 'merges', object: { id: 'm', range: range(1, 0, 2, 1) } }] });
    await el.updateComplete;
    await el.updateComplete;
    expect(el.shadowRoot!.activeElement).toBe(at(el, 1, 0));
    expect(status(el)).toBe('A2: 1, merged A2 to B3, hides 3 values');
  });

  it('has the conditional format of its first cell', async () => {
    const el = await withTitle();
    el.addConditionalFormat({ range: range(0, 0, 0, 0), condition: { type: 'formula', formula: '=TRUE' }, format: { backgroundColor: '#ff0000' } });
    await el.updateComplete;
    expect(at(el, 0, 0)!.style.backgroundColor).toBe('rgb(255, 0, 0)');
  });

  it('stops a spill, and says why', async () => {
    const el = await withTitle({ '3:0': '=SEQUENCE(3)' });
    el.mergeCells(range(4, 0, 4, 1));
    await go(el, 3, 0);
    expect(status(el)).toBe('A4: #SPILL!, the result is blocked by merged cells');
  });
});

describe('moving', () => {
  it('leaves a merged cell in the column it was entered from', async () => {
    const el = await withTitle();
    await go(el, 1, 1);
    await press(el, 'ArrowUp');
    expect([active(el), selected(el)]).toEqual(['0:0', '0:0-0:2']);
    await press(el, 'ArrowDown');
    expect([active(el), selected(el)]).toEqual(['1:1', '1:1-1:1']);
    await press(el, 'ArrowUp');
    await press(el, 'ArrowRight');
    expect(active(el)).toBe('0:3');
    await press(el, 'ArrowLeft');
    expect(active(el)).toBe('0:0');
  });

  it('jumps from its far edge', async () => {
    const el = await withTitle({ ...CELLS, '0:5': 'far' });
    await go(el, 0, 0);
    await press(el, 'ArrowRight', { ctrlKey: true });
    expect(active(el)).toBe('0:5');
    await press(el, 'ArrowLeft', { ctrlKey: true });
    expect(active(el)).toBe('0:0');
    await press(el, 'End');
    expect(active(el)).toBe('0:7');
  });

  it('grows a selection until it cuts no merge', async () => {
    const el = await withTitle();
    await go(el, 1, 1);
    await press(el, 'ArrowUp', { shiftKey: true });
    expect(selected(el)).toBe('0:0-1:2');
    expect(status(el)).toContain('2 rows');
    await press(el, 'ArrowDown', { shiftKey: true });
    expect(selected(el)).toBe('1:1-1:1');
    // Whole columns stay what they are
    await press(el, ' ', { ctrlKey: true });
    expect(selected(el)).toBe('0:1-19:1');
  });

  it('goes over it with Enter after an edit', async () => {
    const el = await mount(CELLS);
    el.mergeCells(range(1, 0, 3, 0));
    await type(el, 1, 0, 'x');
    expect(active(el)).toBe('4:0');
  });

  it('picks it as one cell in a formula', async () => {
    const el = await withTitle();
    await go(el, 1, 4);
    await press(el, '=');
    const editor = el.shadowRoot!.querySelector<HTMLInputElement>('#editor')!;
    const arrow = async (key: string) => {
      editor.dispatchEvent(new KeyboardEvent('keydown', { key, bubbles: true, composed: true, cancelable: true }));
      await el.updateComplete;
    };
    editor.value = '=';
    editor.setSelectionRange(1, 1);
    for (const key of ['ArrowUp', 'ArrowLeft', 'ArrowLeft']) await arrow(key);
    expect(editor.value).toBe('=A1');
    await arrow('ArrowDown');
    expect(editor.value).toBe('=C2');
  });
});

describe('commands', () => {
  it('merge and center, and undo brings everything back', async () => {
    const el = await mount({ '1:1': { rawValue: 'x', format: { bold: true } } });
    const before = el.getWorkbook();
    await go(el, 0, 0, 1, 2);
    expect(await el.mergeSelection('center')).toBe(true);
    await el.updateComplete;
    expect(merged(el)).toEqual(['0:0-1:2']);
    expect(el.getData().get('0:0')).toMatchObject({ rawValue: 'x', format: { bold: true, textAlign: 'center' } });
    expect(active(el)).toBe('0:0');
    expect(said(el)).toBe('Merged A1 to C2');
    await thereAndBack(el, before);
    await press(el, 'z', { ctrlKey: true });
    expect(said(el)).toBe('Undone: merged cells');
  });

  it('ask first when values would be lost, and can be left', async () => {
    const el = await mount(CELLS);
    await go(el, 1, 0, 2, 2);
    const asked = el.mergeSelection('cells');
    let dialog = await openDialog<Y11nMergeDialog>(el, 'y11n-merge-dialog');
    expect(await asked).toBe(true);
    const box = dialog.shadowRoot!.querySelector('[role="alertdialog"]')!;
    expect(box.getAttribute('aria-modal')).toBe('true');
    expect(box.textContent).toContain('5 other values will be cleared');
    expect(dialog.shadowRoot!.activeElement!.id).toBe('merge-cancel');
    dialog.shadowRoot!.querySelector<HTMLElement>('#merge-cancel')!.click();
    await el.updateComplete;
    expect(merged(el)).toEqual([]);
    expect(said(el)).toBe('The cells were not changed');
    void el.mergeSelection('across');
    dialog = await openDialog<Y11nMergeDialog>(el, 'y11n-merge-dialog');
    expect(dialog.shadowRoot!.textContent).toContain('4 other values will be cleared');
    dialog.shadowRoot!.querySelector<HTMLElement>('#merge-confirm')!.click();
    await el.updateComplete;
    expect(merged(el)).toEqual(['1:0-1:2', '2:0-2:2']);
    expect([raw(el, '1:0'), raw(el, '1:1'), raw(el, '2:0')]).toEqual(['1', '', '4']);
    expect(said(el)).toBe('Merged the cells of 2 rows');
  });

  it('can be refused by the page, which is told what goes', async () => {
    const el = await mount(CELLS);
    const details: BeforeMergeChangeDetail[] = [];
    el.addEventListener('before-merge-change', (e) => {
      details.push((e as CustomEvent<BeforeMergeChangeDetail>).detail);
      e.preventDefault();
    });
    const changes = vi.fn();
    el.addEventListener('merge-change', changes);
    await go(el, 0, 0, 0, 2);
    expect(await el.mergeSelection()).toBe(false);
    expect(details).toEqual([{ action: 'merge', sheet: 'Sheet1', range: range(0, 0, 0, 2), cleared: 0 }]);
    expect(changes).not.toHaveBeenCalled();
    el.mergeCells(range(0, 0, 0, 2));
    expect(changes).toHaveBeenCalledOnce();
    expect(el.unmergeSelection()).toBe(false);
    expect(details[1].action).toBe('unmerge');
  });

  it('say why there is nothing to do', async () => {
    const el = await mount(CELLS);
    await go(el, 5, 5);
    expect(await el.mergeSelection()).toBe(false);
    await el.updateComplete;
    expect(said(el)).toBe('Select more than one cell to merge');
    expect(el.unmergeSelection()).toBe(false);
    await el.updateComplete;
    expect(said(el)).toBe('There are no merged cells here');
    el.addTable(range(1, 0, 3, 2), { name: 'Numbers' });
    await go(el, 0, 0, 1, 1);
    expect(await el.mergeSelection()).toBe(false);
    await el.updateComplete;
    expect(said(el)).toContain('The table Numbers is here');
    expect(() => el.mergeCells(range(0, 0, 1, 1))).toThrow(RangeError);
    expect(() => el.mergeCells(range(0, 0, 0, 0))).toThrow('the range is a single cell');
    expect(() => el.mergeCells(range(0, 0, 0, 1), 'down' as never)).toThrow('"down" is no way to merge');
    expect(() => el.mergeCells(range(0, 0, 0, 99))).toThrow(RangeError);
  });

  it('keep off a protected sheet and a read-only grid', async () => {
    const el = await withTitle();
    await go(el, 1, 0, 1, 1);
    expect(el.isCommandAllowed('merge')).toBe(true);
    el.setSheetProtection('Sheet1', {});
    expect(el.isCommandAllowed('merge')).toBe(false);
    expect(await el.mergeSelection()).toBe(false);
    expect(el.unmergeSelection()).toBe(false);
    el.setSheetProtection('Sheet1', null);
    el.readOnly = true;
    expect(await el.mergeSelection()).toBe(false);
    expect(merged(el)).toEqual(['0:0-0:2']);
  });

  it('are locked as their first cell is', async () => {
    const el = await withTitle();
    el.setCellsUnlocked(range(0, 0, 0, 0), true);
    el.setSheetProtection('Sheet1', {});
    await type(el, 0, 0, 'mine');
    expect(raw(el, '0:0')).toBe('mine');
    expect(at(el, 0, 0)!.getAttribute('aria-readonly')).toBe('false');
  });
});

describe('copying and pasting', () => {
  it('brings merged cells along, in one step', async () => {
    const el = await withTitle();
    const before = el.getWorkbook();
    await go(el, 0, 0, 1, 2);
    await el.copy();
    expect(html).toContain('<td colspan="3"');
    expect(text).toBe('Title\t\t\n1\t2\t3');
    await go(el, 6, 1);
    await el.paste();
    expect(merged(el)).toEqual(['0:0-0:2', '6:1-6:3']);
    expect([raw(el, '6:1'), raw(el, '7:3')]).toEqual(['Title', '3']);
    el.undo();
    expect(el.getWorkbook()).toEqual(before);
  });

  it('takes them from HTML, and turns them with the rest', async () => {
    const el = await mount({});
    html = '<table><tr><td rowspan="2">a</td><td colspan="2">b</td></tr><tr><td>c</td><td>d</td></tr></table>';
    text = 'a\tb\t\n\tc\td';
    await go(el, 0, 0);
    await el.paste();
    expect(merged(el)).toEqual(['0:0-1:0', '0:1-0:2']);
    expect([raw(el, '0:0'), raw(el, '0:1'), raw(el, '1:1'), raw(el, '1:2')]).toEqual(['a', 'b', 'c', 'd']);
    await go(el, 5, 0);
    await el.paste({ transpose: true });
    expect(merged(el).slice(2)).toEqual(['5:0-5:1', '6:0-7:0']);
  });

  it('moves them with a cut', async () => {
    const el = await withTitle();
    await go(el, 0, 0);
    await el.cut();
    expect(merged(el)).toEqual(['0:0-0:2']);
    await go(el, 5, 0);
    await el.paste();
    expect(merged(el)).toEqual(['5:0-5:2']);
    expect([raw(el, '0:0'), raw(el, '5:0')]).toEqual(['', 'Title']);
  });

  it('refuses to write over a part, and replaces a whole', async () => {
    const el = await withTitle();
    await go(el, 1, 0, 2, 1);
    await el.copy();
    await go(el, 0, 3);
    await go(el, 0, 0);
    await el.paste();
    await el.updateComplete;
    expect(said(el)).toBe('This would change a part of merged cells: A1 to C1. Unmerge them first');
    expect(raw(el, '0:0')).toBe('Title');
    await go(el, 1, 0, 2, 2);
    await el.copy();
    await go(el, 0, 0);
    await el.paste();
    expect(merged(el)).toEqual([]);
    expect(raw(el, '0:2')).toBe('3');
  });

  it('puts one value, or values alone, into merged cells that stay', async () => {
    const el = await mount({ '5:0': '7', '6:0': '8', '5:1': '9' });
    el.mergeCells(range(0, 0, 1, 2), 'across');
    await go(el, 5, 0);
    await el.copy();
    await go(el, 0, 0);
    await el.paste();
    expect(raw(el, '0:0')).toBe('7');
    await go(el, 5, 0, 6, 0);
    await el.copy();
    await go(el, 0, 0);
    await el.paste({ mode: 'values' });
    expect([raw(el, '0:0'), raw(el, '1:0')]).toEqual(['7', '8']);
    await go(el, 5, 0, 5, 1);
    await el.copy();
    await go(el, 0, 0);
    await el.paste({ mode: 'values' });
    await el.updateComplete;
    expect(said(el)).toContain('A1 to C1');
    expect(merged(el)).toEqual(['0:0-0:2', '1:0-1:2']);
  });
});

describe('undo and redo of what brings something along', () => {
  type Along = [name: string, what: string, bring: (el: Y11nSpreadsheet) => unknown, mode?: PasteSpecialOptions['mode']];
  const merge = (el: Y11nSpreadsheet) => el.mergeCells(range(0, 0, 0, 1));
  const rule = (el: Y11nSpreadsheet) => el.addValidation({ ranges: [range(0, 0, 0, 0)], type: 'whole', operator: 'greaterThan', formula1: '=0' });
  const comment = (el: Y11nSpreadsheet) => el.addComment({ row: 0, col: 0 }, 'Why?');
  const cases: Along[] = [
    ['merged cells', 'paste', merge],
    ['a rule', 'paste', rule],
    ['a comment', 'paste', comment],
    ['a rule alone', 'data validation', rule, 'validation'],
    ['a comment alone', 'Comments', comment, 'comments'],
  ];

  it.each(cases)('names the paste: %s', async (_, what, bring, mode = 'all') => {
    const el = await mount({ '0:0': '5' });
    bring(el);
    await go(el, 0, 0, 0, 1);
    await el.copy();
    await go(el, 4, 0);
    await el.paste({ mode });
    await press(el, 'z', { ctrlKey: true });
    expect(said(el)).toBe(`Undone: ${what}`);
    expect(raw(el, '4:0')).toBe('');
    await press(el, 'y', { ctrlKey: true });
    expect(said(el)).toBe(`Redone: ${mode === 'comments' ? 'comment on A5' : what}`);
  });

  it.each([
    ['down', { ctrlKey: true, code: 'KeyD' }],
    ['a series', { ctrlKey: true, altKey: true, code: 'KeyD' }],
  ])('names the fill: %s', async (_, keys) => {
    const el = await mount({ '0:0': '5' });
    merge(el);
    await go(el, 0, 0, 3, 1);
    await press(el, 'd', keys);
    expect(merged(el).length).toBe(4);
    await press(el, 'z', { ctrlKey: true });
    expect(said(el)).toBe('Undone: fill');
    await press(el, 'y', { ctrlKey: true });
    expect(said(el)).toBe('Redone: fill');
  });
});

describe('fills', () => {
  it('repeat merged cells, which count as one in a series', async () => {
    const el = await mount({ '0:0': 'Item 1', '2:0': 'Item 2' });
    el.mergeCells(range(0, 0, 1, 0));
    el.mergeCells(range(2, 0, 3, 0));
    const before = el.getWorkbook();
    await go(el, 0, 0, 7, 0);
    await press(el, 'd', { ctrlKey: true, altKey: true, code: 'KeyD' });
    expect(merged(el)).toEqual(['0:0-1:0', '2:0-3:0', '4:0-5:0', '6:0-7:0']);
    expect([raw(el, '4:0'), raw(el, '5:0'), raw(el, '6:0')]).toEqual(['Item 3', '', 'Item 4']);
    el.undo();
    expect(el.getWorkbook()).toEqual(before);
  });

  it('go down from a merged row, and into merged cells alone', async () => {
    const el = await withTitle();
    await go(el, 0, 0, 2, 2);
    await press(el, 'd', { ctrlKey: true, code: 'KeyD' });
    expect(merged(el)).toEqual(['0:0-0:2', '1:0-1:2', '2:0-2:2']);
    expect([raw(el, '1:0'), raw(el, '1:1')]).toEqual(['Title', '']);
    el.undo();
    el.mergeCells(range(5, 0, 6, 0));
    await go(el, 5, 0);
    await press(el, 'd', { ctrlKey: true, code: 'KeyD' });
    expect(raw(el, '5:0')).toBe('');
    remote(el, '4:0', 'above');
    await press(el, 'd', { ctrlKey: true, code: 'KeyD' });
    expect(raw(el, '5:0')).toBe('above');
    expect(merged(el)).toContain('5:0-6:0');
  });

  it('refuse a part of merged cells', async () => {
    const el = await mount(CELLS);
    el.mergeCells(range(2, 1, 2, 2));
    await go(el, 1, 0, 2, 1);
    // Grown to C3: A2:C2 goes into A3:C3, whose merge is whole
    expect(selected(el)).toBe('1:0-2:2');
    el.mergeCells(range(3, 1, 4, 1));
    await go(el, 0, 1, 3, 1);
    expect(selected(el)).toBe('0:1-4:2');
    await go(el, 1, 1);
    await press(el, 'd', { ctrlKey: true, code: 'KeyD' });
    expect(raw(el, '1:1')).toBe('');
  });

  it('write what is entered with Ctrl+Enter once in each', async () => {
    const el = await withTitle();
    await go(el, 0, 0, 1, 2);
    await press(el, 'F2');
    const editor = el.shadowRoot!.querySelector<HTMLInputElement>('#editor')!;
    editor.value = 'x';
    editor.dispatchEvent(new Event('input', { bubbles: true }));
    editor.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', ctrlKey: true, bubbles: true, composed: true, cancelable: true }));
    await el.updateComplete;
    expect([raw(el, '0:0'), raw(el, '0:1'), raw(el, '1:2')]).toEqual(['x', '', 'x']);
    expect(said(el)).toContain('4 cells');
  });
});

describe('sorting', () => {
  it('is refused over merged rows, by its name', async () => {
    const el = await mount(CELLS);
    el.mergeCells(range(2, 0, 3, 0));
    await go(el, 1, 0, 3, 2);
    expect(el.sortSelection('descending')).toBe(false);
    await el.updateComplete;
    expect(said(el)).toContain('Can’t sort: A3 to A4 are merged');
    expect(el.sort(range(1, 0, 3, 2), { col: 1, direction: 'descending' })).toBe(false);
  });

  it('works where every row is merged alike', async () => {
    const el = await mount({ '0:0': '1', '0:2': 'a', '1:0': '3', '1:2': 'b', '2:0': '2', '2:2': 'c' });
    el.mergeCells(range(0, 0, 2, 1), 'across');
    expect(el.sort(range(0, 0, 2, 2), { col: 0, direction: 'descending' })).toBe(true);
    expect([raw(el, '0:0'), raw(el, '1:0'), raw(el, '2:0'), raw(el, '0:2')]).toEqual(['3', '2', '1', 'b']);
    expect(merged(el)).toEqual(['0:0-0:1', '1:0-1:1', '2:0-2:1']);
  });
});

describe('formats', () => {
  it('go to the first cell, and lines around them all', async () => {
    const el = await withTitle();
    await go(el, 0, 0);
    el.toggleFormat('bold');
    el.setSelectionBorders('all');
    const data = el.getData();
    expect(data.get('0:0')!.format).toMatchObject({ bold: true });
    expect(data.get('0:1')?.format?.bold).toBeUndefined();
    expect(data.get('0:1')?.format?.borders?.left).toBeUndefined();
    expect(data.get('0:2')?.format?.borders?.right).toBeDefined();
    await el.updateComplete;
    expect(at(el, 0, 0)!.style.borderRight).not.toBe('');
    expect(at(el, 0, 0)!.style.borderBottom).not.toBe('');
    expect(el.getSelectionFormat?.()).toMatchObject({ bold: true });
    // They are there again when it is taken apart
    el.unmergeSelection();
    await el.updateComplete;
    expect(at(el, 0, 2)!.style.borderRight).not.toBe('');
    expect(at(el, 0, 0)!.style.borderRight).toBe('');
  });
});

it('keep a table away, by their name', async () => {
  const el = await withTitle();
  await go(el, 0, 0, 2, 2);
  void el.openTableDialog();
  const dialog = await openDialog(el, 'y11n-table-dialog');
  dialog.shadowRoot!.querySelector<HTMLElement>('button.primary, button[type="submit"]')!.click();
  await dialog.updateComplete;
  await el.updateComplete;
  expect(dialog.shadowRoot!.textContent).toContain('The cells A1:C1 are merged');
  expect(el.getTables()).toEqual([]);
});

describe('the menu', () => {
  const entries = async (el: Y11nSpreadsheet) => {
    await press(el, 'F10', { shiftKey: true });
    const menu = await openDialog(el, 'y11n-menu');
    const why = (i: Element) => menu.shadowRoot!.getElementById(i.getAttribute('aria-describedby') ?? '')?.textContent;
    const items = [...menu.shadowRoot!.querySelectorAll('[role="menuitem"]')].map((i) => i.textContent!.trim().replace(/\s+/g, ' ') + (i.ariaDisabled ?? i.getAttribute('aria-disabled') ? ` (${why(i)})` : ''));
    el.shadowRoot!.querySelector<HTMLElement>('y11n-menu')!.dispatchEvent(new CustomEvent('dialog-close'));
    await el.updateComplete;
    return items.filter((i) => /merge/i.test(i));
  };

  it('offers what the selection can be', async () => {
    const el = await withTitle();
    await go(el, 5, 5);
    const [many, none] = [' (Select more than one cell to merge)', ' (There are no merged cells here)'];
    expect(await entries(el)).toEqual([`Merge & center${many}`, `Merge cells${many}`, `Unmerge cells${none}`]);
    await go(el, 5, 5, 6, 6);
    expect(await entries(el)).toEqual(['Merge & center', 'Merge cells', 'Merge across', `Unmerge cells${none}`]);
    await go(el, 0, 0);
    expect(await entries(el)).toEqual([`Merge & center${many}`, `Merge cells${many}`, 'Unmerge cells']);
    remote(el, '0:1', 'under');
    await go(el, 0, 0, 1, 0);
    expect(await entries(el)).toEqual(['Merge & center', 'Merge cells', 'Merge across', 'Unmerge to show']);
  });
});

it('is drawn from outside the view when it reaches into it', async () => {
  const el = await mount({ '0:0': 'Long' });
  el.rows = 200;
  await el.updateComplete;
  el.mergeCells(range(0, 1, 99, 1));
  const grid = el.shadowRoot!.querySelector<HTMLElement>('.ls-grid')!;
  await go(el, 80, 3);
  Object.defineProperty(grid, 'scrollTop', { value: 80 * 28, writable: true });
  grid.dispatchEvent(new Event('scroll'));
  await el.updateComplete;
  expect(at(el, 0, 1)!.style.height).toBe('2800px');
  expect(at(el, 20, 0)).toBeNull();
  expect(cellEl(el, '0:1').getAttribute('aria-rowspan')).toBe('100');
});

describe('the focus on a merged cell', () => {
  const ops = (el: Y11nSpreadsheet, ...list: object[]) => {
    const { id: sheet } = el.getWorkbook().sheets[0];
    el.applyRemote({ id: `ann:${++sent}`, sequenced: true, ops: list.map((op) => ({ sheet, ...op })) } as never);
  };
  let sent = 0;
  const hidden = (el: Y11nSpreadsheet, axis: 'row' | 'col', ...ranges: Array<[number, number]>) => ops(el, { type: 'setHidden', axis, ranges });
  const focus = (el: Y11nSpreadsheet) => {
    const { row, col } = (el.shadowRoot!.activeElement as HTMLElement | null)?.dataset ?? {};
    return `${row}:${col}`;
  };
  /** B2:C3 merged, and the focus on it. */
  const onMerge = async () => {
    const el = await mount({ '1:1': 'merged', '3:0': 'end' });
    el.mergeCells(range(1, 1, 2, 2));
    await go(el, 1, 1);
    el.focus();
    expect(focus(el)).toBe('1:1');
    return el;
  };

  it.each<[string, (el: Y11nSpreadsheet) => void, string]>([
    ['the host hides its first row', (el) => el.hideRows(1), '2:1'],
    ['the host hides its first column', (el) => el.hideColumns(1), '1:2'],
    ['a co-editor hides its first row', (el) => hidden(el, 'row', [1, 1]), '2:1'],
    ['a co-editor hides its first column', (el) => hidden(el, 'col', [1, 1]), '1:2'],
    ['a co-editor hides all of its rows', (el) => hidden(el, 'row', [1, 2]), '3:1'],
    ['a co-editor takes it apart', (el) => ops(el, { type: 'removeObject', list: 'merges', id: el.getWorkbook().sheets[0].merges![0].id }), '1:1'],
    ['a co-editor inserts a row over it', (el) => ops(el, { type: 'structure', kind: 'insert', axis: 'row', index: 0, count: 1 }), '2:1'],
    ['a co-editor deletes its first row', (el) => ops(el, { type: 'structure', kind: 'delete', axis: 'row', index: 1, count: 1 }), '1:1'],
    ['rows are frozen in it', (el) => el.freezePanes(2, 2), '1:1'],
    ['a filter hides its rows', (el) => el.setFilter(range(0, 0, 3, 0), [{ col: 0, values: ['end'] }]), '3:1'],
  ])('stays when %s', async (_what, act, at) => {
    const el = await onMerge();
    act(el);
    await el.updateComplete;
    await el.updateComplete;
    expect(focus(el)).toBe(at);
    expect(active(el)).toBe(at);
  });

  it('stays when what was hidden is shown again, and when that is undone', async () => {
    const el = await onMerge();
    hidden(el, 'row', [1, 1]);
    await el.updateComplete;
    hidden(el, 'row');
    await el.updateComplete;
    expect(focus(el)).toBe('1:1');
    hidden(el, 'col', [1, 1]);
    await el.updateComplete;
    hidden(el, 'col');
    await el.updateComplete;
    expect(focus(el)).toBe('1:1');
  });

  it('goes to a cell that is shown when it is taken apart with its first row hidden', async () => {
    const el = await onMerge();
    hidden(el, 'row', [1, 1]);
    await el.updateComplete;
    ops(el, { type: 'removeObject', list: 'merges', id: el.getWorkbook().sheets[0].merges![0].id });
    await el.updateComplete;
    await el.updateComplete;
    expect(focus(el)).toBe('2:1');
    expect(active(el)).toBe('2:1');
  });
});
