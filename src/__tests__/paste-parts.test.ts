// @vitest-environment jsdom
/**
 * What comes along with pasted and filled cells: validation rules, comments
 * and merges. Which cells get it (locks, whose comments), when a cut moves
 * it, what the page can veto, and undo.
 */
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import '../y11n-spreadsheet.js';
import type { Y11nSpreadsheet } from '../y11n-spreadsheet.js';
import type { BeforeCommentChangeDetail, BeforeMergeChangeDetail, BeforeValidationChangeDetail, SheetComment } from '../types.js';
import { go, mount, press, range, raw, said, type } from './object-helpers.js';

const ANN = { id: 'u1', name: 'Ann' };
const BO = { id: 'u2', name: 'Bo' };
const at = (row: number, col: number) => ({ row, col });

let el: Y11nSpreadsheet;
let html: string | null;
let text: string;
/** Whether the page may read the clipboard; otherwise the `paste` event of Ctrl+V brings what is on it */
let readable = true;
const WAYS = ['clipboard read', 'paste event'];

beforeEach(() => {
  document.body.innerHTML = '';
  html = null;
  text = '';
  Object.defineProperty(navigator, 'clipboard', {
    configurable: true,
    value: {
      readText: async () => (readable ? text : Promise.reject(new Error('NotAllowedError'))),
      read: async () => {
        if (html === null || !readable) throw new Error('no HTML');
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
  Reflect.deleteProperty(navigator, 'clipboard');
  vi.unstubAllGlobals();
});

async function grid(cells: Parameters<typeof mount>[0]): Promise<void> {
  el = await mount(cells);
  el.currentUser = ANN;
}

async function copy(from: [number, number, number?, number?], how: 'copy' | 'cut' = 'copy'): Promise<void> {
  await go(el, ...from);
  await el[how]();
}
async function pasteByKeys(): Promise<void> {
  await press(el, 'v', { ctrlKey: true });
  const given = { getData: (type: string) => (type === 'text/html' ? (html ?? '') : text) };
  el.shadowRoot!.querySelector('.ls-grid')!.dispatchEvent(Object.assign(new Event('paste', { bubbles: true }), { clipboardData: given }));
  for (let i = 0; i < 5; i++) await new Promise((resolve) => setTimeout(resolve));
}
async function paste(row: number, col: number, options?: Parameters<Y11nSpreadsheet['paste']>[0]): Promise<void> {
  await go(el, row, col);
  if (readable || options) await el.paste(options);
  else await pasteByKeys();
  await el.updateComplete;
}

const free = (rawValue = '') => ({ rawValue, unlocked: true as const });
const whole = (r: number, c: number, r2 = r, c2 = c) => ({ ranges: [range(r, c, r2, c2)], type: 'whole' as const, formula1: '=1', formula2: '=10' });
const text2 = (r: number, c: number) => ({ ranges: [range(r, c, r, c)], type: 'textLength' as const, operator: 'lessThanOrEqual' as const, formula1: '=3' });
/** The type of the rule in each of some cells */
const rules = (...cells: Array<[number, number]>) =>
  cells.map(([row, col]) => el.getValidations().find((v) => v.ranges.some((r) => row >= r.start.row && row <= r.end.row && col >= r.start.col && col <= r.end.col))?.type ?? null);
const threads = (sheet = 'Sheet1') => el.getComments(sheet).map((c) => `${c.cell.row}:${c.cell.col} ${c.text}`).sort();
const merged = (sheet = 'Sheet1') => el.getMergedRanges(sheet).map(({ start, end }) => `${start.row}:${start.col}-${end.row}:${end.col}`);
const veto = (name: string, when: (detail: never) => boolean = () => true) => el.addEventListener(name, (e) => when((e as CustomEvent).detail as never) && e.preventDefault());

describe.each(WAYS)('locked cells (%s)', (way) => {
  beforeEach(() => void (readable = way === WAYS[0]));

  it.each(['all', 'validation'] as const)('keep their rules on a protected sheet when pasting %s', async (mode) => {
    await grid({ '0:0': free('5'), '1:0': '7', '2:0': free('6'), '0:2': free(), '1:2': 'abc', '2:2': free() });
    el.addValidation(whole(0, 0, 1, 0));
    el.addValidation(text2(1, 2));
    el.addValidation(text2(2, 2));
    el.setSheetProtection('Sheet1', {});
    await copy([0, 0, 2, 0]);
    await paste(0, 2, { mode });
    // C2 is locked; C3 is not, and gets what A3 has: nothing, when only rules are pasted
    expect(rules([0, 2], [1, 2], [2, 2])).toEqual(['whole', 'textLength', mode === 'all' ? 'textLength' : null]);
    expect(raw(el, '1:2')).toBe('abc');
    expect(said(el)).toContain('1 locked cell was not changed');
  });

  it('that are read-only keep their rule and get no comment with a paste', async () => {
    await grid({ '0:0': '5', '0:2': { rawValue: 'abc', readOnly: true } });
    el.addValidation(whole(0, 0));
    el.addValidation(text2(0, 2));
    el.addComment(at(0, 0), 'Hm');
    await copy([0, 0]);
    await paste(0, 2);
    expect([rules([0, 2]), threads(), raw(el, '0:2')]).toEqual([['textLength'], ['0:0 Hm'], 'abc']);
    await paste(0, 2, { mode: 'validation' });
    expect(rules([0, 2])).toEqual(['textLength']);
  });

  it.each(['all', 'validation'] as const)('do not keep the user from undoing what was pasted beside them (%s)', async (mode) => {
    await grid({ '0:0': free('5'), '0:1': free('6'), '3:0': 'locked' });
    el.addValidation(whole(0, 0, 3, 0));
    el.addValidation(text2(0, 1));
    el.setSheetProtection('Sheet1', {});
    const before = el.getWorkbook();
    await type(el, 0, 0, '4');
    await copy([0, 0]);
    await paste(0, 1, { mode });
    expect(rules([0, 0], [0, 1])).toEqual(['whole', 'whole']);
    expect(el.isCommandAllowed('undo')).toBe(true);
    expect(el.undo()).toBe(true);
    expect(rules([0, 0], [0, 1])).toEqual(['whole', 'textLength']);
    expect(el.redo()).toBe(true);
    expect(rules([0, 1])).toEqual(['whole']);
    expect([el.undo(), el.undo()]).toEqual([true, true]);
    expect(el.getWorkbook()).toEqual(before);
  });

  it('may be commented on where the protection says so, but keep their comments in an ordinary paste', async () => {
    await grid({ '0:0': free('5'), '0:1': 'locked' });
    el.addComment(at(0, 0), 'New');
    el.addComment(at(0, 1), 'Old');
    el.setSheetProtection('Sheet1', { allowComments: true });
    await copy([0, 0]);
    await paste(0, 1);
    expect([threads(), raw(el, '0:1')]).toEqual([['0:0 New', '0:1 Old'], 'locked']);
    await paste(0, 1, { mode: 'comments' });
    expect(threads()).toEqual(['0:0 New', '0:1 New']);
    expect(el.undo()).toBe(true);
    expect(threads()).toEqual(['0:0 New', '0:1 Old']);
  });

  it('keep the user from undoing over their rules', async () => {
    await grid({ '0:0': free('5'), '0:1': free('6') });
    el.addValidation(whole(0, 0));
    el.setSheetProtection('Sheet1', {});
    await copy([0, 0]);
    await paste(0, 1);
    // Not a change of protection by code, which clears the history
    const cell = (el as unknown as { _internalData: Map<string, { unlocked?: boolean }> })._internalData.get('0:1')!;
    delete cell.unlocked;
    expect([el.undo(), el.isCommandAllowed('undo')]).toEqual([false, false]);
    await el.updateComplete;
    expect(said(el)).toBe('Cannot undo: Sheet1 is protected');
  });

  it('keep the comments and merges of the sheet they were cut from', async () => {
    await grid({ '0:0': free('5'), '1:0': free('6') });
    el.addComment(at(0, 0), 'Hm');
    el.mergeCells(range(1, 0, 1, 1));
    el.setSheetProtection('Sheet1', {});
    await copy([0, 0, 1, 1], 'cut');
    el.addSheet('Other');
    el.activeSheet = 'Other';
    await paste(0, 0);
    expect([threads(), merged()]).toEqual([['0:0 Hm'], ['1:0-1:1']]);
    expect([threads('Other'), merged('Other')]).toEqual([['0:0 Hm'], ['1:0-1:1']]);
  });

  it('are not put under merged cells', async () => {
    await grid({ '0:0': 'Title', '3:1': { rawValue: 'keep', readOnly: true }, '5:0': { rawValue: 'keep', readOnly: true }, '7:0': 'x', '7:1': { rawValue: '', readOnly: true } });
    el.mergeCells(range(0, 0, 0, 2));
    await copy([0, 0]);
    await paste(3, 0);
    expect([merged(), raw(el, '3:0'), raw(el, '3:1')]).toEqual([['0:0-0:2'], 'Title', 'keep']);
    expect(said(el)).toContain('A4 to C4 were not merged: there are locked cells');
    await paste(5, 0);
    expect([merged(), raw(el, '5:0')]).toEqual([['0:0-0:2'], 'keep']);
    // Empty ones lose nothing, as when the cells are merged directly
    await paste(7, 0);
    expect([merged(), raw(el, '7:0')]).toEqual([['0:0-0:2', '7:0-7:2'], 'Title']);
  });

  it('are not put under merged cells by a fill', async () => {
    await grid({ '0:0': 'Title', '1:1': { rawValue: 'keep', readOnly: true } });
    el.mergeCells(range(0, 0, 0, 2));
    await go(el, 0, 0, 2, 2);
    await press(el, 'd', { ctrlKey: true, code: 'KeyD' });
    expect([merged(), raw(el, '1:0'), raw(el, '1:1'), raw(el, '2:0')]).toEqual([['0:0-0:2', '2:0-2:2'], 'Title', 'keep', 'Title']);
    expect(said(el)).toContain('A2 to C2 were not merged');
  });

  it('get no merges on a protected sheet, which is said', async () => {
    await grid({ '0:0': 'Title', '3:0': free(), '3:1': free() });
    el.mergeCells(range(0, 0, 0, 1));
    el.setSheetProtection('Sheet1', {});
    await copy([0, 0]);
    await paste(3, 0);
    expect([merged(), raw(el, '3:0')]).toEqual([['0:0-0:1'], 'Title']);
    expect(said(el)).toContain('The cells were not merged: Sheet1 is protected');
  });
});

describe.each(WAYS)('after something was copied elsewhere (%s)', (way) => {
  beforeEach(() => void (readable = way === WAYS[0]));

  it.each(['copy', 'cut'] as const)('a %s of the grid is not pasted', async (how) => {
    await grid({ '0:0': 'mine' });
    await copy([0, 0], how);
    text = 'other';
    html = '<table><tr><td>other<td>too</table>';
    await paste(2, 0);
    expect([raw(el, '0:0'), raw(el, '2:0'), raw(el, '2:1')]).toEqual([how === 'cut' ? '' : 'mine', 'other', 'too']);
  });

  it('text with the same words is not the cell that was cut', async () => {
    await grid({ '0:0': '=1+1' });
    await copy([0, 0], 'cut');
    html = null;
    await paste(2, 0);
    // Without HTML there is no telling where the clipboard can be read but not its HTML
    expect(raw(el, '2:0')).toBe(way === WAYS[0] ? '=1+1' : '2');
  });

  it('a copy of the grid is pasted as often as it is on the clipboard', async () => {
    await grid({ '0:0': '1', '0:1': '=A1+1' });
    await copy([0, 1]);
    await paste(2, 1);
    await paste(3, 1);
    expect([raw(el, '2:1'), raw(el, '3:1')]).toEqual(['=A3+1', '=A4+1']);
  });
});

it('pasting from a menu, where nothing tells what is on the clipboard, gives what was copied in the grid', async () => {
  readable = false;
  await grid({ '0:0': '1', '0:1': '=A1+1' });
  await copy([0, 1]);
  await go(el, 2, 1);
  await el.paste();
  expect(raw(el, '2:1')).toBe('=A3+1');
});

describe.each(WAYS)('a cut (%s)', (way) => {
  beforeEach(() => void (readable = way === WAYS[0]));

  /** A comment, a merge and a rule in A1:B2; it is pasted at D5 */
  beforeEach(async () => {
    await grid({ '0:0': '5', '1:0': 'Title' });
    el.addComment(at(0, 0), 'Hm');
    el.mergeCells(range(1, 0, 1, 1));
  });
  const COPIED = { threads: ['0:0 Hm', '4:3 Hm'], merged: ['1:0-1:1', '5:3-5:4'] };
  const now = () => ({ threads: threads(), merged: merged().sort() });

  it('moves comments and merges', async () => {
    await copy([0, 0, 1, 1], 'cut');
    await paste(4, 3);
    expect(now()).toEqual({ threads: ['4:3 Hm'], merged: ['5:3-5:4'] });
  });

  it('that was undone is a copy', async () => {
    await copy([0, 0, 1, 1], 'cut');
    el.undo();
    await paste(4, 3);
    expect(now()).toEqual(COPIED);
  });

  it('that the page refused is a copy', async () => {
    veto('before-change', (d: { operation: string }) => d.operation === 'cut');
    await copy([0, 0, 1, 1], 'cut');
    expect(raw(el, '0:0')).toBe('5');
    await paste(4, 3);
    expect(now()).toEqual(COPIED);
  });

  it('with a new value in the source is a copy', async () => {
    await copy([0, 0, 1, 1], 'cut');
    await type(el, 0, 0, '9');
    await paste(4, 3);
    expect([now(), raw(el, '0:0')]).toEqual([COPIED, '9']);
  });

  it('leaves what is on read-only cells, and moves the rest', async () => {
    el.setData(new Map([...el.getData()].map(([key, cell]) => [key, key === '0:0' ? { ...cell, readOnly: true } : cell])));
    el.addComment(at(1, 0), 'Goes');
    await copy([0, 0, 1, 1], 'cut');
    await paste(4, 3);
    expect(now()).toEqual({ threads: ['0:0 Hm', '4:3 Hm', '5:3 Goes'], merged: ['5:3-5:4'] });
  });

  it('of cells the page kept leaves what is on them', async () => {
    el.addEventListener('before-change', (e) => {
      const { detail } = e as CustomEvent<{ operation: string; changes: Array<{ cellId: string }> }>;
      if (detail.operation === 'cut') detail.changes = detail.changes.filter((c) => c.cellId !== '1:0');
    });
    await copy([0, 0, 1, 1], 'cut');
    await paste(4, 3);
    expect(now()).toEqual({ threads: ['4:3 Hm'], merged: ['1:0-1:1', '5:3-5:4'] });
  });

  it('moves them once, also when the sheet was changed in between', async () => {
    await copy([0, 0, 1, 1], 'cut');
    el.addSheet('Other');
    el.activeSheet = 'Other';
    await paste(4, 3);
    expect([threads(), merged(), threads('Other'), merged('Other')]).toEqual([[], [], ['4:3 Hm'], ['5:3-5:4']]);
    await paste(8, 3);
    expect([threads('Other'), merged('Other')]).toEqual([['4:3 Hm', '8:3 Hm'], ['5:3-5:4', '9:3-9:4']]);
  });

  it('moves a comment on an empty cell', async () => {
    el.addComment(at(3, 3), 'Empty');
    await copy([3, 3], 'cut');
    await paste(6, 3);
    expect(threads()).toEqual(['0:0 Hm', '6:3 Empty']);
  });
});

describe.each(WAYS)('the page (%s)', (way) => {
  beforeEach(() => void (readable = way === WAYS[0]));

  let events: string[];
  beforeEach(async () => {
    await grid({ '0:0': '5', '0:1': 'x', '4:4': 'y', '5:5': 'z' });
    el.addValidation(whole(0, 0));
    el.addComment(at(0, 0), 'Hm');
    el.addComment(at(4, 3), 'Old');
    el.mergeCells(range(0, 0, 0, 1));
    events = [];
    for (const name of ['before-validation-change', 'before-comment-change', 'before-merge-change', 'before-change']) el.addEventListener(name, () => events.push(name));
    await copy([0, 0]);
  });
  const now = () => [raw(el, '4:3'), rules([4, 3])[0], threads().filter((t) => t.startsWith('4:3')), merged().length > 1];

  it('hears of every part of a paste once, before it is made', async () => {
    const details: unknown[] = [];
    el.addEventListener('before-validation-change', (e) => details.push((e as CustomEvent<BeforeValidationChangeDetail>).detail));
    el.addEventListener('before-comment-change', (e) => details.push((e as CustomEvent<BeforeCommentChangeDetail>).detail));
    el.addEventListener('before-merge-change', (e) => details.push((e as CustomEvent<BeforeMergeChangeDetail>).detail));
    await paste(4, 3);
    expect(events.sort()).toEqual(['before-change', 'before-comment-change', 'before-merge-change', 'before-validation-change']);
    expect(details).toEqual(
      expect.arrayContaining([
        expect.objectContaining({ action: 'paste', sheet: 'Sheet1', ranges: [range(4, 3, 4, 3)], validations: [expect.objectContaining({ type: 'whole' })] }),
        expect.objectContaining({ action: 'paste', sheet: 'Sheet1', comments: [expect.objectContaining({ text: 'Hm', cell: at(4, 3) } satisfies Partial<SheetComment>)] }),
        { action: 'paste', sheet: 'Sheet1', range: range(4, 3, 4, 4), merges: [range(4, 3, 4, 4)], cleared: 1 },
      ])
    );
    expect(now()).toEqual(['5', 'whole', ['4:3 Hm'], true]);
  });

  it('keeps one part out, and the rest is pasted', async () => {
    veto('before-validation-change');
    await paste(4, 3);
    expect(now()).toEqual(['5', null, ['4:3 Hm'], true]);
    expect(said(el)).toContain('Data validation was not pasted');
  });

  it('keeps comments out, and the rest is pasted', async () => {
    veto('before-comment-change');
    await paste(4, 3);
    expect(now()).toEqual(['5', 'whole', ['4:3 Old'], true]);
    expect(said(el)).toContain('Comments were not pasted');
  });

  it('keeps merges out of a paste and a fill, and the values are written', async () => {
    veto('before-merge-change');
    await paste(4, 3);
    expect([now(), raw(el, '4:4')]).toEqual([['5', 'whole', ['4:3 Hm'], false], '']);
    expect(said(el)).toContain('The cells were not merged');
    await go(el, 0, 0, 1, 1);
    await press(el, 'd', { ctrlKey: true, code: 'KeyD' });
    expect([raw(el, '1:0'), merged()]).toEqual(['5', ['0:0-0:1']]);
  });

  it('keeps all of it out with before-change', async () => {
    veto('before-change');
    const before = el.getWorkbook();
    await paste(4, 3);
    expect(el.getWorkbook()).toEqual(before);
  });

  it.each([
    ['validation', 'before-validation-change', 'Data validation was not pasted'],
    ['comments', 'before-comment-change', 'Comments were not pasted'],
  ] as const)('hears of a paste of %s alone, and can keep it out', async (mode, name, message) => {
    await paste(4, 3, { mode });
    expect(events).toEqual([name]);
    el.undo();
    veto(name);
    const before = el.getWorkbook();
    await paste(4, 3, { mode });
    expect(el.getWorkbook()).toEqual(before);
    expect(said(el)).toContain(message);
  });

  it('hears nothing when nothing of the kind changes', async () => {
    await copy([5, 5]);
    await paste(6, 6);
    expect(events).toEqual(['before-change']);
  });
});

describe.each(WAYS)('comments of others (%s)', (way) => {
  beforeEach(() => void (readable = way === WAYS[0]));

  beforeEach(async () => {
    await grid({ '0:0': '5', '1:0': '6' });
    el.addComment(at(0, 0), 'New');
  });

  it.each(['all', 'comments'] as const)('stay where %s is pasted, beside the pasted ones', async (mode) => {
    el.addComment(at(3, 1), 'Mine');
    el.addComment(at(4, 1), 'Theirs', { author: BO });
    await copy([0, 0]);
    await paste(3, 1, { mode });
    await paste(4, 1, { mode });
    expect(threads()).toEqual(['0:0 New', '3:1 New', '4:1 New', '4:1 Theirs']);
  });

  it.each(['all', 'comments'] as const)('are not pasted twice (%s)', async (mode) => {
    el.addComment(at(1, 0), 'Theirs', { author: BO });
    await copy([1, 0]);
    await paste(3, 1, { mode });
    await paste(3, 1, { mode });
    await paste(1, 0, { mode });
    expect(threads()).toEqual(['0:0 New', '1:0 Theirs', '3:1 Theirs']);
  });

  it('stay where cells without comments are pasted alone, and where a cut is moved to', async () => {
    el.addComment(at(3, 1), 'Theirs', { author: BO });
    await copy([1, 0]);
    await paste(3, 1, { mode: 'comments' });
    expect(threads()).toEqual(['0:0 New', '3:1 Theirs']);
    await copy([0, 0], 'cut');
    await paste(3, 1);
    expect(threads()).toEqual(['3:1 New', '3:1 Theirs']);
  });
});
