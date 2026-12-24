// @vitest-environment jsdom
/** Comments in the grid: the card, marks, going through them, permissions, pasting, co-editors, undo. */
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import type { LitElement } from 'lit';
import '../y11n-spreadsheet.js';
import type { Y11nSpreadsheet } from '../y11n-spreadsheet.js';
import type { BeforeCommentChangeDetail, ObjectsChangeDetail, SheetComment } from '../types.js';
import { cellEl, go, mount, openDialog, press, range, raw, said, status, thereAndBack } from './object-helpers.js';

const ANN = { id: 'u1', name: 'Ann' };
const BO = { id: 'u2', name: 'Bo' };
const at = (row: number, col: number) => ({ row, col });

let el: Y11nSpreadsheet;
beforeEach(async () => {
  document.body.innerHTML = '';
  el = await mount({ '0:0': '5', '1:0': '6', '3:1': 'x' });
  el.currentUser = ANN;
});
afterEach(() => {
  Reflect.deleteProperty(navigator, 'clipboard');
  vi.useRealTimers();
});

function clipboard(): void {
  let held = '';
  Object.defineProperty(navigator, 'clipboard', {
    configurable: true,
    value: { readText: async () => held, read: async () => Promise.reject(new Error('no read()')), writeText: async (t: string) => void (held = t) },
  });
}
let remote = 0;
/** What a co-editor did */
function receive(object: Omit<SheetComment, 'at'>): void {
  const comment = { at: '2026-01-05T10:00:00Z', ...object };
  el.applyRemote({ id: `other:${++remote}`, sequenced: false, source: 'user', applied: true, ops: [{ type: 'setObject', sheet: el.getSheetId('Sheet1'), list: 'comments', object: comment }] });
}
const lose = (id: string) =>
  el.applyRemote({ id: `other:${++remote}`, sequenced: false, source: 'user', applied: true, ops: [{ type: 'removeObject', sheet: el.getSheetId('Sheet1'), list: 'comments', id }] });

const inside = <T extends HTMLElement = HTMLElement>(dialog: LitElement, selector: string) => dialog.shadowRoot!.querySelector(selector) as T;
const card = () => openDialog(el, 'y11n-comment-card');
const isOpen = () => el.shadowRoot!.querySelector('y11n-comment-card') !== null;
const settle = async () => {
  await new Promise((r) => setTimeout(r));
  await el.updateComplete;
  await (el.shadowRoot!.querySelector('y11n-comment-card') as LitElement | null)?.updateComplete;
};
async function open(row = 0, col = 0): Promise<LitElement> {
  await go(el, row, col);
  await press(el, 'F2', { code: 'F2', shiftKey: true });
  return card();
}
async function write(dialog: LitElement, text: string, id = 'comment-text'): Promise<HTMLTextAreaElement> {
  const field = inside<HTMLTextAreaElement>(dialog, `#${id}`);
  field.value = text;
  field.dispatchEvent(new Event('input', { bubbles: true }));
  await settle();
  return field;
}
const send = async (field: HTMLElement) => {
  field.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', ctrlKey: true, bubbles: true, composed: true, cancelable: true }));
  await settle();
};
const click = async (dialog: LitElement, selector: string) => {
  inside(dialog, selector).click();
  await settle();
};
const statusOf = (dialog: LitElement) => inside(dialog, '.status[role="status"]').textContent!.trim();
const texts = (dialog: LitElement) => [...dialog.shadowRoot!.querySelectorAll('.text')].map((t) => t.textContent);
const stored = () => el.getComments().map(({ cell, text, author, parent, resolved }) => ({ cell, text, by: author.name, ...(parent ? { reply: true } : {}), ...(resolved ? { resolved } : {}) }));

describe('the card', () => {
  it('writes, replies, edits, resolves and deletes from the keyboard, each one undo step', async () => {
    const before = el.getWorkbook();
    const changes: ObjectsChangeDetail[] = [];
    el.addEventListener('comment-change', (e) => changes.push((e as CustomEvent).detail));
    const dialog = await open();
    expect(inside(dialog, 'h2').textContent).toBe('New comment on A1');
    expect(inside(dialog, '[role="dialog"]').getAttribute('aria-modal')).toBe('true');
    expect(dialog.shadowRoot!.activeElement!.id).toBe('comment-text');
    let field = await write(dialog, 'Is this right?');
    await send(field);
    expect(stored()).toEqual([{ cell: at(0, 0), text: 'Is this right?', by: 'Ann' }]);
    expect(el.getComments()[0].author).toEqual(ANN);
    expect([statusOf(dialog), inside(dialog, 'h2').textContent, texts(dialog)]).toEqual(['Comment added', 'Comments on A1', ['Is this right?']]);
    // Still in the field, for a reply
    field = inside<HTMLTextAreaElement>(dialog, '#comment-text');
    expect([dialog.shadowRoot!.activeElement, field.value, dialog.shadowRoot!.querySelector('label[for="comment-text"]')!.textContent]).toEqual([field, '', 'Reply']);
    await send(await write(dialog, 'Yes'));
    expect(stored().filter((c) => c.reply)).toEqual([{ cell: at(0, 0), text: 'Yes', by: 'Ann', reply: true }]);

    await click(dialog, 'li.reply [data-edit]');
    expect(dialog.shadowRoot!.activeElement!.id).toBe('comment-edit');
    await send(await write(dialog, 'Yes, it is', 'comment-edit'));
    expect(texts(dialog)).toEqual(['Is this right?', 'Yes, it is']);
    expect(dialog.shadowRoot!.activeElement).toBe(inside(dialog, 'li.reply [data-edit]'));
    expect(dialog.shadowRoot!.textContent).toContain('edited');

    expect(inside(dialog, '[data-resolve]').getAttribute('aria-label')).toBe('Resolve thread by Ann');
    await click(dialog, '[data-resolve]');
    expect([statusOf(dialog), inside(dialog, '[data-resolve]').getAttribute('aria-label')]).toEqual(['Thread resolved', 'Reopen thread by Ann']);
    await click(dialog, '[data-resolve]');

    await click(dialog, 'li.reply [data-remove]');
    expect([statusOf(dialog), texts(dialog)]).toEqual(['Comment deleted', ['Is this right?']]);
    expect(dialog.shadowRoot!.activeElement).toBe(inside(dialog, 'li'));
    await click(dialog, '[data-remove]');
    expect([isOpen(), said(el), el.getComments()]).toEqual([false, 'Comment deleted', []]);
    expect(el.shadowRoot!.activeElement).toBe(cellEl(el, '0:0'));
    expect(changes).toHaveLength(7);
    expect(changes[0]).toEqual({ list: 'comments', sheet: 'Sheet1', source: 'user' });
    await thereAndBack(el, before);
    el.undo();
    await el.updateComplete;
    expect(said(el)).toContain('comment on A1');
  });

  it('says what is missing at the field', async () => {
    const dialog = await open();
    await click(dialog, '#comment-send');
    const field = inside(dialog, '#comment-text');
    expect([field.getAttribute('aria-invalid'), inside(dialog, '#comment-text-error').textContent]).toEqual(['true', 'Write something first']);
    await write(dialog, 'x'.repeat(32_768));
    await click(dialog, '#comment-send');
    expect(inside(dialog, '#comment-text-error').textContent).toBe('A comment can have at most 32767 characters');
  });

  it('keeps an unsent text for its cell, and says so', async () => {
    let dialog = await open();
    await write(dialog, 'Half a tho');
    inside(dialog, '#comment-text').dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true, composed: true }));
    await settle();
    expect([isOpen(), said(el)]).toEqual([false, 'Your unsent comment on A1 is kept']);
    expect(el.shadowRoot!.activeElement).toBe(cellEl(el, '0:0'));
    dialog = await open(1, 0);
    expect(inside<HTMLTextAreaElement>(dialog, '#comment-text').value).toBe('');
    await click(dialog, '#comment-close');
    dialog = await open();
    expect(inside<HTMLTextAreaElement>(dialog, '#comment-text').value).toBe('Half a tho');
    await click(dialog, '#comment-send');
    await click(dialog, '#comment-close');
    expect(said(el)).not.toContain('unsent');
  });

  it('only ever shows other people’s texts as text', async () => {
    receive({ id: 'a', cell: at(0, 0), author: { name: '<img src=x>' }, text: '<b onclick="x()">bold</b>\n<script>1</script>' });
    const dialog = await open();
    expect(texts(dialog)).toEqual(['<b onclick="x()">bold</b>\n<script>1</script>']);
    expect(dialog.shadowRoot!.querySelector('b, img, script')).toBeNull();
    expect(cellEl(el, '0:0').querySelector('img')).toBeNull();
  });

  it('lets only one’s own comments be edited and deleted, and anyone resolve', async () => {
    receive({ id: 'a', cell: at(0, 0), author: BO, text: 'Hm' });
    receive({ id: 'b', cell: at(0, 0), author: ANN, text: 'What', parent: 'a' });
    const dialog = await open();
    const buttons = (id: string) => [...dialog.shadowRoot!.querySelectorAll(`li[data-id="${id}"] button`)].map((b) => b.textContent);
    expect([buttons('a'), buttons('b')]).toEqual([['Resolve'], ['Edit', 'Delete']]);
    expect(inside(dialog, '[role="dialog"]').getAttribute('aria-describedby')).toBe('who-0 text-0 who-1 text-1');
  });

  it('can be refused by the page', async () => {
    const asked: BeforeCommentChangeDetail[] = [];
    el.addEventListener('before-comment-change', (e) => {
      asked.push((e as CustomEvent).detail);
      e.preventDefault();
    });
    const dialog = await open();
    await send(await write(dialog, 'Hello'));
    expect([el.getComments(), inside<HTMLTextAreaElement>(dialog, '#comment-text').value, inside(dialog, '#comment-text-error').textContent]).toEqual([[], 'Hello', 'The change was not made']);
    expect(asked).toMatchObject([{ action: 'add', sheet: 'Sheet1', comments: [{ cell: at(0, 0), text: 'Hello', author: ANN }] }]);
    el.addComment(at(0, 0), 'By the page');
    await settle();
    await click(dialog, '[data-edit]');
    await send(await write(dialog, 'Changed', 'comment-edit'));
    expect([asked[1].action, asked[1].text, inside<HTMLTextAreaElement>(dialog, '#comment-edit').value, el.getComments()[0].text]).toEqual(['edit', 'Changed', 'Changed', 'By the page']);
  });

  it('keeps up with co-editors: a thread that began meanwhile, one that went, a new reply', async () => {
    const dialog = await open();
    await write(dialog, 'First!');
    receive({ id: 'a', cell: at(0, 0), author: BO, text: 'I was first' });
    await settle();
    expect([statusOf(dialog), inside<HTMLTextAreaElement>(dialog, '#comment-text').value]).toEqual(['Bo commented on A1: I was first', 'First!']);
    await send(inside(dialog, '#comment-text'));
    const [, mine] = [...el.getComments()].sort((a) => (a.id === 'a' ? -1 : 1));
    expect(mine).toMatchObject({ text: 'First!', parent: 'a' });
    await click(dialog, 'li.reply [data-edit]');
    await write(dialog, 'Second, then', 'comment-edit');
    lose(mine.id);
    await settle();
    expect([statusOf(dialog), inside<HTMLTextAreaElement>(dialog, '#comment-text').value]).toEqual(['The comment was deleted meanwhile. Your text is in the field below', 'Second, then']);
    lose('a');
    await settle();
    expect([inside(dialog, 'h2').textContent, inside<HTMLTextAreaElement>(dialog, '#comment-text').value]).toEqual(['New comment on A1', 'Second, then']);
    receive({ id: 'r', cell: at(0, 0), author: BO, text: 'To nobody', parent: 'a' });
    await settle();
    expect(dialog.shadowRoot!.querySelector('li')!.textContent).toContain('Reply to a deleted comment');
  });

  it('keeps the focus and says so when a co-editor deletes the thread it is in, with what was not sent', async () => {
    receive({ id: 'a', cell: at(0, 0), author: BO, text: 'One' });
    receive({ id: 'b', cell: at(0, 0), author: BO, text: 'Two' });
    const dialog = await open();
    await write(dialog, 'Half a tho');
    const focus = () => dialog.shadowRoot!.activeElement as HTMLElement | null;
    // On another thread, whose own one stays
    inside(dialog, 'li[data-id="b"] [data-resolve]').focus();
    lose('a');
    await settle();
    expect(focus()).toBe(inside(dialog, 'li[data-id="b"] [data-resolve]'));
    expect([statusOf(dialog), inside<HTMLTextAreaElement>(dialog, '#comment-text').value]).toEqual(['The comment was deleted meanwhile. Your text is in the field below', 'Half a tho']);
    await click(dialog, 'li[data-id="b"] [data-resolve]');
    expect(statusOf(dialog)).toBe('Thread resolved');
    lose('b');
    await settle();
    expect(focus()?.id).toBe('comment-text');
    expect([inside(dialog, 'h2').textContent, statusOf(dialog)]).toEqual(['New comment on A1', 'The comment was deleted meanwhile. Your text is in the field below']);
    expect(inside<HTMLTextAreaElement>(dialog, '#comment-text').value).toBe('Half a tho');
    focus()!.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true, composed: true, cancelable: true }));
    await settle();
    expect([isOpen(), said(el)]).toEqual([false, 'Your unsent comment on A1 is kept']);
  });

  it('says that a co-editor deleted a thread when nothing was typed', async () => {
    receive({ id: 'a', cell: at(0, 0), author: BO, text: 'One' });
    const dialog = await open();
    inside(dialog, '[data-resolve]').focus();
    lose('a');
    await settle();
    expect([dialog.shadowRoot!.activeElement?.id, statusOf(dialog)]).toEqual(['comment-text', 'Someone deleted a comment here']);
  });

  it('says what was done once: the cell behind it is not read again', async () => {
    const dialog = await open();
    const before = status(el);
    await send(await write(dialog, 'Hello'));
    expect([statusOf(dialog), status(el)]).toEqual(['Comment added', before]);
    await click(dialog, '[data-remove]');
    expect(said(el)).toBe('Comment deleted');
  });

  it('asks which thread a reply is for when there are two', async () => {
    receive({ id: 'a', cell: at(0, 0), author: BO, text: 'One' });
    receive({ id: 'b', cell: at(0, 0), author: BO, text: 'Two' });
    const dialog = await open();
    const select = inside<HTMLSelectElement>(dialog, '#comment-to');
    select.value = 'b';
    select.dispatchEvent(new Event('change', { bubbles: true }));
    await settle();
    await send(await write(dialog, 'To two'));
    expect(el.getComments().find((c) => c.text === 'To two')!.parent).toBe('b');
  });

  it('is in the reader’s language', async () => {
    el.locale = 'tr-TR';
    el.currentUser = null;
    const dialog = await open();
    await send(await write(dialog, 'Merhaba'));
    expect(inside(dialog, 'h2').textContent).toBe('A1 hücresindeki yorumlar');
    expect(el.getComments()[0].author).toEqual({ name: 'Yazar' });
    expect(inside(dialog, 'time').getAttribute('datetime')).toBe(el.getComments()[0].at);
  });
});

describe('cells', () => {
  it('have a mark, filled or not, and say how many comments there are', async () => {
    const id = el.addComment(at(0, 0), 'Hm');
    el.replyToComment(id, 'Yes');
    await go(el, 0, 0);
    const mark = () => cellEl(el, '0:0').querySelector('.ls-comment-mark')!;
    expect([mark().getAttribute('aria-hidden'), mark().classList.contains('resolved')]).toEqual(['true', false]);
    const label = () => cellEl(el, '0:0').querySelector('.ls-object-label')!.textContent;
    expect(label()).toBe(', comment by Ann, 1 reply');
    expect(status(el)).toBe('A1: 5, has 2 comments, Shift+F2 opens them');
    expect(el.describeCell(at(0, 0))).toContain('2 comments, the last by Ann');
    el.resolveComment(id);
    el.disabledShortcuts = ['comments'];
    await go(el, 1, 0);
    await go(el, 0, 0);
    expect([mark().classList.contains('resolved'), label(), status(el)]).toEqual([true, ', comment by Ann, 1 reply, resolved', 'A1: 5, has 2 comments']);
    await press(el, 'F2', { code: 'F2', shiftKey: true });
    await settle();
    expect(isOpen()).toBe(false);
  });

  it('keep comments when their contents go, and take them along with rows and sorts', async () => {
    el.addComment(at(1, 0), 'On six');
    await go(el, 1, 0);
    await press(el, 'Delete');
    expect(stored()).toHaveLength(1);
    el.insertRows(0, 2);
    expect(stored()[0].cell).toEqual(at(3, 0));
    el.deleteRows(3, 1);
    expect(stored()).toEqual([]);
    el.undo();
    expect(stored()[0].cell).toEqual(at(3, 0));
  });

  it('follow their row when the user sorts, and go back with an undo', async () => {
    const id = el.addComment(at(1, 0), 'On six');
    el.replyToComment(id, 'And more');
    el.sort({ start: at(0, 0), end: at(1, 0) }, { col: 0, direction: 'descending' });
    expect(raw(el, '0:0')).toBe('6');
    expect(stored().map((c) => c.cell)).toEqual([at(0, 0), at(0, 0)]);
    el.undo();
    expect(stored().map((c) => c.cell)).toEqual([at(1, 0), at(1, 0)]);
    el.redo();
    expect(stored().map((c) => c.cell)).toEqual([at(0, 0), at(0, 0)]);
  });

  it('show a preview to the pointer after a moment, which Escape closes', async () => {
    receive({ id: 'a', cell: at(0, 0), author: BO, text: 'Hm' });
    for (const n of [1, 2, 3, 4, 5]) receive({ id: `r${n}`, cell: at(0, 0), author: BO, text: `Reply ${n}`, parent: 'a' });
    await el.updateComplete;
    vi.useFakeTimers();
    const mark = cellEl(el, '0:0').querySelector('.ls-comment-mark')!;
    const pointer = (target: Element, type: string) => target.dispatchEvent(new PointerEvent(type, { pointerType: 'mouse' }));
    const preview = () => el.shadowRoot!.querySelector('.ls-comment-preview');
    pointer(mark, 'pointerenter');
    vi.advanceTimersByTime(399);
    await el.updateComplete;
    expect(preview()).toBeNull();
    vi.advanceTimersByTime(1);
    await el.updateComplete;
    const text = preview()!.textContent!;
    expect(['Hm', '2 more replies', 'Reply 3', 'Reply 5'].every((t) => text.includes(t)) && !text.includes('Reply 2')).toBe(true);
    // The pointer can go to it
    pointer(mark, 'pointerleave');
    pointer(preview()!, 'pointerenter');
    vi.advanceTimersByTime(1000);
    await el.updateComplete;
    expect(preview()).not.toBeNull();
    document.body.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true, cancelable: true }));
    await el.updateComplete;
    expect(preview()).toBeNull();
  });
});

describe('going through them', () => {
  const menu = async (open: () => unknown) => {
    open();
    return openDialog(el, 'y11n-menu');
  };
  const choose = async (dialog: LitElement, id: string) => {
    dialog.dispatchEvent(new CustomEvent('menu-select', { detail: { id } }));
    await settle();
  };
  const cellMenu = () => menu(() => press(el, 'F10', { shiftKey: true }));
  const items = (dialog: LitElement) =>
    [...dialog.shadowRoot!.querySelectorAll<HTMLElement>('[role="menuitem"]')].map((i) => [i.dataset.id, i.getAttribute('aria-disabled') === 'true']);
  const active = () => (el as unknown as { _selection: { activeCell: object } })._selection.activeCell;

  it('goes to the next and the previous one, round the ends', async () => {
    for (const cell of [at(3, 1), at(0, 2), at(0, 2)]) el.addComment(cell, 'x');
    await go(el, 0, 0);
    for (const [id, cell, index] of [
      ['next-comment', at(0, 2), 1],
      ['next-comment', at(3, 1), 2],
      ['next-comment', at(0, 2), 1],
      ['previous-comment', at(3, 1), 2],
    ] as const) {
      await choose(await cellMenu(), id);
      expect([active(), said(el)]).toEqual([cell, `Comment ${index} of 2`]);
    }
  });

  it('lists every thread of the workbook by sheet, and goes to its cell', async () => {
    el.addSheet('Other', { rows: 10, cols: 5 });
    el.addComment(at(3, 1), 'Here');
    const done = el.addComment(at(0, 0), 'Done');
    el.resolveComment(done);
    el.addComment(at(4, 2), 'There', { sheet: 'Other', author: BO });
    await go(el, 0, 0);
    await choose(await menu(() => el.openInsertMenu()), 'all-comments');
    const dialog = await openDialog(el, 'y11n-comments-dialog');
    const list = () => [...dialog.shadowRoot!.querySelectorAll('li button')].map((b) => b.querySelector('strong')!.textContent + ' ' + b.querySelector('.excerpt')!.textContent);
    expect(list()).toEqual(['B4 Here', 'C5 There']);
    expect([...dialog.shadowRoot!.querySelectorAll('h3')].map((h) => h.textContent)).toEqual(['Sheet1', 'Other']);
    const button = () => dialog.shadowRoot!.activeElement as HTMLButtonElement;
    expect(button().textContent).toContain('Here');
    button().dispatchEvent(new KeyboardEvent('keydown', { key: 'ArrowDown', bubbles: true, composed: true, cancelable: true }));
    await dialog.updateComplete;
    expect([button().textContent!.includes('There'), button().tabIndex]).toEqual([true, 0]);
    const select = inside<HTMLSelectElement>(dialog, '#comments-show');
    select.value = 'resolved';
    select.dispatchEvent(new Event('change', { bubbles: true }));
    await dialog.updateComplete;
    expect([list(), statusOf(dialog)]).toEqual([['A1 Done'], '1 thread']);
    select.value = 'all';
    select.dispatchEvent(new Event('change', { bubbles: true }));
    await dialog.updateComplete;
    dialog.shadowRoot!.querySelectorAll<HTMLButtonElement>('li button')[2].click();
    await settle();
    expect([el.activeSheet, active()]).toEqual(['Other', at(4, 2)]);
    expect(el.shadowRoot!.activeElement).toBe(cellEl(el, '4:2'));
  });

  it('says when a comment is in a hidden column', async () => {
    el.addComment(at(1, 2), 'x');
    el.hideColumns(2);
    await el.updateComplete;
    void el.openAllComments();
    const dialog = await openDialog(el, 'y11n-comments-dialog');
    inside(dialog, 'li button').click();
    await settle();
    expect(said(el)).toBe('C2 is in a hidden column');
  });

  it('says when a comment is in a row that a filter hides', async () => {
    el.addComment(at(1, 0), 'x');
    el.setFilter(range(0, 0, 3, 0));
    el.setColumnFilter(0, ['7']);
    await el.updateComplete;
    void el.openAllComments();
    const dialog = await openDialog(el, 'y11n-comments-dialog');
    inside(dialog, 'li button').click();
    await settle();
    expect(said(el)).toBe('A2 is in a hidden row');
  });

  it('deletes the threads of the selected cells from the menu: one’s own', async () => {
    el.addComment(at(0, 0), 'Mine');
    el.addComment(at(1, 0), 'Not mine', { author: BO });
    await go(el, 1, 0);
    expect(items(await cellMenu())).toContainEqual(['delete-comments', true]);
    el.shadowRoot!.querySelector('y11n-menu')!.dispatchEvent(new CustomEvent('dialog-close'));
    await go(el, 0, 0, 3, 3);
    await choose(await cellMenu(), 'delete-comments');
    expect([stored().map((c) => c.text), said(el)]).toEqual([['Not mine'], '1 comment deleted']);
    el.undo();
    expect(stored()).toHaveLength(2);
  });
});

describe('read-only and protected grids', () => {
  it('show comments, and take new ones where they may', async () => {
    el.addComment(at(0, 0), 'Hm');
    el.readOnly = true;
    let dialog = await open();
    expect([dialog.shadowRoot!.querySelector('textarea'), dialog.shadowRoot!.activeElement!.id, texts(dialog)]).toEqual([null, 'comment-close', ['Hm']]);
    await click(dialog, '#comment-close');
    await go(el, 1, 0);
    expect(await el.openComments()).toBe(false);
    await el.updateComplete;
    expect(said(el)).toContain('read-only');

    el.commentsInReadOnly = true;
    dialog = await open(1, 0);
    await send(await write(dialog, 'Reviewed'));
    expect(stored()).toHaveLength(2);
    await click(dialog, '#comment-close');

    el.readOnly = false;
    el.setSheetProtection('Sheet1', {});
    expect(await el.openComments(at(3, 1))).toBe(false);
    await el.updateComplete;
    expect(said(el)).toBe('Cannot change comments: Sheet1 is protected');
    el.setSheetProtection('Sheet1', { allowComments: true });
    expect(el.getSheetProtection('Sheet1')).toEqual({ allowComments: true });
    dialog = await open(3, 1);
    await send(await write(dialog, 'Allowed'));
    expect(stored()).toHaveLength(3);
    await click(dialog, '#comment-close');
    expect(el.isCommandAllowed('undo')).toBe(true);
    el.undo();
    expect(stored()).toHaveLength(2);
    // Nothing else is
    expect(await el.openValidationDialog()).toBe(false);
    const workbook = el.getWorkbook();
    const other = await mount({});
    other.loadWorkbook(workbook);
    expect([other.getSheetProtection('Sheet1'), other.getComments()]).toEqual([{ allowComments: true }, el.getComments()]);
  });
});

describe('cut, copy and paste', () => {
  beforeEach(clipboard);

  it('moves a thread with its cell, in the same undo step', async () => {
    const id = el.addComment(at(0, 0), 'Hm');
    el.replyToComment(id, 'Yes');
    el.addComment(at(2, 2), 'In the way');
    const before = el.getWorkbook();
    await go(el, 0, 0);
    await el.cut();
    await go(el, 2, 2);
    await el.paste();
    expect([raw(el, '2:2'), raw(el, '0:0')]).toEqual(['5', '']);
    expect(el.getComments().map((c) => [c.cell, c.text])).toEqual(expect.arrayContaining([[at(2, 2), 'Hm'], [at(2, 2), 'Yes']]));
    expect(el.getComments()).toHaveLength(2);
    expect(el.getComments().some((c) => c.id === id)).toBe(true);
    el.undo();
    if (raw(el, '0:0') === '') el.undo();
    expect(el.getWorkbook()).toEqual(before);
  });

  it('moves one to another sheet, and a second paste copies', async () => {
    const id = el.addComment(at(0, 0), 'Hm');
    el.addSheet('Other');
    await go(el, 0, 0);
    await el.cut();
    el.activeSheet = 'Other';
    await go(el, 1, 1);
    await el.paste();
    expect([el.getComments('Sheet1'), el.getComments('Other').map((c) => [c.id, c.cell])]).toEqual([[], [[id, at(1, 1)]]]);
    await go(el, 3, 1);
    await el.paste();
    const copies = el.getComments('Other');
    expect([copies.length, copies.filter((c) => c.id === id).length]).toEqual([2, 1]);
  });

  it('says that comments are not allowed when only they are pasted', async () => {
    el.addComment(at(0, 0), 'Hm');
    await go(el, 0, 0);
    await el.copy();
    el.setSheetProtection('Sheet1', {});
    await go(el, 2, 1);
    await el.paste({ mode: 'comments' });
    expect([stored().length, said(el)]).toEqual([1, 'Cannot change comments: Sheet1 is protected']);
    el.locale = 'tr-TR';
    await el.updateComplete;
    await el.paste({ mode: 'comments' });
    expect(said(el)).toMatch(/^Yorumlar değiştirilemez/);
    el.locale = '';
    el.setSheetProtection('Sheet1', { allowComments: true });
    await go(el, 2, 1);
    await el.paste({ mode: 'comments' });
    expect(stored()).toHaveLength(2);
  });

  it('copies threads as new comments, also alone, and leaves threads where the copied cell has none', async () => {
    const id = el.addComment(at(0, 0), 'Hm', { author: BO });
    el.replyToComment(id, 'Yes');
    el.addComment(at(3, 1), 'Stays');
    await go(el, 0, 0, 1, 0);
    await el.copy();
    await go(el, 2, 1);
    await el.paste();
    expect(el.getComments().filter((c) => c.cell.row === 2).map((c) => [c.text, c.author.name]).sort()).toEqual([['Hm', 'Bo'], ['Yes', 'Ann']]);
    expect(stored().filter((c) => c.cell.row === 3).map((c) => c.text)).toEqual(['Stays']);
    await go(el, 2, 3);
    await el.paste({ mode: 'comments' });
    await el.updateComplete;
    expect([raw(el, '2:3'), stored().filter((c) => c.cell.col === 3).length, said(el)]).toEqual(['', 2, 'Pasted comments']);
    await go(el, 2, 1);
    await el.paste({ mode: 'comments' });
    expect(stored().some((c) => c.text === 'Stays')).toBe(false);
    await el.paste({ mode: 'values' });
    expect(stored().filter((c) => c.cell.col === 1)).toHaveLength(2);
  });
});

describe('co-editors', () => {
  const announced = () => el.shadowRoot!.querySelector('[data-remote-announcements]')!.textContent!.trim();

  it('are heard when they comment on the active cell, once', async () => {
    await go(el, 0, 0);
    receive({ id: 'a', cell: at(1, 0), author: BO, text: 'Elsewhere' });
    await settle();
    expect(announced()).toBe('');
    receive({ id: 'b', cell: at(0, 0), author: BO, text: 'Here' });
    await settle();
    expect(announced()).toBe('Bo commented on A1: Here');
    expect(said(el)).not.toContain('Bo');
  });
});

describe('the API', () => {
  it('adds, changes, resolves and removes comments, and says what is wrong', async () => {
    const id = el.addComment(at(0, 0), 'One');
    expect(el.addComment(at(0, 0), 'Two')).not.toBe(id);
    const reply = el.replyToComment(id, 'Three', { author: BO })!;
    expect(stored().filter((c) => c.reply)).toHaveLength(2);
    expect([el.updateComment(reply, 'Four'), el.getComments().find((c) => c.id === reply)]).toMatchObject([true, { text: 'Four', author: BO }]);
    expect([el.resolveComment(reply), el.getComments().find((c) => c.id === id)!.resolved, el.resolveComment(id)]).toEqual([true, true, false]);
    expect(el.resolveComment(id, false)).toBe(true);
    expect([el.replyToComment('no', 'x'), el.updateComment('no', 'x'), el.removeComment('no'), el.resolveComment('no')]).toEqual([null, false, false, false]);
    expect(() => el.addComment(at(0, 0), ' ')).toThrow(RangeError);
    expect(() => el.addComment(at(99, 0), 'x')).toThrow(RangeError);
    expect(() => el.updateComment(id, '')).toThrow(RangeError);
    expect(el.removeComment(id)).toBe(true);
    expect(el.getComments()).toEqual([]);
  });
});
