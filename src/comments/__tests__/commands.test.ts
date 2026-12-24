import { describe, expect, it } from 'vitest';
import type { SheetComment } from '../../types.js';
import { counter, oneSheet, run, workbookView } from '../../objects/__tests__/view.js';
import { commentThreads } from '../comment.js';
import { type CellPair, addComment, copyComments, editComment, moveComments, removeComment, removeComments, replyToComment, resolveThread } from '../commands.js';

const note = (id: string, text = id) => ({ id, author: { name: 'Ada' }, text, at: '2026-01-05T10:00:00Z' });
const comment = (id: string, row: number, col: number, parent?: string): SheetComment => ({ ...note(id), cell: { row, col }, ...(parent ? { parent } : {}) });
/** The cells of a range, each with where it goes when the first one goes to `row`, `col` */
const pairs = (r1: number, c1: number, r2: number, c2: number, row: number, col: number): CellPair[] =>
  Array.from({ length: (r2 - r1 + 1) * (c2 - c1 + 1) }, (_, i) => {
    const [down, along] = [Math.floor(i / (c2 - c1 + 1)), i % (c2 - c1 + 1)];
    return { from: { row: r1 + down, col: c1 + along }, to: { row: row + down, col: col + along } };
  });
const cells = (r1: number, c1: number, r2 = r1, c2 = c1) => ({ start: { row: r1, col: c1 }, end: { row: r2, col: c2 } });

describe('comment commands', () => {
  const wb = oneSheet({ comments: [comment('a', 1, 1), comment('b', 1, 1, 'a'), comment('c', 5, 5)] });
  const ids = (w: typeof wb, sheet = 0) => (w.sheets[sheet].comments ?? []).map((c) => `${c.id}@${c.cell.row}:${c.cell.col}${c.parent ? `<${c.parent}` : ''}`);

  it('add one, as a reply where a thread began meanwhile', () => {
    expect(ids(run(wb, addComment('s', { row: 0, col: 0 }, note('n'))))).toContain('n@0:0');
    expect(ids(run(wb, addComment('s', { row: 1, col: 1 }, note('n'))))).toContain('n@1:1<a');
    expect(addComment('s', { row: 99, col: 0 }, note('n')).plan(workbookView(wb))).toBeNull();
  });

  it('reply to the thread, also when asked to reply to a reply', () => {
    expect(ids(run(wb, replyToComment('s', 'b', note('n'))))).toContain('n@1:1<a');
    expect(replyToComment('s', 'gone', note('n')).plan(workbookView(wb))).toBeNull();
  });

  it('edit and resolve', () => {
    const edited = run(wb, editComment('s', 'a', 'new', '2026-01-06T10:00:00Z'));
    expect(edited.sheets[0].comments![0]).toMatchObject({ text: 'new', edited: '2026-01-06T10:00:00Z' });
    expect(editComment('s', 'a', 'a', 'x').plan(workbookView(wb))).toBeNull();
    const resolved = run(wb, resolveThread('s', 'a', true));
    expect(resolved.sheets[0].comments![0].resolved).toBe(true);
    expect(run(resolved, resolveThread('s', 'a', false))).toEqual(wb);
  });

  it('delete a reply, or a thread with its replies', () => {
    expect(ids(run(wb, removeComment('s', 'b')))).toEqual(['a@1:1', 'c@5:5']);
    expect(ids(run(wb, removeComment('s', 'a')))).toEqual(['c@5:5']);
    expect(ids(run(wb, removeComments('s', cells(0, 0, 4, 4))))).toEqual(['c@5:5']);
  });

  it('move threads with cut cells, over what is there, and drop what leaves the sheet', () => {
    const over = run(wb, moveComments('s', 's', wb.sheets[0].comments!, pairs(1, 1, 1, 1, 5, 5)));
    expect(ids(over)).toEqual(['a@5:5', 'b@5:5<a']);
    const overlapping = run(wb, moveComments('s', 's', wb.sheets[0].comments!, pairs(1, 1, 5, 5, 2, 1)));
    expect(ids(overlapping)).toEqual(['a@2:1', 'b@2:1<a', 'c@6:5']);
    const two = { ...wb, sheets: [...wb.sheets, { id: 'o', name: 'O', rows: 3, cols: 3, cells: {} }] };
    const other = run(two, moveComments('s', 'o', wb.sheets[0].comments!, pairs(1, 1, 5, 5, 0, 0)));
    expect(ids(other)).toEqual([]);
    expect(ids(other, 1)).toEqual(['a@0:0', 'b@0:0<a']);
  });

  it('paste copies as new comments, once per place', () => {
    const twice = [...pairs(1, 1, 1, 1, 5, 5), ...pairs(1, 1, 1, 1, 6, 5)];
    const pasted = run(wb, copyComments('s', wb.sheets[0].comments!, twice, false, counter()));
    expect(ids(pasted)).toEqual(['a@1:1', 'b@1:1<a', 'n1@5:5', 'n2@5:5<n1', 'n3@6:5', 'n4@6:5<n3']);
  });

  it('move what is there by now, with new replies, and nothing that is there already', () => {
    const later = oneSheet({ comments: [comment('a', 3, 1), comment('b', 3, 1, 'a'), comment('d', 3, 1, 'a'), comment('n', 1, 1)] });
    expect(ids(run(later, moveComments('s', 's', wb.sheets[0].comments!, pairs(1, 1, 1, 1, 8, 1))))).toEqual(['a@8:1', 'b@8:1<a', 'd@8:1<a', 'n@1:1']);
    expect(moveComments('s', 's', wb.sheets[0].comments!, pairs(1, 1, 1, 1, 1, 1)).plan(workbookView(wb))).toBeNull();
  });

  it('paste over a thread only with one, unless asked for the comments alone', () => {
    const plain = copyComments('s', [], pairs(1, 1, 1, 1, 5, 5), false, counter());
    expect(plain.plan(workbookView(wb))).toBeNull();
    expect(ids(run(wb, copyComments('s', [], pairs(1, 1, 1, 1, 5, 5), true, counter())))).toEqual(['a@1:1', 'b@1:1<a']);
  });

  it('keep replies to a deleted comment as a thread, which can go on, be resolved and deleted', () => {
    const lost = oneSheet({ comments: [comment('b', 1, 1, 'gone')] });
    const replied = run(lost, replyToComment('s', 'b', note('n')));
    expect(commentThreads(replied.sheets[0].comments!)).toMatchObject([{ first: { id: 'b' }, replies: [{ id: 'n' }] }]);
    expect(ids(run(replied, removeComment('s', 'b')))).toEqual([]);
    expect(run(replied, resolveThread('s', 'b', true)).sheets[0].comments![0]).toEqual({ ...comment('b', 1, 1), resolved: true });
    expect(resolveThread('s', 'b', true).plan(workbookView(wb))).toBeNull();
  });

  it('delete only the threads that may be', () => {
    expect(ids(run(wb, removeComments('s', cells(0, 0, 9, 9), (first) => first.id === 'c')))).toEqual(['a@1:1', 'b@1:1<a']);
  });
});
