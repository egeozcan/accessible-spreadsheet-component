import { describe, expect, it } from 'vitest';
import type { SheetComment } from '../../types.js';
import { rowsAfterSort } from '../../objects/kind.js';
import { testContext } from '../../objects/__tests__/context.js';
import { COMMENTS, commentThreads, threadsAt } from '../comment.js';

const comment = (id: string, row: number, col: number, more: Partial<SheetComment> = {}): SheetComment => ({
  id,
  cell: { row, col },
  author: { name: 'Ann' },
  text: id,
  at: '2026-01-05T14:30:00Z',
  ...more,
});

describe('stored comments', () => {
  it('keep what they know, checked', () => {
    const ctx = testContext();
    const full = comment('a', 1, 2, { author: { id: 'u1', name: 'Ann' }, edited: '2026-01-06T08:00:00.123Z', resolved: true });
    expect(COMMENTS.normalize({ ...full, more: 1 }, ctx)).toEqual(full);
    // A reply can't be resolved: its thread is
    expect(COMMENTS.normalize({ ...full, parent: 'b' }, ctx)).not.toHaveProperty('resolved');
    expect(ctx.problems).toEqual([]);
  });

  it.each([
    [{ text: '  ' }, 'text'],
    [{ text: 'x'.repeat(32_768) }, 'text'],
    [{ at: '2026-01-05' }, 'at'],
    [{ at: '2026-13-05T14:30:00Z' }, 'at'],
    [{ edited: 'yesterday' }, 'edited'],
    [{ author: 'Ann' }, 'author'],
    [{ author: { name: '' } }, 'author.name'],
    [{ cell: { row: 200, col: 0 } }, 'cell'],
    [{ parent: 'a' }, 'parent'],
  ])('refuse %j', (more, path) => {
    const ctx = testContext();
    COMMENTS.normalize({ ...comment('a', 0, 0), ...more }, ctx);
    expect(ctx.problems.join()).toContain(`o.${path}`);
  });

  it('go with their cell: inserted and deleted rows, and a sort', () => {
    const c = comment('a', 3, 1);
    expect(COMMENTS.adjust(c, { axis: 'row', kind: 'insert', index: 0, count: 2 }, 'S')!.cell).toEqual({ row: 5, col: 1 });
    expect(COMMENTS.adjust(c, { axis: 'col', kind: 'delete', index: 1, count: 1 }, 'S')).toBeNull();
    const after = rowsAfterSort({ range: { start: { row: 1, col: 0 }, end: { row: 4, col: 1 } }, targets: [2, 3, 4], order: [3, 4, 2] });
    expect(COMMENTS.permute!(c, after).cell).toEqual({ row: 2, col: 1 });
    const beside = comment('b', 3, 2);
    expect(COMMENTS.permute!(beside, after)).toBe(beside);
  });
});

describe('threads', () => {
  it('are a comment and its replies in the order they were written, row by row', () => {
    const list = [
      comment('a', 4, 0),
      comment('b', 4, 0, { parent: 'a', at: '2026-01-05T16:00:00Z' }),
      comment('c', 4, 0, { parent: 'a', at: '2026-01-05T15:00:00Z' }),
      comment('d', 1, 3, { resolved: true }),
    ];
    const threads = commentThreads(list);
    expect(threads.map((t) => [t.first.id, t.replies.map((r) => r.id), t.resolved])).toEqual([
      ['d', [], true],
      ['a', ['c', 'b'], false],
    ]);
    expect(threadsAt(list, { row: 4, col: 0 })).toEqual([threads[1]]);
    expect(threadsAt(list, { row: 0, col: 0 })).toEqual([]);
  });

  it('show a reply without its first comment as one of its own, which can be replied to', () => {
    const list = [comment('b', 2, 2, { parent: 'gone' }), comment('c', 2, 2, { parent: 'b' }), comment('d', 2, 2, { parent: 'gone' })];
    expect(commentThreads(list).map((t) => [t.first.id, t.replies.map((r) => r.id)])).toEqual([['b', ['c']], ['d', []]]);
  });

  it('are where their first comment is, also for a reply left elsewhere', () => {
    const list = [comment('a', 7, 1), comment('b', 2, 1, { parent: 'a' })];
    expect(commentThreads(list)).toMatchObject([{ cell: { row: 7, col: 1 }, replies: [{ id: 'b' }] }]);
  });
});
