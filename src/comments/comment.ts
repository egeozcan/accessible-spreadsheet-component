/** Comments as stored, and the threads they make. */
import type { CellCoord, SheetComment } from '../types.js';
import { field, isRecord } from '../objects/collection.js';
import { fieldReader } from '../objects/fields.js';
import { type NormalizeContext, type ObjectKind, isObjectId } from '../objects/kind.js';
import { shiftIndex } from '../utils/references.js';

export const MAX_COMMENT_LENGTH = 32_767;
const MAX_AUTHOR = 255;
const TIME = /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}(\.\d{1,3})?Z$/;

/** A time as comments have it: ISO 8601 in UTC, such as `2026-01-05T14:30:00Z`. */
export function isCommentTime(value: unknown): value is string {
  return typeof value === 'string' && TIME.test(value) && !Number.isNaN(Date.parse(value));
}

function normalize(input: unknown, ctx: NormalizeContext): SheetComment | null {
  if (!isRecord(input)) return ctx.problem(ctx.path, 'must be an object'), null;
  const read = fieldReader(input, ctx);
  const id = read.id();
  const inside = (v: unknown, size: number): v is number => Number.isInteger(v) && (v as number) >= 0 && (v as number) < size;
  const cell = field(input, 'cell');
  const row = isRecord(cell) ? field(cell, 'row') : undefined;
  const col = isRecord(cell) ? field(cell, 'col') : undefined;
  if (!inside(row, ctx.rows) || !inside(col, ctx.cols)) return ctx.problem(`${ctx.path}.cell`, 'must be a cell of the sheet'), null;
  const by = field(input, 'author');
  if (!isRecord(by)) return ctx.problem(`${ctx.path}.author`, 'must be an object'), null;
  const author = fieldReader(by, ctx, `${ctx.path}.author`);
  const name = author.text('name', MAX_AUTHOR);
  const authorId = author.text('id', MAX_AUTHOR);
  const text = read.text('text', MAX_COMMENT_LENGTH);
  if (!text?.trim()) return ctx.problem(`${ctx.path}.text`, 'must not be empty'), null;
  if (!name) return ctx.problem(`${ctx.path}.author.name`, 'must not be empty'), null;
  const time = (key: 'at' | 'edited'): string | undefined => {
    const value = field(input, key);
    if (value === undefined && key === 'edited') return undefined;
    if (isCommentTime(value)) return value;
    return ctx.problem(`${ctx.path}.${key}`, 'must be a time in UTC, such as 2026-01-05T14:30:00Z'), undefined;
  };
  const at = time('at');
  const edited = time('edited');
  const parent = field(input, 'parent');
  if (parent !== undefined && (!isObjectId(parent) || parent === id)) return ctx.problem(`${ctx.path}.parent`, 'must be the id of another comment'), null;
  const resolved = read.flag('resolved');
  if (id === undefined || at === undefined) return null;
  const out: SheetComment = { id, cell: { row, col }, author: authorId ? { id: authorId, name } : { name }, text, at };
  if (edited !== undefined) out.edited = edited;
  if (parent !== undefined) out.parent = parent;
  else if (resolved) out.resolved = true;
  return out;
}

export const COMMENTS: ObjectKind<SheetComment> = {
  key: 'comments',
  limit: 10_000,
  lastWriterWins: true,
  normalize,
  adjust(comment, change) {
    const from = comment.cell[change.axis];
    const to = shiftIndex(from, change);
    if (to === from) return comment;
    return to === null ? null : { ...comment, cell: { ...comment.cell, [change.axis]: to } };
  },
  fit: (comment, rows, cols) => (comment.cell.row < rows && comment.cell.col < cols ? comment : null),
  mapFormulas: (comment) => comment,
  permute(comment, rowAfter) {
    const { row, col } = comment.cell;
    const to = rowAfter(row, col);
    return to === row ? comment : { ...comment, cell: { row: to, col } };
  },
};

export interface CommentThread {
  /** The first comment. A reply whose first comment is gone (it was deleted while someone replied) is a thread of its own */
  first: SheetComment;
  /** In the order they were written */
  replies: readonly SheetComment[];
  /** Where the first comment is, also for a reply that was written while the thread moved */
  cell: CellCoord;
  resolved: boolean;
}

/** By when they were written, then by id, so that everyone has them in one order. */
function byTime(a: SheetComment, b: SheetComment): number {
  const [x, y] = [Date.parse(a.at), Date.parse(b.at)];
  return x - y || (a.id < b.id ? -1 : 1);
}

function makeThreads(list: readonly SheetComment[]): readonly CommentThread[] {
  const replies = new Map<string, SheetComment[]>();
  const ids = new Set(list.map((c) => c.id));
  for (const comment of list) if (comment.parent === undefined || !ids.has(comment.parent)) replies.set(comment.id, []);
  const first: SheetComment[] = [];
  for (const comment of list) {
    const thread = comment.parent === undefined || replies.has(comment.id) ? undefined : replies.get(comment.parent);
    if (thread) thread.push(comment);
    else first.push(comment);
  }
  return first
    .map((comment) => ({
      first: comment,
      replies: (replies.get(comment.id) ?? []).sort(byTime),
      cell: comment.cell,
      resolved: comment.resolved ?? false,
    }))
    .sort((a, b) => a.cell.row - b.cell.row || a.cell.col - b.cell.col || byTime(a.first, b.first));
}

interface Threads {
  all: readonly CommentThread[];
  byCell: ReadonlyMap<string, readonly CommentThread[]>;
}

const THREADS = new WeakMap<readonly SheetComment[], Threads>();

function threads(list: readonly SheetComment[]): Threads {
  let made = THREADS.get(list);
  if (!made) {
    const all = makeThreads(list);
    const byCell = new Map<string, CommentThread[]>();
    for (const thread of all) {
      const key = `${thread.cell.row}:${thread.cell.col}`;
      const there = byCell.get(key);
      if (there) there.push(thread);
      else byCell.set(key, [thread]);
    }
    THREADS.set(list, (made = { all, byCell }));
  }
  return made;
}

/** A sheet's threads, row by row. */
export function commentThreads(list: readonly SheetComment[]): readonly CommentThread[] {
  return threads(list).all;
}

/** The threads at a cell, the oldest first: one, but for people who began one at the same time. */
export function threadsAt(list: readonly SheetComment[], cell: CellCoord): readonly CommentThread[] {
  if (list.length === 0) return [];
  return threads(list).byCell.get(`${cell.row}:${cell.col}`) ?? [];
}
