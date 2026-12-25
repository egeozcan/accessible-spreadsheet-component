/** What a user does with comments, as commands. */
import type { CellCoord, SelectionRange, SheetComment } from '../types.js';
import type { Operation } from '../collab/operation-types.js';
import { findObject, inRange, moveRange } from '../objects/collection.js';
import type { Command, SheetView } from '../objects/command.js';
import { type StructureChange, shiftIndex } from '../utils/references.js';
import { COMMENTS, type CommentThread, commentThreads, threadsAt } from './comment.js';

/** A comment before it has a place. */
export type NewComment = Pick<SheetComment, 'id' | 'author' | 'text' | 'at'>;

const set = (sheet: string, object: SheetComment): Operation => ({ type: 'setObject', sheet, list: 'comments', object });
const remove = (sheet: string, id: string): Operation => ({ type: 'removeObject', sheet, list: 'comments', id });

function movedCell(cell: CellCoord, change: StructureChange): CellCoord | null {
  const to = shiftIndex(cell[change.axis], change);
  return to === null ? null : { ...cell, [change.axis]: to };
}

/** A command on one comment as it is when it is made. */
function onComment(sheetId: string, id: string, plan: (comment: SheetComment, sheet: SheetView) => Operation[] | null): Command {
  return {
    sheet: sheetId,
    plan(view) {
      const sheet = view.sheet(sheetId);
      const comment = sheet && findObject(sheet.objects().comments, id);
      return comment ? plan(comment, sheet) : null;
    },
  };
}

function isFull(sheet: SheetView, more = 1): boolean {
  return sheet.objects().comments.length + more > COMMENTS.limit;
}

/** Comment on a cell. Where there is a thread by now (someone began one meanwhile), it is a reply in it. */
export function addComment(sheetId: string, cell: CellCoord, comment: NewComment): Command {
  return {
    sheet: sheetId,
    plan(view) {
      const sheet = view.sheet(sheetId);
      if (!sheet || cell.row >= sheet.rows || cell.col >= sheet.cols || isFull(sheet)) return null;
      const [thread] = threadsAt(sheet.objects().comments, cell);
      return [set(sheetId, { ...comment, cell: { ...cell }, ...(thread ? { parent: thread.first.id } : {}) })];
    },
    follow(sheet, change) {
      if (sheet !== sheetId) return this;
      const moved = movedCell(cell, change);
      return moved && addComment(sheetId, moved, comment);
    },
  };
}

/** Reply in the thread a comment is in. */
export function replyToComment(sheetId: string, to: string, comment: NewComment): Command {
  return onComment(sheetId, to, (parent, sheet) => {
    if (isFull(sheet)) return null;
    const { comments } = sheet.objects();
    const first = (parent.parent !== undefined && findObject(comments, parent.parent)) || parent;
    return [set(sheetId, { ...comment, cell: first.cell, parent: first.id })];
  });
}

export function editComment(sheetId: string, id: string, text: string, edited: string): Command {
  return onComment(sheetId, id, (comment) => (comment.text === text ? null : [set(sheetId, { ...comment, text, edited })]));
}

/** Resolve a thread or open it again: `id` is its first comment. */
export function resolveThread(sheetId: string, id: string, resolved: boolean): Command {
  return onComment(sheetId, id, (comment, sheet) => {
    const { resolved: was, parent, ...rest } = comment;
    // Only a thread can be: a reply whose first comment is gone becomes one
    if (Boolean(was) === resolved || (parent !== undefined && findObject(sheet.objects().comments, parent))) return null;
    return [set(sheetId, resolved ? { ...rest, resolved: true } : rest)];
  });
}

/** Delete a comment; with the first one of a thread, its replies. */
export function removeComment(sheetId: string, id: string): Command {
  return onComment(sheetId, id, (comment, sheet) => {
    const replies = sheet.objects().comments.filter((c) => c.parent === id);
    return [comment, ...replies].map((c) => remove(sheetId, c.id));
  });
}

/** Every comment of the threads in a range. */
export function commentsIn(sheet: SheetView, range: SelectionRange, among: (first: SheetComment) => boolean = () => true): SheetComment[] {
  return commentThreads(sheet.objects().comments)
    .filter(({ first, cell }) => inRange(range, cell.row, cell.col) && among(first))
    .flatMap(({ first, replies }) => [first, ...replies]);
}

/** Delete the threads of the cells of a range, or those of them that may be. */
export function removeComments(sheetId: string, range: SelectionRange, mayRemove: (first: SheetComment) => boolean = () => true): Command {
  return {
    sheet: sheetId,
    plan(view) {
      const sheet = view.sheet(sheetId);
      const ops = sheet ? commentsIn(sheet, range, mayRemove).map((c) => remove(sheetId, c.id)) : [];
      return ops.length > 0 ? ops : null;
    },
    follow(sheet, change) {
      if (sheet !== sheetId) return this;
      const moved = moveRange(range, change);
      return moved && removeComments(sheetId, moved, mayRemove);
    },
  };
}

/** A cell and where what is in it goes. */
export interface CellPair {
  from: CellCoord;
  to: CellCoord;
}

const keyOf = ({ row, col }: CellCoord): string => `${row}:${col}`;

const everyone = (): boolean => true;

/** Every comment of a thread. */
const all = ({ first, replies }: CommentThread): SheetComment[] => [first, ...replies];

/** What is said in a thread, by whom and when: what a copy of it has too. */
const said = (thread: CommentThread): string =>
  JSON.stringify([Boolean(thread.resolved), ...all(thread).map(({ author, at, text, edited }) => [author.id, author.name, at, text, edited])]);

/**
 * Move threads with the cells they are in, which were cut from one sheet and
 * pasted into another or the same. `comments` are the sheet's when it was
 * cut: threads are moved from where they are by now, with the replies they
 * got since. Threads in the cells they are pasted over go, those that may be
 * removed.
 */
export function moveComments(
  from: string,
  to: string,
  comments: readonly SheetComment[],
  cells: readonly CellPair[],
  mayRemove: (first: SheetComment) => boolean = everyone
): Command {
  const targets = new Map<string, CellCoord>();
  for (const pair of cells) if (!targets.has(keyOf(pair.from))) targets.set(keyOf(pair.from), pair.to);
  const places = new Map(commentThreads(comments).flatMap(({ first, cell }) => (targets.has(keyOf(cell)) ? [[first.id, targets.get(keyOf(cell))!]] : [])));
  return {
    sheet: to,
    plan(view) {
      const source = view.sheet(from);
      const sheet = view.sheet(to);
      if (!source || !sheet) return null;
      const same = from === to;
      const moving = commentThreads(source.objects().comments)
        .filter(({ first }) => places.has(first.id))
        .flatMap(({ first, replies }) => [first, ...replies].map((c) => ({ ...c, cell: places.get(first.id)! })));
      const ids = new Set(moving.map((c) => c.id));
      const written = new Set(cells.map((c) => keyOf(c.to)));
      const over = commentThreads(sheet.objects().comments)
        .filter(({ first, cell }) => written.has(keyOf(cell)) && mayRemove(first))
        .flatMap(all)
        .filter((c) => !same || !ids.has(c.id));
      if (!same && isFull(sheet, moving.length - over.length)) return null;
      const placed = moving.filter(({ id, cell }) => {
        const was = same && findObject(source.objects().comments, id)?.cell;
        return cell.row < sheet.rows && cell.col < sheet.cols && !(was && was.row === cell.row && was.col === cell.col);
      });
      const gone = same ? [] : moving.map((c) => remove(from, c.id));
      const ops = [...gone, ...over.map((c) => remove(to, c.id)), ...placed.map((c) => set(to, c))];
      return ops.length > 0 ? ops : null;
    },
  };
}

/**
 * Paste copied comments as new ones: `comments` are the sheet's when it was
 * copied. Threads in the cells they are pasted into go, those that may be
 * removed; with `every`, those in every cell pasted into, also where the
 * copied one had none. One that stays is not pasted on top of itself.
 */
export function copyComments(
  sheetId: string,
  comments: readonly SheetComment[],
  cells: readonly CellPair[],
  every: boolean,
  newId: () => string,
  mayRemove: (first: SheetComment) => boolean = everyone
): Command {
  const copied = new Map(cells.map(({ from }) => [keyOf(from), threadsAt(comments, from)]));
  return {
    sheet: sheetId,
    plan(view) {
      const sheet = view.sheet(sheetId);
      if (!sheet) return null;
      const written = cells.filter(({ from, to }) => to.row < sheet.rows && to.col < sheet.cols && (every || copied.get(keyOf(from))!.length > 0));
      const cellsWritten = new Set(written.map(({ to }) => keyOf(to)));
      const there = commentThreads(sheet.objects().comments).filter(({ cell }) => cellsWritten.has(keyOf(cell)));
      const gone = there.filter(({ first }) => mayRemove(first)).flatMap(all);
      const staying = new Set(there.filter(({ first }) => !mayRemove(first)).map((thread) => `${keyOf(thread.cell)} ${said(thread)}`));
      const ops = gone.map((c) => remove(sheetId, c.id));
      let more = -gone.length;
      for (const { from, to } of written) {
        for (const thread of copied.get(keyOf(from))!) {
          if (staying.has(`${keyOf(to)} ${said(thread)}`)) continue;
          const { first, replies } = thread;
          const { parent: _parent, ...start } = first;
          const id = newId();
          more += 1 + replies.length;
          ops.push(set(sheetId, { ...start, id, cell: to }), ...replies.map((c) => set(sheetId, { ...c, id: newId(), cell: to, parent: id })));
        }
      }
      return ops.length === 0 || isFull(sheet, more) ? null : ops;
    },
  };
}
