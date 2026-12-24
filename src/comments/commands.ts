/** What a user does with comments, as commands. */
import type { CellCoord, SelectionRange, SheetComment } from '../types.js';
import type { Operation } from '../collab/operation-types.js';
import { findObject, inRange, moveRange } from '../objects/collection.js';
import type { Command, SheetView } from '../objects/command.js';
import { type StructureChange, shiftIndex } from '../utils/references.js';
import { COMMENTS, commentThreads, threadsAt } from './comment.js';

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
  return onComment(sheetId, id, (comment) => {
    const { resolved: was, ...rest } = comment;
    if (Boolean(was) === resolved) return null;
    return [set(sheetId, resolved ? { ...rest, resolved: true } : rest)];
  });
}

/** Delete a comment; with the first one of a thread, its replies. */
export function removeComment(sheetId: string, id: string): Command {
  return onComment(sheetId, id, (comment, sheet) => {
    const replies = comment.parent === undefined ? sheet.objects().comments.filter((c) => c.parent === id) : [];
    return [comment, ...replies].map((c) => remove(sheetId, c.id));
  });
}

/** Every comment of the threads in a range. */
export function commentsIn(sheet: SheetView, range: SelectionRange): SheetComment[] {
  return commentThreads(sheet.objects().comments)
    .filter(({ cell }) => inRange(range, cell.row, cell.col))
    .flatMap(({ first, replies }) => [first, ...replies]);
}

/** Delete the comments of the cells of a range. */
export function removeComments(sheetId: string, range: SelectionRange): Command {
  return {
    sheet: sheetId,
    plan(view) {
      const sheet = view.sheet(sheetId);
      const ops = sheet ? commentsIn(sheet, range).map((c) => remove(sheetId, c.id)) : [];
      return ops.length > 0 ? ops : null;
    },
    follow(sheet, change) {
      if (sheet !== sheetId) return this;
      const moved = moveRange(range, change);
      return moved && removeComments(sheetId, moved);
    },
  };
}

/**
 * Move the threads of a range with its cells, which were cut and pasted with
 * the top left one at `to.cell`; threads in the cells they are pasted over go.
 */
export function moveComments(from: { sheet: string; range: SelectionRange }, to: { sheet: string; cell: CellCoord }): Command {
  const { range } = from;
  const rows = to.cell.row - range.start.row;
  const cols = to.cell.col - range.start.col;
  const target: SelectionRange = { start: to.cell, end: { row: range.end.row + rows, col: range.end.col + cols } };
  return {
    sheet: to.sheet,
    plan(view) {
      const source = view.sheet(from.sheet);
      const sheet = view.sheet(to.sheet);
      if (!source || !sheet) return null;
      const moving = commentsIn(source, range);
      const same = from.sheet === to.sheet;
      const ids = new Set(moving.map((c) => c.id));
      const over = commentsIn(sheet, target).filter((c) => !same || !ids.has(c.id));
      if (!same && isFull(sheet, moving.length - over.length)) return null;
      const placed = moving.flatMap((c): SheetComment[] => {
        const cell = { row: c.cell.row + rows, col: c.cell.col + cols };
        return cell.row >= 0 && cell.col >= 0 && cell.row < sheet.rows && cell.col < sheet.cols ? [{ ...c, cell }] : [];
      });
      const gone = same ? [] : moving.map((c) => remove(from.sheet, c.id));
      const ops = [...gone, ...over.map((c) => remove(to.sheet, c.id)), ...placed.map((c) => set(to.sheet, c))];
      return ops.length > 0 && (rows !== 0 || cols !== 0 || !same) ? ops : null;
    },
  };
}

/**
 * Paste copied comments as new ones: `comments` as they were when they were
 * copied, once for each of `offsets` (a small range pasted into a large
 * one). Threads in `over`, the cells pasted into, go.
 */
export function copyComments(
  sheetId: string,
  comments: readonly SheetComment[],
  offsets: ReadonlyArray<{ rows: number; cols: number }>,
  over: SelectionRange | null,
  newId: () => string
): Command {
  return {
    sheet: sheetId,
    plan(view) {
      const sheet = view.sheet(sheetId);
      if (!sheet) return null;
      const gone = over ? commentsIn(sheet, over) : [];
      if (isFull(sheet, comments.length * offsets.length - gone.length)) return null;
      const ops = gone.map((c) => remove(sheetId, c.id));
      for (const { rows, cols } of offsets) {
        const ids = new Map(comments.map((c) => [c.id, newId()]));
        for (const { parent, ...comment } of comments) {
          const cell = { row: comment.cell.row + rows, col: comment.cell.col + cols };
          if (cell.row < 0 || cell.col < 0 || cell.row >= sheet.rows || cell.col >= sheet.cols) continue;
          const thread = parent === undefined ? undefined : ids.get(parent);
          ops.push(set(sheetId, { ...comment, id: ids.get(comment.id)!, cell, ...(thread ? { parent: thread } : {}) }));
        }
      }
      return ops.length > 0 ? ops : null;
    },
  };
}
