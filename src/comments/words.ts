/** Comments in words, in the reader's language. */
import type { SheetComment } from '../types.js';
import type { Localization } from '../i18n/messages.js';
import type { CommentThread } from './comment.js';

/** Who comments: `id` is the host's for the person, when it has one. */
export type CommentAuthor = SheetComment['author'];

/** Whether someone wrote a comment: by the host's id for them, or by name where there is none. */
export function isOwn({ author }: SheetComment, user: CommentAuthor): boolean {
  return author.id === undefined && user.id === undefined ? author.name === user.name : author.id === user.id;
}

const formats = new Map<string, Intl.DateTimeFormat>();

/** When it was written, as the reader has times: their language, their clock. */
export function commentTime(at: string, { tag }: Localization): string {
  let format = formats.get(tag);
  if (!format) formats.set(tag, (format = new Intl.DateTimeFormat(tag, { dateStyle: 'medium', timeStyle: 'short' })));
  return format.format(new Date(at));
}

/** The beginning of a text, in one line. */
export function excerpt(text: string, max: number): string {
  const line = text.slice(0, max * 4).replace(/\s+/g, ' ').trim();
  const characters = [...line];
  return characters.length > max ? `${characters.slice(0, max - 1).join('')}…` : line;
}

/** "comment by Ann, 2 replies" */
export function threadText(threads: readonly CommentThread[], l10n: Localization): string {
  const { comments } = l10n.strings;
  const [{ first, replies }] = threads;
  const text =
    threads.length > 1
      ? l10n.t(comments.markMore, { count: countOf(threads) })
      : replies.length > 0
        ? l10n.t(comments.markReplies, { name: first.author.name, count: replies.length })
        : l10n.t(comments.mark, { name: first.author.name });
  return threads.every((t) => t.resolved) ? l10n.t(comments.markResolved, { text }) : text;
}

export function countOf(threads: readonly CommentThread[]): number {
  return threads.reduce((count, { replies }) => count + 1 + replies.length, 0);
}
