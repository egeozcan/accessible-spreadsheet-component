/**
 * Reads comments: threads, and notes of the old kind, which become comments
 * without replies. A thread's own note only says to use a newer version and
 * is left. A note has no time in the file; it gets the time the file was
 * last saved, which it can't be younger than.
 */
import type { CellCoord, SheetComment } from '../../types.js';
import { COMMENTS, MAX_COMMENT_LENGTH, isCommentTime } from '../../comments/comment.js';
import { isRecord } from '../../objects/collection.js';
import { isObjectId } from '../../objects/kind.js';
import { THREAD_AUTHOR } from '../comments.js';
import type { CommentMemo } from '../memo.js';
import { COST } from './budget.js';
import { type BookReading, type SheetPart, type SheetReading, parseCell } from './sheet.js';
import { type XmlNode, boolAttr, child, children, decodeXString, indexAttr } from './xml.js';

const MAX_AUTHOR = 255;
/** For a note in a file that doesn't say when it was saved */
const NO_TIME = '1970-01-01T00:00:00Z';

const plain = (time: number) => new Date(time).toISOString().replace('.000Z', 'Z');

/** A time of a file, which is in UTC when it doesn't say so, as comments have it. */
function readTime(text: string | undefined): string | null {
  const given = (text ?? '').trim().replace(/(\.\d{3})\d+/, '$1');
  const at = Date.parse(/(Z|[+-]\d\d:\d\d)$/.test(given) ? given : `${given}Z`);
  const time = Number.isNaN(at) ? '' : plain(at);
  return isCommentTime(time) ? time : null;
}

const authorOf = ({ noAuthor }: BookReading, name: string | undefined, id?: string): SheetComment['author'] => {
  const known = decodeXString(name ?? '').slice(0, MAX_AUTHOR);
  const own = decodeXString(id ?? '').slice(0, MAX_AUTHOR);
  return { ...(own !== '' && own !== known ? { id: own } : {}), name: known.trim() === '' ? noAuthor : known };
};

interface BookComments {
  /** Who wrote what, by the ids of the file */
  people: Map<string, SheetComment['author']>;
  saved: string;
}

const ofBook = new WeakMap<BookReading, Promise<BookComments>>();

async function readBookComments(book: BookReading): Promise<BookComments> {
  const { pkg, relations } = book;
  const target = relations.find((r) => r.type === 'person' && !r.external)?.target;
  const peopleXml = target === undefined ? null : await pkg.text(target);
  const people = new Map<string, SheetComment['author']>();
  for (const { attrs } of peopleXml === null ? [] : children(pkg.parse(peopleXml, []), 'person')) {
    pkg.budget.spend(COST.item * 2);
    people.set(attrs.id ?? '', authorOf(book, attrs.displayName, attrs.userId));
  }
  let saved = NO_TIME;
  const properties = (await pkg.relations('')).find((r) => r.type === 'core-properties' && !r.external)?.target;
  if (properties !== undefined) {
    // What else is in them is for others to say
    const seen = pkg.seen.has(properties.toLowerCase());
    const root = (await pkg.xml(properties)) ?? undefined;
    if (!seen) pkg.seen.delete(properties.toLowerCase());
    saved = readTime(child(root, 'modified')?.text) ?? readTime(child(root, 'created')?.text) ?? NO_TIME;
  }
  return { people, saved };
}

const found = new WeakMap<SheetReading, SheetComment[]>();

/** Puts comments together with ids that are free on the sheet. */
class Collected {
  readonly comments: SheetComment[] = [];
  private readonly _ids = new Set<string>();
  private readonly _most: number;

  constructor(private readonly _sheet: SheetReading) {
    this._most = Math.min(COMMENTS.limit * 4, _sheet.book.limits.objectsPerSheet);
  }

  add(cell: CellCoord | null, comment: Omit<SheetComment, 'id' | 'cell'>, given?: string): SheetComment | null {
    const { limits } = this._sheet.book;
    const { text } = comment;
    if (!cell || cell.row >= limits.rows || cell.col >= limits.cols || text.trim() === '' || this.comments.length >= this._most) {
      this._sheet.add('comments', cell ?? {});
      return null;
    }
    const cut = text.slice(0, MAX_COMMENT_LENGTH);
    if (cut !== text) this._sheet.add('comment-details', cell);
    let id = (given ?? '').replace(/^\{(.*)\}$/, '$1');
    if (!isObjectId(id) || this._ids.has(id)) id = `comment${this.comments.length + 1}`;
    while (this._ids.has(id)) id += '-1';
    this._ids.add(id);
    const out: SheetComment = { id, cell, ...comment, text: cut };
    this.comments.push(out);
    this._sheet.uses(cell.row, cell.col);
    return out;
  }
}

async function readThreads(root: XmlNode, sheet: SheetReading, { people, saved }: BookComments, into: Collected): Promise<void> {
  const { pace } = sheet.book;
  /** The first comment of each thread by the ids of its comments in the file */
  const threads = new Map<string, SheetComment>();
  for (const node of children(root, 'threadedComment')) {
    if (pace.due) await pace.pause();
    const { ref, dT, personId, id, parentId, done } = node.attrs;
    const first = parentId === undefined ? undefined : threads.get(parentId);
    const cell = first?.cell ?? parseCell(ref);
    const comment = into.add(
      cell,
      {
        author: people.get(personId ?? '') ?? { name: sheet.book.noAuthor },
        text: decodeXString(child(node, 'text')?.text ?? ''),
        at: readTime(dT) ?? saved,
        ...(first ? { parent: first.id } : boolAttr(done) ? { resolved: true as const } : {}),
      },
      id
    );
    if (!comment) continue;
    if (id !== undefined) threads.set(id, first ?? comment);
    if (child(node, 'mentions') ?? child(node, 'extLst')) sheet.add('comment-details', comment.cell);
  }
}

/** The text of a note, and whether parts of it look different. */
function readNoteText(node: XmlNode | undefined): { text: string; rich: boolean } {
  const parts = node?.children.filter((c) => c.name === 't' || c.name === 'r') ?? [];
  const looks = new Set(parts.map((p) => JSON.stringify(child(p, 'rPr') ?? null)));
  return { text: decodeXString(parts.map((p) => (p.name === 't' ? p.text : children(p, 't').map((t) => t.text).join(''))).join('')), rich: looks.size > 1 };
}

async function readNotes(root: XmlNode, sheet: SheetReading, { saved }: BookComments, threaded: boolean, into: Collected): Promise<number> {
  const { pace } = sheet.book;
  const authors = children(child(root, 'authors'), 'author').map(({ text }) => {
    sheet.budget.spend(COST.item);
    return { thread: text.startsWith(THREAD_AUTHOR), author: authorOf(sheet.book, text) };
  });
  let notes = 0;
  for (const node of children(child(root, 'commentList'), 'comment')) {
    if (pace.due) await pace.pause();
    const by = authors[indexAttr(node.attrs.authorId) ?? -1];
    if (by?.thread && threaded) continue;
    const { text, rich } = readNoteText(child(node, 'text'));
    const comment = into.add(parseCell(node.attrs.ref), { author: !by || by.thread ? { name: sheet.book.noAuthor } : by.author, text, at: saved });
    if (!comment) continue;
    notes++;
    sheet.add('notes', comment.cell);
    if (rich) sheet.add('comment-details', comment.cell);
  }
  return notes;
}

export const COMMENTS_PART: SheetPart = {
  relations: ['comments', 'threadedComment'],

  async prepare(sheet) {
    const { book } = sheet;
    const { pkg } = book;
    const parts = sheet.relations.filter((r) => !r.external && (r.type === 'comments' || r.type === 'threadedComment'));
    if (parts.length === 0) return;
    let known = ofBook.get(book);
    if (!known) ofBook.set(book, (known = readBookComments(book)));
    const shared = await known;
    const into = new Collected(sheet);
    const read = async (type: string) => {
      const xml: string[] = [];
      for (const { target } of parts.filter((r) => r.type === type)) {
        const text = await pkg.text(target);
        if (text !== null) xml.push(text);
      }
      sheet.related.push(...xml);
      return xml.map((text) => pkg.parse(text));
    };
    const notes = await read('comments');
    const threads = await read('threadedComment');
    for (const root of threads) await readThreads(root, sheet, shared, into);
    const threaded = into.comments.length > 0;
    let count = 0;
    for (const root of notes) count += await readNotes(root, sheet, shared, threaded, into);
    // Notes that are always shown are no comments of ours
    for (const { target } of count > 0 ? sheet.relations.filter((r) => r.type === 'vmlDrawing' && !r.external) : []) {
      const drawn = (await pkg.text(target)) ?? '';
      let shown = 0;
      for (let at = -1; shown < count && (at = drawn.indexOf('<x:Visible', at + 1)) >= 0; ) shown++;
      if (shown > 0) sheet.add('comment-details', { count: shown });
    }
    found.set(sheet, into.comments);
  },

  finish(sheet) {
    const comments = found.get(sheet) ?? [];
    if (comments.length > 0) sheet.out.comments = comments;
  },
};

/** Comments of a file nobody changed, with what it doesn't say of them; as they are when it doesn't fit. */
export function recallComments(comments: readonly SheetComment[], memo: readonly CommentMemo[]): SheetComment[] {
  if (memo.length !== comments.length || !memo.every((m) => isRecord(m) && isObjectId(m.id)) || new Set(memo.map((m) => m.id)).size < memo.length) return [...comments];
  return comments.map((comment, i) => {
    const { id, cell, edited, parent, resolved, named } = memo[i];
    const { parent: _parent, resolved: _resolved, ...rest } = comment;
    const { name } = comment.author;
    const done = resolved ?? comment.resolved;
    return {
      ...rest,
      id,
      ...(cell ? { cell } : {}),
      ...(edited !== undefined ? { edited } : {}),
      ...(typeof parent === 'string' ? { parent } : {}),
      ...(done && typeof parent !== 'string' ? { resolved: true as const } : {}),
      ...(named ? { author: { id: name, name } } : {}),
    };
  });
}
