/**
 * Reads comments: threads, and notes of the old kind, which become comments
 * without replies. A thread's own note only says to use a newer version and
 * is left. A note has no time in the file; it gets the time the file was
 * last saved, which it can't be younger than.
 */
import type { CellCoord, SheetComment } from '../../types.js';
import { COMMENTS, MAX_COMMENT_LENGTH, isCommentTime } from '../../comments/comment.js';
import { isObjectId } from '../../objects/kind.js';
import { THREAD_AUTHOR, commentGuid } from '../comments.js';
import { COST } from '../budget.js';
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
  const { pkg, pace, relations } = book;
  const target = relations.find((r) => r.type === 'person' && !r.external)?.target;
  const peopleXml = target === undefined ? null : await pkg.text(target);
  const people = new Map<string, SheetComment['author']>();
  await pace.each(peopleXml === null ? [] : children(await pkg.parse(peopleXml, []), 'person'), ({ attrs }) => {
    pace.budget.spend(COST.item * 2);
    people.set(attrs.id ?? '', authorOf(book, attrs.displayName, attrs.userId));
  });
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
  private _tries = 0;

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
    // Bound: once over the ids there are, as each try is another one
    while (this._ids.has(id)) id = `comment${this.comments.length + 1}-${++this._tries}`;
    this._ids.add(id);
    const out: SheetComment = { id, cell, ...comment, text: cut };
    this.comments.push(out);
    this._sheet.uses(cell.row, cell.col);
    return out;
  }
}

async function readThreads(root: XmlNode, sheet: SheetReading, { people, saved }: BookComments, into: Collected): Promise<void> {
  /** The first comment of each thread by the ids of its comments in the file */
  const threads = new Map<string, SheetComment>();
  await sheet.book.pace.each(children(root, 'threadedComment'), (node) => {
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
    if (!comment) return;
    if (id !== undefined) threads.set(id, first ?? comment);
    if (child(node, 'mentions') ?? child(node, 'extLst')) sheet.add('comment-details', comment.cell);
  }, 10);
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
  await pace.each(children(child(root, 'commentList'), 'comment'), (node) => {
    const by = authors[indexAttr(node.attrs.authorId) ?? -1];
    if (by?.thread && threaded) return;
    const { text, rich } = readNoteText(child(node, 'text'));
    const comment = into.add(parseCell(node.attrs.ref), { author: !by || by.thread ? { name: sheet.book.noAuthor } : by.author, text, at: saved });
    if (!comment) return;
    notes++;
    sheet.add('notes', comment.cell);
    if (rich) sheet.add('comment-details', comment.cell);
  }, 10);
  return notes;
}

export const COMMENTS_PART: SheetPart = {
  relations: ['comments', 'threadedComment'],

  async prepare(sheet) {
    const { book } = sheet;
    const { pkg, pace } = book;
    const parts = sheet.relations.filter((r) => !r.external && (r.type === 'comments' || r.type === 'threadedComment'));
    if (parts.length === 0) return;
    let known = ofBook.get(book);
    if (!known) ofBook.set(book, (known = readBookComments(book)));
    const shared = await known;
    const into = new Collected(sheet);
    const read = async (type: string) => {
      const roots: XmlNode[] = [];
      await pace.each(parts, async (part) => {
        const text = part.type === type ? await pkg.text(part.target) : null;
        if (text === null) return;
        sheet.relatedText(text);
        roots.push(await pkg.parse(text));
      });
      return roots;
    };
    const notes = await read('comments');
    const threads = await read('threadedComment');
    await pace.each(threads, (root) => readThreads(root, sheet, shared, into));
    const threaded = into.comments.length > 0;
    let count = 0;
    await pace.each(notes, async (root) => void (count += await readNotes(root, sheet, shared, threaded, into)));
    // Notes that are always shown are no comments of ours
    await pace.each(count > 0 ? sheet.relations : [], async ({ type, target, external }) => {
      const drawn = type === 'vmlDrawing' && !external ? ((await pkg.text(target)) ?? '') : '';
      let shown = 0;
      for (let at = -1; shown < count && (at = drawn.indexOf('<x:Visible', at + 1)) >= 0; shown++) if (pace.step()) await pace.pause();
      if (shown > 0) sheet.add('comment-details', { count: shown });
    });
    found.set(sheet, into.comments);
  },

  finish(sheet) {
    const comments = found.get(sheet) ?? [];
    if (comments.length > 0) sheet.out.comments = comments;
  },
};

/**
 * Comments with the ids they had. Which is which is known by their ids in
 * the file, which are made from them and which Excel keeps.
 * @param memo - The ids they had
 * @param sheet - The id the sheet had when it was written
 */
export function recallComments(comments: readonly SheetComment[], memo: readonly unknown[], sheet: string): SheetComment[] {
  const inFile = new Set(comments.map((c) => c.id));
  const known = new Map<string, string>();
  const own = new Set<string>();
  // Bound, here and below: once over what the memo has and over the comments, both counted when they were read
  for (const id of memo) {
    if (!isObjectId(id) || own.has(id)) continue;
    const given = commentGuid(String(sheet), id).slice(1, -1);
    if (!inFile.has(given) || known.has(given)) continue;
    known.set(given, id);
    own.add(id);
  }
  const ids = new Map<string, string>();
  for (const { id } of comments) {
    let as = known.get(id) ?? id;
    while (!known.has(id) && own.has(as)) as += '-1';
    own.add(as);
    ids.set(id, as);
  }
  return comments.map(({ parent, ...comment }) => ({ ...comment, id: ids.get(comment.id)!, ...(parent === undefined ? {} : { parent: ids.get(parent) ?? parent }) }));
}
