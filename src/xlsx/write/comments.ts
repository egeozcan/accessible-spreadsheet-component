/**
 * Writes comments as the threads Excel has since 2018, and for each thread
 * the note it wants beside it: older versions, LibreOffice and openpyxl
 * read only that. A note is drawn as a shape in VML, or Excel shows none.
 */
import { type CellCoord, type SheetComment, coordToRef } from '../../types.js';
import { type CommentThread, MAX_COMMENT_LENGTH, commentThreads } from '../../comments/comment.js';
import type { CommentMemo } from '../memo.js';
import { THREAD_AUTHOR, guidOf } from '../comments.js';
import { attributes, element } from '../xml.js';
import { encodeXString, textElement } from './xml.js';
import { NS } from './package.js';
import type { BookWriting, SheetWriting } from './sheet.js';

const THREADS = 'http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments';
const RELATIONS = 'http://schemas.microsoft.com/office/2017/10/relationships';
const EXPLANATION =
  '[Threaded comment]\n\nYour version of Excel allows you to read this threaded comment; however, any edits to it will get removed if the file is opened in a newer version of Excel. Learn more: https://go.microsoft.com/fwlink/?linkid=870924\n\n';

/** A GUID made from texts, the same each time. */
function guidFrom(...texts: string[]): string {
  const words = [0x9e3779b9, 0x243f6a88, 0xb7e15162, 0xdeadbeef];
  for (const text of texts) {
    for (let i = 0; i <= text.length; i++) {
      // Between texts, what no text has
      const c = i < text.length ? text.charCodeAt(i) : 0x10000;
      for (let w = 0; w < 4; w++) words[w] = Math.imul(words[w] ^ (c + w), 0x01000193 + 2 * w) ^ (words[(w + 1) % 4] >>> 15);
    }
  }
  const hex = words.map((w) => (w >>> 0).toString(16).toUpperCase().padStart(8, '0')).join('');
  return `{${hex.slice(0, 8)}-${hex.slice(8, 12)}-4${hex.slice(13, 16)}-8${hex.slice(17, 20)}-${hex.slice(20)}}`;
}

interface BookComments {
  person(author: SheetComment['author']): string;
  ids: Set<string>;
  /** Shapes so far: their numbers are unique in the file */
  shapes: number;
}

const ofBook = new WeakMap<BookWriting, Promise<BookComments>>();

/** Everyone who wrote a comment, written before the first sheet that has some. */
async function peopleOf(book: BookWriting): Promise<BookComments> {
  const ids = new Map<string, string>();
  const key = ({ id, name }: SheetComment['author']) => JSON.stringify([id ?? null, name]);
  let people = '';
  for (const { comments = [] } of book.workbook.sheets) {
    for (const { author } of comments) {
      if (ids.has(key(author))) continue;
      const guid = guidFrom('person', key(author));
      ids.set(key(author), guid);
      people += element('person', { displayName: encodeXString(author.name), id: guid, userId: encodeXString(author.id ?? author.name), providerId: 'None' });
    }
  }
  const path = 'xl/persons/person.xml';
  await book.pkg.add(path, 'application/vnd.ms-excel.person+xml', element('personList', { xmlns: THREADS }, people));
  book.pkg.relate(book.path, `${RELATIONS}/person`, path);
  return { person: (author) => ids.get(key(author))!, ids: new Set(), shapes: 0 };
}

/** A time as files have it: in UTC without saying so, to a hundredth of a second or finer. */
function fileTime(at: string): string {
  const time = at.slice(0, -1);
  return time.includes('.') ? time.padEnd(22, '0') : `${time}.00`;
}

function shapesXml(cells: readonly CellCoord[], first: number): string {
  const blocks: number[] = [];
  for (let block = Math.floor(first / 1024); block <= Math.floor((first + cells.length - 1) / 1024); block++) blocks.push(block);
  const shapes = cells.map(({ row, col }, i) => {
    const top = Math.max(0, row - 1);
    return (
      `<v:shape id="_x0000_s${first + i}" type="#_x0000_t202" style="position:absolute;margin-left:80pt;margin-top:5pt;width:144pt;height:80pt;z-index:1;visibility:hidden" fillcolor="#ffffe1" o:insetmode="auto">` +
      '<v:fill color2="#ffffe1"/><v:shadow on="t" color="black" obscured="t"/><v:path o:connecttype="none"/><v:textbox style="mso-direction-alt:auto"><div style="text-align:left"></div></v:textbox>' +
      `<x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>${col + 1}, 15, ${top}, 10, ${col + 4}, 15, ${top + 5}, 4</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>${row}</x:Row><x:Column>${col}</x:Column></x:ClientData></v:shape>`
    );
  });
  return (
    '<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel">' +
    `<o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="${blocks.join(',')}"/></o:shapelayout>` +
    '<v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>' +
    `${shapes.join('')}</xml>`
  );
}

export async function writeComments(target: SheetWriting): Promise<void> {
  const { sheet, book } = target;
  const { pkg } = book;
  const all = commentThreads(sheet.comments ?? []);
  if (all.length === 0) return;
  let known = ofBook.get(book);
  if (!known) ofBook.set(book, (known = peopleOf(book)));
  const people = await known;

  const cells: CellCoord[] = [];
  let authors = '';
  let notes = '';
  let threads = '';
  for (let i = 0; i < all.length; ) {
    const { cell } = all[i];
    const here: CommentThread[] = [];
    for (; i < all.length && all[i].cell.row === cell.row && all[i].cell.col === cell.col; i++) here.push(all[i]);
    // Later threads at the same cell follow as replies: a file has one there
    const comments = here.flatMap((t) => [t.first, ...t.replies]);
    const resolved = here.every((t) => t.resolved);
    const ref = coordToRef(cell);
    if (here.length > 1) target.add('comment-details', cell);
    let root = '';
    let text = EXPLANATION;
    for (const comment of comments) {
      const own = guidOf(comment.id);
      const id = own && !people.ids.has(own) ? own : guidFrom('comment', sheet.id, comment.id);
      people.ids.add(id);
      if (comment.edited) target.add('comment-details', cell);
      threads += element(
        'threadedComment',
        { ref, dT: fileTime(comment.at), personId: people.person(comment.author), id, parentId: root || undefined, done: root === '' && resolved ? true : undefined },
        textElement('text', encodeXString(comment.text))
      );
      text += `${root ? 'Reply' : 'Comment'}:\n    ${comment.text}\n`;
      root ||= id;
      target.comments.push(memoOf(comment, { cell, first: comment === comments[0], resolved }));
    }
    authors += `<author>${THREAD_AUTHOR}${root}</author>`;
    notes += element('comment', { ref, authorId: cells.length, shapeId: 0, 'xr:uid': root }, `<text>${textElement('t', encodeXString(text.trimEnd().slice(0, MAX_COMMENT_LENGTH)))}</text>`);
    cells.push(cell);
    if (book.pace.due) await book.pace.pause();
  }

  const revisions = { 'xmlns:mc': 'http://schemas.openxmlformats.org/markup-compatibility/2006', 'mc:Ignorable': 'xr', 'xmlns:xr': 'http://schemas.microsoft.com/office/spreadsheetml/2014/revision' };
  const noteXml = `<comments${attributes({ xmlns: NS.main, ...revisions })}><authors>${authors}</authors><commentList>${notes}</commentList></comments>`;
  const threadXml = element('ThreadedComments', { xmlns: THREADS, 'xmlns:x': NS.main }, threads);
  const notePath = pkg.path('xl/comments#.xml');
  await pkg.add(notePath, 'application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml', noteXml);
  target.relate('comments', notePath);
  const threadPath = pkg.path('xl/threadedComments/threadedComment#.xml');
  await pkg.add(threadPath, 'application/vnd.ms-excel.threadedcomments+xml', threadXml);
  target.relate(`${RELATIONS}/threadedComment`, threadPath);
  // Each sheet's shapes have numbers from a block of 1024 of their own
  const first = (Math.floor(people.shapes / 1024) + 1) * 1024 + 1;
  people.shapes = first + cells.length;
  const shapePath = pkg.path('xl/drawings/vmlDrawing#.vml');
  await pkg.add(shapePath, 'application/vnd.openxmlformats-officedocument.vmlDrawing', shapesXml(cells, first), '');
  target.element('legacyDrawing', element('legacyDrawing', { 'r:id': target.relate('vmlDrawing', shapePath) }));
  target.related.push(noteXml, threadXml);
}

/** What the file doesn't say of a comment, or says otherwise. Not its text, nor who wrote it: what is deleted in Excel is to be gone from the file. */
function memoOf(comment: SheetComment, written: { cell: CellCoord; first: boolean; resolved: boolean }): CommentMemo {
  const { id, cell, at, edited, parent, resolved, author } = comment;
  const out: CommentMemo = { id };
  if (cell.row !== written.cell.row || cell.col !== written.cell.col) out.cell = cell;
  if (new Date(at).toISOString().replace('.000Z', 'Z') !== at) out.at = at;
  if (edited !== undefined) out.edited = edited;
  // The parent has another id in the file, and is always the first comment of the cell
  if (!written.first || parent !== undefined) out.parent = parent ?? null;
  if ((resolved ?? false) !== (written.first && written.resolved)) out.resolved = resolved ?? false;
  if (author.id === author.name) out.named = true;
  return out;
}
