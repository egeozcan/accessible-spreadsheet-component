/**
 * Cells can have comments, with replies, and a thread can be resolved.
 * `currentUser` says who writes here; people can change and delete only their
 * own comments. In a page with several users set it from your session.
 *
 * Try it: a cell with comments has a mark in its corner. Press Shift+F2 on
 * B3 (or rest the pointer on it) to read the thread, write a reply and press
 * Ctrl+Enter. The toolbar's Comments button lists all of them. Sort the
 * table: a comment goes with its cell.
 */
import 'y11n-spreadsheet';
import { gridFromRows } from './grid-from-rows.js';
import { stack } from './stack.js';

export default function comments() {
  const sheet = document.createElement('y11n-spreadsheet');
  sheet.rows = 14;
  sheet.cols = 7;
  sheet.currentUser = { id: 'u1', name: 'Ana' };
  sheet.setData(
    gridFromRows([
      ['Month', 'Revenue'],
      ['January', '41200'],
      ['February', '18900'],
      ['March', '43750'],
    ])
  );

  const bo = { id: 'u2', name: 'Bo' };
  const question = sheet.addComment(
    { row: 2, col: 1 },
    'Is February complete? It looks low.',
    { author: bo }
  );
  sheet.replyToComment(question, 'The Oslo branch is still missing.');
  const done = sheet.addComment({ row: 1, col: 1 }, 'Checked against the bank.');
  sheet.resolveComment(done);

  sheet.addEventListener('comment-change', () => {
    console.log('comments', sheet.getComments());
  });

  sheet.goTo('B3');

  const toolbar = document.createElement('y11n-toolbar');
  toolbar.target = sheet;
  toolbar.items = 'comments | sortAscending sortDescending | undo redo';
  return stack(toolbar, sheet);
}
