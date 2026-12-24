/** Dialogs whose references follow rows, columns and sheets that change while they are open. */
import type { SelectionRange } from '../types.js';

/**
 * What a text in a field is, by how the dialog reads it when it is saved:
 * `cells` a reference or a list of them, `formula` a formula, both also
 * without a `=`; `text` text or a number unless it starts with `=` (`Q4` is
 * no cell there); `sheet` the name of a sheet. Names, titles, comments and
 * choices are none of these: they are never passed.
 */
export type TextKind = 'cells' | 'formula' | 'text' | 'sheet';

/**
 * A text with its references where their cells are now.
 *
 * @param of - `at`: the cells a formula is for, written for the first of them; `sheet`: the name of the sheet
 *   its references are on without one of their own (default: the one shown)
 */
export type MoveText = (text: string, kind: TextKind, of?: { at?: SelectionRange | null; sheet?: string }) => string;

/** A dialog with references in it. */
export interface Follows {
  follow(move: MoveText): void;
}

/**
 * Let a dialog rewrite what is typed in it; the caret stays where it is in the text.
 *
 * @param unread - Whether its fields are read when they are left (`change`): what is in the one with the focus is read first
 */
export function followTyped(root: ShadowRoot, updated: () => Promise<unknown>, move: () => void, unread = false): void {
  const focused = root.activeElement;
  const typing = focused instanceof HTMLInputElement && focused.type === 'text' ? focused : null;
  const before = typing?.value;
  const [start, end] = [typing?.selectionStart ?? 0, typing?.selectionEnd ?? 0];
  if (unread) typing?.dispatchEvent(new Event('change', { bubbles: true, composed: true }));
  move();
  if (!typing || before === undefined) return;
  void updated().then(() => {
    const { value } = typing;
    if (root.activeElement !== typing || value === before) return;
    let same = 0;
    while (same < before.length && before[same] === value[same]) same++;
    // What is after the caret stays after it
    const place = (at: number) => (at <= same ? at : Math.max(same, value.length - (before.length - at)));
    typing.setSelectionRange(place(start), place(end));
  });
}
