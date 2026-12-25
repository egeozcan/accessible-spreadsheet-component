/**
 * What the inline editor and the formula bar have in common: text areas that
 * look and behave like one-line inputs, except that Alt+Enter starts a new
 * line and that they grow with their text.
 */

/** A key press that belongs to an input method: Enter takes its suggestion, arrows go through its list. */
export const isComposing = (e: KeyboardEvent): boolean => e.isComposing || e.keyCode === 229;

export const isLineBreakKey = (e: KeyboardEvent): boolean =>
  e.key === 'Enter' && e.altKey && !e.ctrlKey && !e.metaKey && !e.shiftKey;

/** Some browsers send `beforeinput` for what `insertText()` does too */
let inserting = false;

/**
 * Whether this is Enter as a touch keyboard or an input method sends it,
 * without a key press of its own. In a text area it would start a new line,
 * where an input commits.
 */
export const isEnterInput = (e: InputEvent): boolean =>
  !inserting && (e.inputType === 'insertLineBreak' || e.inputType === 'insertParagraph');

/** Put text at the caret, in place of what is selected, as if it was typed: the browser's undo takes it back. */
export function insertText(field: HTMLTextAreaElement, text: string): void {
  inserting = true;
  try {
    // Deprecated, but the only way that keeps the undo history of a field
    if (field.matches(':focus') && document.execCommand?.('insertText', false, text)) return;
  } finally {
    inserting = false;
  }
  field.setRangeText(text, field.selectionStart, field.selectionEnd, 'end');
  field.dispatchEvent(new Event('input', { bubbles: true, composed: true }));
}

/**
 * Paste one line without the line end that comes with it: Excel copies a
 * cell as `12\r\n`, which is a 12. Every other line break is kept.
 */
export function pasteLine(e: ClipboardEvent): void {
  const line = /^([^\r\n]+)(?:\r\n?|\n)$/.exec(e.clipboardData?.getData('text/plain') ?? '');
  if (!line) return;
  e.preventDefault();
  insertText(e.currentTarget as HTMLTextAreaElement, line[1]);
}

/** Whether this key moves the caret to another line of the text: ArrowUp below its first line, ArrowDown above its last. */
export function canMoveLine({ value, selectionStart, selectionEnd }: HTMLTextAreaElement, key: string): boolean {
  if (key === 'ArrowUp') return value.slice(0, selectionStart).includes('\n');
  return key === 'ArrowDown' && value.slice(selectionEnd).includes('\n');
}

/** How much taller a field got than its styles make it, and how far it moved up for that, in px. */
export interface Growth {
  extra: number;
  up: number;
}

const NONE: Growth = { extra: 0, up: 0 };
const measured = new WeakMap<HTMLTextAreaElement, { key: string; growth: Growth }>();

/** Give a field back the size of its styles, without measuring it. */
export function shrinkField(field: HTMLTextAreaElement): void {
  if (!measured.delete(field)) return;
  for (const name of ['min-height', 'margin-top', 'padding-block', 'overflow-y']) field.style.removeProperty(name);
}

/**
 * Make a field as tall as its text needs, `most` px at the most, and center
 * a text that needs less, as an input does. With `room`, the px from its top
 * to where it would be cut off, it grows upwards when it has to.
 */
export function growField(field: HTMLTextAreaElement, most: number, room = Infinity): Growth {
  const { style, value, placeholder } = field;
  const key = [value, placeholder, style.height, field.clientWidth, most, room, field.scrollHeight].join('|');
  const last = measured.get(field);
  if (last?.key === key) return last.growth;

  const { scrollTop } = field;
  const { height } = style;
  for (const name of ['min-height', 'margin-top', 'padding-block']) style.removeProperty(name);
  const least = field.offsetHeight;
  if (least === 0) return NONE;
  const border = least - field.clientHeight;
  // Without a scrollbar, which would take some of the width
  style.overflowY = 'hidden';
  style.paddingBlock = '0';
  style.height = '0';
  // The one of its stylesheet would be measured in place of the text
  style.minHeight = '0';
  const text = field.scrollHeight;
  style.height = height;
  style.removeProperty('min-height');

  const tall = Math.max(least, Math.min(most, text + border));
  const growth = { extra: tall - least, up: Math.min(tall - least, Math.max(0, tall - room)) };
  if (growth.extra > 0) style.minHeight = `${tall}px`;
  if (growth.up > 0) style.marginTop = `${-growth.up}px`;
  style.paddingBlock = `${Math.max(0, Math.floor((tall - border - text) / 2))}px 0`;
  if (text > tall - border) style.overflowY = 'auto';
  // Typing at the end of a text that is taller keeps its last line in view
  field.scrollTop = field.selectionEnd === value.length && field.matches(':focus') ? field.scrollHeight : scrollTop;
  measured.set(field, { key: [value, placeholder, height, field.clientWidth, most, room, field.scrollHeight].join('|'), growth });
  return growth;
}
