/** Text with line breaks: how it is edited, said, and searched. */

const LINE_BREAK = /\r\n?|\n/g;

/** With `\n` for every line break, which is all a text field has. */
export const plainBreaks = (text: string): string => text.replace(LINE_BREAK, '\n');

/** On one line, with a space for each line break. */
export const onOneLine = (text: string): string => text.replace(LINE_BREAK, ' ');

export const lineBreaks = (text: string): number => text.match(LINE_BREAK)?.length ?? 0;

/**
 * As it is said: a screen reader runs over a line break as over a space, so
 * lines that don't end with a punctuation mark get a comma.
 */
export function saidLines(text: string): string {
  if (lineBreaks(text) === 0) return text;
  const lines = text.split(LINE_BREAK).map((line) => line.trim()).filter(Boolean);
  return lines.map((line, i) => (i === lines.length - 1 ? line : line + (/\p{P}$/u.test(line) ? ' ' : ', '))).join('');
}
