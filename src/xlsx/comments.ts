/** What reading and writing comments share. */

/** A note that stands for a thread says so where notes have their author, with the thread's id. */
export const THREAD_AUTHOR = 'tc=';
const GUID = /^\{?([0-9A-F]{8}(-[0-9A-F]{4}){3}-[0-9A-F]{12})\}?$/i;

/** An id of ours that is a GUID already, as one in a file has it; null when it is none. */
export function guidOf(id: string): string | null {
  const m = GUID.exec(id);
  return m && m[1] === m[1].toUpperCase() ? `{${m[1]}}` : null;
}

/** A GUID made from texts, the same each time. */
export function guidFrom(...texts: string[]): string {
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

/** The id in the file of a comment whose own is no GUID, or one that another sheet has too. */
export const commentGuid = (sheet: string, comment: string): string => guidFrom('comment', sheet, comment);
