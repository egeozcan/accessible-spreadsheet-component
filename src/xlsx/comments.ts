/** What reading and writing comments share. */

/** A note that stands for a thread says so where notes have their author, with the thread's id. */
export const THREAD_AUTHOR = 'tc=';
/** Who wrote a note that has no author */
export const NO_AUTHOR = 'Unknown';
const GUID = /^\{?([0-9A-F]{8}(-[0-9A-F]{4}){3}-[0-9A-F]{12})\}?$/i;

/** An id of ours that is a GUID already, as one in a file has it; null when it is none. */
export function guidOf(id: string): string | null {
  const m = GUID.exec(id);
  return m && m[1] === m[1].toUpperCase() ? `{${m[1]}}` : null;
}
