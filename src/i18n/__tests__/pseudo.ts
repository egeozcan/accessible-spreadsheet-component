/**
 * A pseudo-locale for tests: every message wrapped in `⟦…⟧`, so text that a
 * component shows without going through the string tables stands out.
 */
import type { Message } from '../messages.js';
import type { SpreadsheetStrings } from '../strings.js';
import { enStrings } from '../strings-en.js';

function wrap(message: Message): Message {
  if (typeof message === 'string') return `⟦${message}⟧`;
  const out: Record<string, string> = {};
  for (const [form, text] of Object.entries(message)) if (text !== undefined) out[form] = `⟦${text}⟧`;
  return out as unknown as Message;
}

/** `strings` (default English) with every message wrapped in `⟦…⟧`. */
export function pseudoStrings(strings: SpreadsheetStrings = enStrings): SpreadsheetStrings {
  const out: Record<string, Record<string, Message>> = {};
  for (const [ns, messages] of Object.entries(strings) as Array<[string, Record<string, Message>]>) {
    out[ns] = {};
    for (const [key, message] of Object.entries(messages)) out[ns][key] = wrap(message);
  }
  return out as unknown as SpreadsheetStrings;
}
