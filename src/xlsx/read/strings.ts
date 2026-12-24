/** Reads texts of cells: the shared list, and texts written into the cell itself. */
import type { Pace } from '../pace.js';
import { type Budget, COST } from './budget.js';
import { XmlReader, decodeXString } from './xml.js';

export interface SharedText {
  text: string;
  /** Parts of it had formats of their own */
  rich: boolean;
  /** As a cell stores it, once one does: a million of them can have the same one */
  literal?: Literal;
}

export interface Literal {
  raw: string;
  /** It was too long */
  cut: boolean;
}

/**
 * The text of the element whose `open` was just read (`<si>`, `<is>`), read
 * tag by tag: there can be a million of them.
 */
export function readText(reader: XmlReader): SharedText {
  const depth = reader.depth;
  let text = '';
  let formatted = 0;
  let collecting = false;
  while (reader.depth >= depth) {
    const event = reader.next();
    if (event === 'open') {
      if (reader.name === 't') collecting = true;
      // How a text is read aloud in Japanese is no part of it
      else if (reader.name === 'rPh') reader.skip();
      else if (reader.name === 'rPr') formatted++;
    } else if (event === 'text') {
      if (collecting) text = reader.append(text);
    } else if (event === 'close') collecting = false;
    else break;
  }
  return { text: decodeXString(text), rich: formatted > 0 };
}

export async function readStrings(xml: string | null, pace: Pace, budget: Budget): Promise<SharedText[]> {
  const out: SharedText[] = [];
  if (xml === null) return out;
  const reader = new XmlReader(xml, budget);
  for (let event = reader.next(); event !== 'end'; event = reader.next()) {
    if (event !== 'open' || reader.name !== 'si') continue;
    const text = readText(reader);
    budget.spend(COST.item + text.text.length);
    out.push(text);
    if (pace.due) await pace.pause();
  }
  return out;
}
