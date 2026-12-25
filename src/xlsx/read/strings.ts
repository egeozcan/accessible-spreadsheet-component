/** Reads texts of cells: the shared list, and texts written into the cell itself. */
import type { Pace } from '../pace.js';
import { COST } from '../budget.js';
import { XmlReader, decodeXString } from './xml.js';

export interface SharedText {
  text: string;
  /** Characters after these, which were not kept: no cell has room for them */
  more: number;
  /** Parts of it had formats of their own */
  rich: boolean;
  /** As a cell stores it, once one does: a million of them can have the same one */
  literal?: Literal;
}

export interface Literal {
  raw: string;
  /** How many characters were too many */
  cut: number;
}

/** Characters of a cell's text or formula that are kept, escaped as they are in the file: what is used of it has 32,767 */
const MOST = 1 << 19;

/** The text or formula of a cell, put together from its pieces: it may be as long as the file. */
export class CellText {
  text = '';
  more = 0;

  /** The text at hand. */
  add(reader: XmlReader): void {
    if (this.text.length < MOST) this.text = reader.append(this.text);
    else this.more += reader.text.length;
  }
}

/**
 * The text of the element whose `open` was just read (`<si>`, `<is>`), read
 * tag by tag: there can be a million of them.
 */
export async function readText(reader: XmlReader, pace: Pace): Promise<SharedText> {
  const depth = reader.depth;
  const text = new CellText();
  let formatted = 0;
  let collecting = false;
  while (reader.depth >= depth) {
    if (reader.step()) await pace.pause();
    const event = reader.next();
    if (event === 'open') {
      if (reader.name === 't') collecting = true;
      // How a text is read aloud in Japanese is no part of it
      else if (reader.name === 'rPh') await reader.leave();
      else if (reader.name === 'rPr') formatted++;
    } else if (event === 'text') {
      if (collecting) text.add(reader);
    } else if (event === 'close') collecting = false;
    else break;
  }
  return { text: decodeXString(text.text), more: text.more, rich: formatted > 0 };
}

export async function readStrings(xml: string | null, pace: Pace): Promise<SharedText[]> {
  const out: SharedText[] = [];
  if (xml === null) return out;
  const reader = new XmlReader(xml, pace);
  for (let event = reader.next(); event !== 'end'; event = reader.next()) {
    if (reader.step()) await pace.pause();
    if (event !== 'open' || reader.name !== 'si') continue;
    const text = await readText(reader, pace);
    pace.budget.spend(COST.item + text.text.length);
    out.push(text);
  }
  return out;
}
