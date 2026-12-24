/** Texts of cells: the shared list both ways, and texts written into the cell itself. */
import { NS } from './package.js';
import type { Pace } from './pace.js';
import { XmlReader, decodeXString, element, encodeXString, textElement } from './xml.js';

export interface SharedText {
  text: string;
  /** Parts of it had formats of their own */
  rich: boolean;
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
      if (collecting) text += reader.text;
    } else if (event === 'close') collecting = false;
    else break;
  }
  return { text: decodeXString(text), rich: formatted > 0 };
}

export async function readStrings(xml: string | null, pace: Pace): Promise<SharedText[]> {
  const out: SharedText[] = [];
  if (xml === null) return out;
  const reader = new XmlReader(xml);
  for (let event = reader.next(); event !== 'end'; event = reader.next()) {
    if (event !== 'open' || reader.name !== 'si') continue;
    out.push(readText(reader));
    if (pace.due) await pace.pause();
  }
  return out;
}

export class StringWriter {
  private readonly _index = new Map<string, number>();
  private _uses = 0;

  add(text: string): number {
    this._uses++;
    let index = this._index.get(text);
    if (index === undefined) this._index.set(text, (index = this._index.size));
    return index;
  }

  get size(): number {
    return this._index.size;
  }

  xml(): string {
    let items = '';
    for (const text of this._index.keys()) items += `<si>${textElement('t', encodeXString(text))}</si>`;
    return element('sst', { xmlns: NS.main, count: this._uses, uniqueCount: this._index.size }, items);
  }
}
