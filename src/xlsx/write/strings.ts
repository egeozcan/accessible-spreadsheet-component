/** Writes the shared list of texts. */
import { element } from '../xml.js';
import { encodeXString, textElement } from './xml.js';
import { NS } from './package.js';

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
