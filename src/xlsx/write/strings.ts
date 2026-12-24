/** Writes the shared list of texts. */
import { type Budget, COST } from '../budget.js';
import type { Pace } from '../pace.js';
import { attributes } from '../xml.js';
import { encodeXString, textElement } from './xml.js';
import { NS } from './package.js';

export class StringWriter {
  private readonly _index = new Map<string, number>();
  private _uses = 0;

  constructor(private readonly _budget: Budget) {}

  add(text: string): number {
    this._uses++;
    let index = this._index.get(text);
    if (index === undefined) {
      this._budget.spend(COST.item);
      this._index.set(text, (index = this._index.size));
    }
    return index;
  }

  get size(): number {
    return this._index.size;
  }

  async *xml(pace: Pace): AsyncGenerator<string> {
    yield `<sst${attributes({ xmlns: NS.main, count: this._uses, uniqueCount: this._index.size })}>`;
    for (const text of this._index.keys()) {
      if (pace.step(1 + (text.length >> 4))) await pace.pause();
      yield `<si>${textElement('t', encodeXString(text))}</si>`;
    }
    yield '</sst>';
  }
}
