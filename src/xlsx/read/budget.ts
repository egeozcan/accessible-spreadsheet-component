/**
 * What a file may make us build, all its parts together. An archive of a few
 * hundred kB can hold many million elements, and running out of memory can't
 * be caught. So whatever there can be any number of, by the file alone, is
 * counted where it is made, by about how many bytes it takes. (Cells have
 * limits of their own.)
 */
import { tooLarge } from '../errors.js';

const MAX_BUILT = 400e6;

/** About how many bytes things take */
export const COST = {
  /** An element, without its attributes */
  node: 120,
  /** The attributes of one, when it has any, and each of them; both without their text */
  attributes: 200,
  attribute: 80,
  /** A text, without its characters */
  text: 40,
  /** A small object, or an entry of a map or a set */
  item: 100,
  /** A range, and the part of it that is on the sheet */
  range: 300,
  /** Each character of a list, taken apart */
  split: 16,
} as const;

export class Budget {
  private _used = 0;

  spend(bytes: number): void {
    this._used += bytes;
    if (this._used > MAX_BUILT) throw tooLarge('it has more in it than can be held in memory');
  }

  /** For work that keeps nothing of what it builds but a result with limits of its own. */
  lend<T>(work: () => T): T {
    const before = this._used;
    const result = work();
    this._used = before;
    return result;
  }
}
