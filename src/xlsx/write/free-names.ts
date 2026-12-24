/** Names in a file have to be different where ours need not be. */
import { foldCase } from '../../engine/values.js';

/** Names that are taken, ignoring case. */
export class TakenNames {
  private readonly _taken: Set<string>;
  /** Where to go on numbering a name, so that a thousand equal ones don't each count from the start */
  private readonly _next = new Map<string, number>();

  constructor(names: Iterable<string> = []) {
    this._taken = new Set(Array.from(names, foldCase));
  }

  has(name: string): boolean {
    return this._taken.has(foldCase(name));
  }

  /** Take a name, or the first with a number that is free. `numbered` has to give another one for each number from 1 */
  take(name: string, numbered: (n: number) => string): string {
    const key = foldCase(name);
    let free = name;
    let n = this._next.get(key) ?? 1;
    // Bound: each number is tried once for a name
    while (this._taken.has(foldCase(free))) free = numbered(n++);
    this._next.set(key, n);
    this._taken.add(foldCase(free));
    return free;
  }
}
