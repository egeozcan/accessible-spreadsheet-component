/**
 * Long work in slices: gives others a turn every 20 ms, stops when asked to,
 * and says how far it is. Every loop over something a file or a workbook has
 * any number of goes through `each()`, or asks `step()`: that is where the
 * work is counted, where others get their turn and where the signal is
 * heard, so none of the three can be forgotten alone.
 */
import { Budget } from './budget.js';
import { type AbortSignalLike, nextTurn } from './platform.js';

const SLICE = 20;
/** Steps between two looks at the clock */
const UNSEEN = 100;

export class Pace {
  private _since = Date.now();
  private _unseen = 0;
  /** Said to be time for a pause, which didn't come: whoever asks next is told so again */
  private _late = false;
  private _done = 0;
  private _from = 0;
  private _to = 1;

  constructor(
    private readonly _signal?: AbortSignalLike,
    private readonly _onProgress?: (done: number) => void,
    /** One for all of the work */
    readonly budget = new Budget()
  ) {}

  /** Whether it is time for `pause()`. */
  get due(): boolean {
    return Date.now() - this._since >= SLICE;
  }

  /** Count steps of work. Whether it is time for `pause()`; cheap enough for every step of a loop. */
  step(steps = 1): boolean {
    this.budget.work(steps);
    if ((this._unseen += steps) < UNSEEN) return this._late;
    this._unseen = 0;
    return (this._late = this.due);
  }

  /** Go through any number of things, one after the other; `steps` is what each one costs. */
  async each<T>(items: Iterable<T>, visit: (item: T, index: number) => void | Promise<void>, steps = 1): Promise<void> {
    let index = 0;
    for (const item of items) {
      if (this.step(steps)) await this.pause();
      const done = visit(item, index++);
      if (done) await done;
    }
  }

  /** Throws the signal's reason when the work was aborted. */
  check(): void {
    if (this._signal?.aborted) throw this._signal.reason ?? new Error('Aborted');
  }

  async pause(): Promise<void> {
    this.check();
    await nextTurn();
    this.check();
    this._since = Date.now();
    this._late = false;
  }

  /** The share of all the work that comes next: `progress()` is about it from now on. */
  stage(from: number, to: number): void {
    this._from = from;
    this._to = to;
  }

  /** Say how much of the stage is done, 0 to 1, and pause when it is time to. What is reported never goes back. */
  async progress(done: number): Promise<void> {
    this.check();
    const all = Math.min(1, this._from + (this._to - this._from) * done);
    if (all > this._done) this._onProgress?.((this._done = all));
    if (this.due) await this.pause();
  }
}
