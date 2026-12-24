/** Long work in slices: gives others a turn every 20 ms, stops when asked to, and says how far it is. */
import { type AbortSignalLike, nextTurn } from './platform.js';

const SLICE = 20;

export class Pace {
  private _since = Date.now();
  private _done = 0;
  private _from = 0;
  private _to = 1;

  constructor(
    private readonly _signal?: AbortSignalLike,
    private readonly _onProgress?: (done: number) => void
  ) {}

  /** Whether it is time for `pause()`; cheap enough to ask for every row. */
  get due(): boolean {
    return Date.now() - this._since >= SLICE;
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
