/** Long work in slices: gives others a turn every 20 ms, stops when asked to, and says how far it is. */
import { type AbortSignalLike, nextTurn } from './platform.js';

const SLICE = 20;

export class Pace {
  private _since = Date.now();
  private _done = 0;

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

  /** Say how much is done, 0 to 1 (it never goes back), and pause when it is time to. */
  async progress(done: number): Promise<void> {
    this.check();
    if (done > this._done) this._onProgress?.((this._done = Math.min(1, done)));
    if (this.due) await this.pause();
  }
}
