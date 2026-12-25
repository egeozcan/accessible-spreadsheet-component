/**
 * A large change applied in chunks, one per frame, so that the page stays
 * responsive, which can be finished at once when something else has to come
 * after it (what a server says in a co-edited workbook).
 */
export interface ProgressiveWork {
  /** How many things to do, and how many of them per frame */
  size: number;
  chunk: number;
  /** Whether to go on: false when what it was made for is gone */
  valid(): boolean;
  apply(from: number, to: number): void;
  /** In the same task as the last chunk; not `made` when it was given up */
  end(made: boolean): void;
}

export class Progressive {
  /** Resolves after `end()` */
  readonly done: Promise<void>;
  private _resolve!: () => void;
  private _at = 0;
  private _ended = false;

  /** Applies the first chunk. */
  constructor(private readonly _work: ProgressiveWork) {
    this.done = new Promise((resolve) => (this._resolve = resolve));
    this._next();
  }

  /** Do the rest now. Nothing when it has ended, or is ending. */
  finish(): void {
    if (!this._ended) this._step(this._work.size);
  }

  private _next = (): void => {
    if (this._ended) return;
    this._step(this._at + this._work.chunk);
    if (!this._ended) requestAnimationFrame(this._next);
  };

  private _step(to: number): void {
    const { size, valid, apply, end } = this._work;
    const made = valid();
    if (made) {
      apply(this._at, Math.min(to, size));
      this._at = to;
      if (to < size) return;
    }
    this._ended = true;
    try {
      end(made);
    } finally {
      this._resolve();
    }
  }
}
