/**
 * Where the grid is scrolled to. Rows and columns are drawn by the position
 * known here, which stays the wanted one while the grid has no size (in a
 * hidden tab panel, out of the document): an element says 0 then, and can't
 * be scrolled. It gets there when it has a size again.
 */
export interface ScrolledGrid {
  /** What scrolls; null before the first render */
  readonly element: HTMLElement | null | undefined;
  readonly updateComplete: Promise<unknown>;
  /** The position rows and columns are drawn by */
  top: number;
  left: number;
  requestUpdate(): void;
  /** Bring the active cell into view */
  showActive(): void;
}

export class ScrollPlace {
  /** How often `to()` was called */
  private _times = 0;
  /** Whether sizes are observed: without that nothing tells when there is one again */
  private _observed = false;
  /** Whether the element isn't where it is to be, for want of a size */
  private _waits = false;
  /** Whether a cell was gone to meanwhile: how much is in view is only known later */
  private _shows = false;

  constructor(private readonly _grid: ScrolledGrid) {}

  private get _sized(): boolean {
    return !this._observed || !!this._grid.element?.clientHeight;
  }

  /** Whether what the element says of its position counts. */
  get isKnown(): boolean {
    return !this._waits && this._sized;
  }

  get position(): { top: number; left: number } {
    const { element, top, left } = this._grid;
    return element && this.isKnown ? { top: element.scrollTop, left: element.scrollLeft } : { top, left };
  }

  /**
   * Scroll to a position, near or far, and stay there: rows snap only to
   * those that are drawn, so it is done again once those there are.
   */
  to(top: number, left: number): void {
    const grid = this._grid;
    const el = grid.element;
    if (!el) return;
    if (!this._sized) {
      this._waits = true;
      [grid.top, grid.left] = [top, left];
      return;
    }
    el.style.scrollSnapType = 'none';
    grid.top = el.scrollTop = top;
    grid.left = el.scrollLeft = left;
    const times = ++this._times;
    void grid.updateComplete.then(() => {
      if (times !== this._times) return; // The last one gets there, for all
      el.style.scrollSnapType = '';
      if (!this.isKnown) return;
      el.style.scrollSnapType = 'none';
      el.scrollTop = grid.top;
      el.scrollLeft = grid.left;
      // The browser keeps it within what there is, without an event when that is where it was
      grid.top = el.scrollTop;
      grid.left = el.scrollLeft;
      el.style.scrollSnapType = '';
    });
  }

  /** The active cell was gone to, as far as can be told without a size. */
  shown(): void {
    if (!this._sized) this._shows = true;
  }

  /** It left the document, where it forgets its position. */
  left(): void {
    if (this._observed) this._waits = true;
  }

  /** Its size is another, or observed from now on. */
  resized(): void {
    this._observed = true;
    if (!this._sized) this._waits = true;
    else if (this._waits) {
      const shows = this._shows;
      this._waits = this._shows = false;
      const { top, left } = this._grid;
      this._grid.requestUpdate();
      this.to(top, left);
      if (shows) void this._grid.updateComplete.then(() => this._grid.showActive());
    }
  }
}
