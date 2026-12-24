import type { ReactiveController, ReactiveControllerHost } from 'lit';

/**
 * Keeps the focus on the active cell when a render takes away the element it
 * was on: merged cells are drawn in the place of their first visible cell,
 * which is another one once a row or column of them is hidden, shown or
 * filtered, by anyone. The view stays where it is.
 */
export class FocusKeeper implements ReactiveController {
  private _held: Element | null = null;

  constructor(
    private readonly _host: ReactiveControllerHost & HTMLElement,
    /** What cells are */
    private readonly _cells: string,
    /** The element of the active cell */
    private readonly _active: () => HTMLElement | null | undefined
  ) {
    _host.addController(this);
  }

  hostUpdate(): void {
    const focused = this._host.shadowRoot?.activeElement;
    this._held = focused?.matches(this._cells) ? focused : null;
  }

  hostUpdated(): void {
    const held = this._held;
    this._held = null;
    if (!held || held.isConnected || !this._host.isConnected) return;
    // Lost, not moved to something else
    const now = document.activeElement;
    if (!now || now === document.body) this._active()?.focus({ preventScroll: true });
  }
}
