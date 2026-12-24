import type { ReactiveController, ReactiveControllerHost } from 'lit';

/** A dialog or popup that is a component of its own. */
interface DialogElement extends HTMLElement {
  readonly updateComplete?: Promise<unknown>;
  focusInitial?(): void;
}

/** The popups the grid renders itself, and where the focus starts in them */
const POPUP = '[role="dialog"]';
const FIRST = 'input:not(:disabled), select, [tabindex="0"], button:not(:disabled)';

/**
 * Keeps the focus when a render takes away the element it was on, by
 * whomever the change was:
 *
 * - on the active cell: merged cells are drawn in the place of their first
 *   visible cell, which is another one once a row or column of them is
 *   hidden, shown or filtered. The view stays where it is. There it goes too
 *   from anything else of the grid that is no longer drawn, a menu or the
 *   sheet tabs with the last but one sheet, and is then brought into view.
 * - in a dialog or popup that stays open: what the control was for is gone, a
 *   rule in the list of them or a comment.
 */
export class FocusKeeper implements ReactiveController {
  private _held: Element | null = null;
  private _dialog: DialogElement | null = null;

  constructor(
    private readonly _host: ReactiveControllerHost & HTMLElement,
    /** The element of the active cell */
    private readonly _active: () => HTMLElement | null | undefined
  ) {
    _host.addController(this);
  }

  hostUpdate(): void {
    const focused = this._host.shadowRoot?.activeElement;
    this._held = focused ?? null;
    this._dialog = focused && 'focusInitial' in focused ? (focused as DialogElement) : (focused?.closest<HTMLElement>(POPUP) ?? null);
  }

  hostUpdated(): void {
    const held = this._held;
    const dialog = this._dialog;
    this._held = this._dialog = null;
    if (dialog?.isConnected) return void this._keepIn(dialog);
    if (!held || held.isConnected || !this._host.isConnected) return;
    if (isLost()) this._active()?.focus({ preventScroll: held.matches('.ls-cell') });
  }

  /** A dialog draws itself after the grid, and may have a place of its own for the focus. */
  private async _keepIn(dialog: DialogElement): Promise<void> {
    await dialog.updateComplete;
    if (!dialog.isConnected || !isLost()) return;
    if (dialog.focusInitial) dialog.focusInitial();
    else dialog.querySelector<HTMLElement>(FIRST)?.focus();
  }
}

/** Whether the focus is nowhere, and not on something else by now. */
function isLost(): boolean {
  const now = document.activeElement;
  return !now || now === document.body;
}
