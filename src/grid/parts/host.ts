/**
 * What the parts of the grid's own interface (find bar, filter menu, popups
 * over the cells) have in common. A part holds its state and its keyboard
 * logic and renders itself; what it may do to the grid is its host interface,
 * and the grid only opens it, closes it and puts it in its template.
 */
import type { GridStrings } from '../../i18n/strings.js';
import type { Localization, MessageParams } from '../../i18n/messages.js';
import type { LocaleDefinition } from '../../locale/locale.js';
import type { CellCoord, SelectionRange } from '../../types.js';
import type { Place } from '../held-places.js';

export interface PartHost {
  /** Where the grid renders, to find a part's own elements in */
  readonly renderRoot: HTMLElement | DocumentFragment;
  readonly updateComplete: Promise<boolean>;
  readonly l10n: Localization;
  /** The reader's locale; null when none is set */
  readonly locale: LocaleDefinition | null;
  t(key: keyof GridStrings, params?: MessageParams): string;
  /** Said by the assertive live region */
  announce(text: string): void;
  requestUpdate(): void;
  /** Focus the active cell after the update; with `kept`, only so that the focus isn't lost: not from outside the grid, and the page isn't scrolled */
  focusCell(kept?: boolean): void;
  /** Focus what opened a dialog, when that is outside the grid, else the active cell */
  returnFocus(kept?: boolean): void;
  /** Cells of the sheet shown that go along with rows and columns (see `ObjectsHost.hold()`) */
  hold(range: SelectionRange): Place;
  /** Where a popup under a cell goes */
  popupStyle(cell: CellCoord): Record<string, string>;
}

/** A popup over the cells: open with a state, or closed. A press outside it closes it, like a native dropdown. */
export abstract class Popup<State extends object, Host extends PartHost> {
  private _state: State | null = null;
  private _about: Place | null = null;
  private _unlisten: (() => void) | null = null;

  constructor(
    protected readonly _host: Host,
    /** Selector of its element */
    private readonly _selector: string
  ) {}

  get state(): State | null {
    return this._state;
  }

  get isOpen(): boolean {
    return this._state !== null;
  }

  /** The cells it is open for: it closes when they are deleted */
  get about(): Place | null {
    return this._about;
  }

  /** Whether what it shows is still there */
  get isCurrent(): boolean {
    return true;
  }

  /** Close it. The focus goes back to where it belongs: always, never, or only when it is in here, so it is not lost (`'held'`). */
  close(focus: boolean | 'held'): void {
    this._unlisten?.();
    this._unlisten = null;
    if (!this._state) return;
    const held = focus === 'held' && !!this._element()?.contains((this._host.renderRoot as ShadowRoot).activeElement);
    this._state = null;
    this._about = null;
    this._host.requestUpdate();
    if (focus === true || held) this._giveFocusBack(held);
  }

  protected _giveFocusBack(kept: boolean): void {
    this._host.focusCell(kept);
  }

  protected _show(state: State, about?: SelectionRange): void {
    if (about) this._about = this._host.hold(about);
    this._update(state);
    if (this._unlisten) return;
    // Bubble phase, so that the button which opened it can also close it
    const onPointerDown = (e: PointerEvent) => {
      const el = this._element();
      if (!el || !e.composedPath().includes(el)) this.close(false);
    };
    document.addEventListener('pointerdown', onPointerDown);
    this._unlisten = () => document.removeEventListener('pointerdown', onPointerDown);
  }

  protected _update(state: State): void {
    this._state = state;
    this._host.requestUpdate();
  }

  protected _element<T extends HTMLElement = HTMLElement>(selector = this._selector): T | null {
    return this._host.renderRoot.querySelector<T>(selector);
  }

  /** Focus one of its elements once it is rendered. */
  protected async _focus(selector: string): Promise<void> {
    await this._host.updateComplete;
    this._element(selector)?.focus();
  }
}

/** The element of a dialog that is a component of its own. */
interface DialogElement extends HTMLElement {
  readonly updateComplete: Promise<boolean>;
  focusInitial(): void;
}

/**
 * A dialog that manages something of the workbook (names, conditional
 * formats) and stays open while it does. Its element holds nothing of the
 * workbook and fires events; the outcome is said inside it, where its user is.
 */
export abstract class ManagerPopup<Host extends PartHost> extends Popup<{ status: string }, Host> {
  async open(): Promise<void> {
    this._show({ status: '' });
    this._host.announce('');
    await this._host.updateComplete;
    const dialog = this._element<DialogElement>();
    await dialog?.updateComplete;
    dialog?.focusInitial();
  }

  protected _giveFocusBack(kept: boolean): void {
    this._host.returnFocus(kept);
  }

  protected get _status(): string {
    return this.state?.status ?? '';
  }

  protected _say(status: string): void {
    if (this.isOpen) this._update({ status });
  }
}
