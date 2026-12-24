/**
 * The dialogs, menus and popups over the grid: one is open at a time, loaded
 * when it is first needed. What they are open for (`hold()`) and the
 * references typed in them follow rows, columns and sheets that change
 * meanwhile. When the cells one is for are deleted it closes, and what is
 * typed on goes nowhere, as after an edit that was lost.
 */
import { type LitElement, type TemplateResult, html, nothing } from 'lit';
import type { Follows, MoveText } from '../components/follow.js';
import { inlineStyle } from '../directives/inline-style.js';
import type { Localization } from '../i18n/messages.js';
import type { SelectionRange } from '../types.js';
import type { CellMenu } from './cell-menu.js';
import { HeldPlaces, type Place, type PlaceChange, type PlaceOptions } from './held-places.js';
import type { LostEdit } from './lost-edit.js';
import type { HostDialog } from './objects-host.js';

/** What dialogs need of the grid. */
export interface DialogsHost {
  readonly root: ShadowRoot | null;
  readonly updateComplete: Promise<unknown>;
  readonly connected: boolean;
  readonly l10n: Localization;
  /** Id of the sheet shown */
  readonly sheet: string;
  /** Where a menu goes that has no place of its own: at the active cell */
  menuPlace(): Record<string, string>;
  /** What has the focus outside the grid */
  readonly focusedOutside: HTMLElement | null;
  readonly focusOnCells: boolean;
  readonly lostEdit: LostEdit;
  /** End an edit before a dialog of a feature opens */
  finishEdit(): void;
  /** What is being typed for a cell; null for nothing */
  readonly typed: string | null;
  /** With `kept` the page isn't scrolled */
  focusCells(kept?: boolean): void;
  announce(text: string): void;
  requestUpdate(): void;
}

/** A popup or manager of the grid's own (`grid/parts/`). */
export interface OpenPart {
  readonly isOpen: boolean;
  readonly about: Place | null;
  readonly isCurrent: boolean;
  /** Told when rows or columns moved */
  followed?(): void;
  close(focus: boolean | 'held'): void;
}

type DialogElement = LitElement & Partial<Follows> & { focusInitial(): void };

/** Those of `parts` that hold references typed by the user */
const MANAGERS = 'y11n-conditional-format-dialog, y11n-name-manager';

export class GridDialogs {
  private readonly _places = new HeldPlaces();
  /** The dialog or menu of a feature that is open */
  private _dialog: HostDialog | null = null;
  private _unlisten: (() => void) | null = null;
  /** What had the focus, outside the grid, when a dialog was opened */
  private _opener: HTMLElement | null = null;
  /** What gets the focus back once the grid is drawn: a dialog a menu opens returns to where the menu was opened from */
  private _returningTo: HTMLElement | null = null;
  /** What moved while the element of a dialog is loaded and first drawn; null otherwise */
  private _movedMeanwhile: MoveText[] | null = null;
  /** What was asked for last, null once it is no longer wanted: a dialog that is loaded late doesn't open over what came after it, or on another sheet */
  private _asked: object | null = null;

  /**
   * @param _parts - The popups of the grid's own
   * @param _names - The one of them that stays open when another sheet is shown
   */
  constructor(
    private readonly _host: DialogsHost,
    private readonly _parts: readonly OpenPart[],
    private readonly _names: OpenPart
  ) {}

  /** Whether the dialog or menu of a feature is open. */
  get shown(): boolean {
    return this._dialog !== null;
  }

  get isOpen(): boolean {
    return this.shown || this._parts.some((part) => part.isOpen);
  }

  /** Cells of the sheet shown (or of another), where they are from now on. */
  hold(range: SelectionRange, options?: PlaceOptions, sheet = this._host.sheet): Place {
    return this._places.hold(sheet, range, options);
  }

  /** What had the focus before a popup is opened, so that it gets it back; closes whatever is open. */
  begin(): void {
    this.closeAll();
    this._asked = {};
    this._opener = this._host.focusedOutside;
  }

  /** Close every popup and dialog, one that is being loaded too. With `'held'` the focus that is in one isn't lost (see `close()`). */
  closeAll({ names = true, focus = false }: { names?: boolean; focus?: false | 'held' } = {}): void {
    this._asked = null;
    this._movedMeanwhile = null;
    for (const part of this._parts) if (names || part !== this._names) part.close(focus);
    this.close(focus);
  }

  /** Open a feature's dialog or menu in place of any other, once its element is loaded. */
  async open(dialog: HostDialog): Promise<boolean> {
    const host = this._host;
    host.finishEdit();
    this.closeAll();
    const asked = (this._asked = {});
    const { typed } = host;
    const opener = host.focusedOutside ?? this._returningTo;
    const { grid, collab } = host.l10n.strings;
    const waiting = setTimeout(() => host.announce(host.l10n.t(grid.dialogLoading)), 500);
    const moved: MoveText[] = (this._movedMeanwhile = []);
    try {
      await dialog.load();
    } catch {
      if (asked === this._asked) {
        this._movedMeanwhile = null;
        host.announce(host.l10n.t(grid.dialogFailed));
      }
      return false;
    } finally {
      clearTimeout(waiting);
    }
    if (!host.connected) return false;
    if (asked !== this._asked) {
      // Another took its place, or the sheet it was asked for on is not shown any more
      if (!this._asked) host.announce(host.l10n.t(grid.dialogNotOpened));
      return false;
    }
    // Whoever types by now would go on in the dialog, with half a text in the cell
    const busy = host.typed !== null && host.typed !== typed;
    if (busy || dialog.about?.gone) {
      this._movedMeanwhile = null;
      host.announce(busy ? host.l10n.t(grid.dialogTooLate) : host.l10n.t(collab.dialogClosed, { reason: dialog.about!.gone }));
      return false;
    }
    this._opener = opener;
    this._dialog = dialog;
    host.requestUpdate();
    const find = () => host.root?.querySelector<DialogElement>(dialog.selector);
    const onPointerDown = (e: PointerEvent) => {
      const el = find();
      if (!el || !e.composedPath().includes(el)) this.close(false);
    };
    document.addEventListener('pointerdown', onPointerDown);
    this._unlisten = () => document.removeEventListener('pointerdown', onPointerDown);
    host.announce('');
    await host.updateComplete;
    await find()?.updateComplete;
    if (this._movedMeanwhile === moved) this._movedMeanwhile = null;
    for (const move of moved) find()?.follow?.(move);
    find()?.focusInitial();
    return true;
  }

  /** Close the one of a feature. The focus goes back to where it came from: always, never, or only when it is in the dialog, so it is not lost. */
  close(focus: boolean | 'held'): void {
    this._unlisten?.();
    this._unlisten = null;
    if (!this._dialog) return;
    const { selector, closed } = this._dialog;
    const held = this._host.root?.activeElement?.matches(selector) ?? false;
    this._dialog = null;
    this._host.requestUpdate();
    closed?.();
    if (focus === true || (focus === 'held' && held)) this.returnFocus(focus === 'held');
  }

  /**
   * After a dialog closes: focus what opened it, if that was outside the grid
   * (a toolbar button), otherwise the active cell.
   *
   * @param kept - Only so that the focus isn't lost, since the user did nothing: not from where it is outside the grid by then, and without scrolling the page
   */
  returnFocus(kept = false): void {
    const opener = this._opener;
    this._opener = null;
    this._returningTo = opener;
    void this._host.updateComplete.then(() => {
      this._returningTo = null;
      if (kept && this._host.focusedOutside) return;
      if (opener?.isConnected) opener.focus({ preventScroll: kept });
      else this._host.focusCells(kept);
    });
  }

  render(): TemplateResult | typeof nothing {
    return this._dialog?.render() ?? nothing;
  }

  /**
   * Open a menu.
   *
   * @param build - Gives what is in it, again when rows or columns move while it is open
   * @param about - The cell it is for
   */
  openMenu(build: () => { label: string; sections: CellMenu }, about?: Place, { top, left } = this._host.menuPlace()): boolean {
    let { label, sections } = build();
    if (sections.length === 0) return false;
    void this.open({
      about,
      followed: () => !about?.gone && ({ label, sections } = build()),
      selector: 'y11n-menu',
      load: () => import('../components/y11n-menu.js'),
      render: () => html`<y11n-menu
        style=${inlineStyle({ top, left })}
        .l10n=${this._host.l10n}
        .label=${label}
        .sections=${sections}
        @menu-select=${(e: CustomEvent<{ id: string }>) => {
          this.close(true);
          sections.flatMap(({ items }) => items).find((entry) => entry.id === e.detail.id)?.run();
        }}
        @dialog-close=${() => this.close(true)}
      ></y11n-menu>`,
    });
    return true;
  }

  // ─── What changes meanwhile ───────────────────────────

  /**
   * Rows, columns, sheets or the content of rows moved, and with them the
   * cells something is open for. `follow()` is called once the selection
   * has moved too.
   *
   * @param reason - The change in words, with who made it
   * @param n - Its number when it is the user's own (`CommandBatch.n`)
   */
  move(change: PlaceChange, reason: () => string, n?: number): void {
    this._places.follow(change, reason, n);
  }

  /**
   * What is open follows, or closes when what it is for is gone.
   *
   * @param move - What the change does to references (`movedText()`)
   */
  follow(move: MoveText | null): void {
    if (move) {
      this._movedMeanwhile?.push(move);
      const open = this._dialog && !this._movedMeanwhile ? this._host.root?.querySelector<DialogElement>(this._dialog.selector) : null;
      for (const element of [open, ...(this._host.root?.querySelectorAll<DialogElement>(MANAGERS) ?? [])]) element?.follow?.(move);
    }
    for (const open of [this._dialog, ...this._parts]) open?.followed?.();
    this._closeGone();
  }

  /** The workbook was replaced by one with sheets of these sizes. */
  fit(sizeOf: (sheet: string) => { rows: number; cols: number } | undefined, reason: () => string): void {
    this._places.fit(sizeOf, reason);
  }

  private _closeGone(): void {
    const lost = [this._dialog, ...this._parts].find((open) => open?.about?.gone);
    if (lost) this.lose(lost.about!.gone);
  }

  /** What a popup shows was replaced: it closes, and says so, instead of showing what was there before. */
  outdated(part: OpenPart): void {
    if (part.isOpen) this.lose(this._host.l10n.t(this._host.l10n.strings.collab.contentGone));
  }

  /** What a popup shows can be taken away by anyone: a table with its filter, the values of a cell. */
  checkContent(): void {
    if (this._parts.some((part) => part.isOpen && !part.isCurrent)) this.lose(this._host.l10n.t(this._host.l10n.strings.collab.contentGone));
  }

  /**
   * What is open, or a name typed in the sheet tabs, is for something that
   * is gone: it closes and says why (`message`, or what a dialog says about
   * it); keys still meant for it do nothing in the grid. Returns what is said.
   */
  lose(reason: string, message?: string): string {
    const host = this._host;
    if (host.root?.activeElement && !host.focusOnCells) {
      host.lostEdit.begin();
      void host.updateComplete.then(() => host.focusedOutside || host.focusCells(true));
    }
    message ??= this._dialog?.lost?.(reason) ?? host.l10n.t(host.l10n.strings.collab.dialogClosed, { reason });
    this.closeAll();
    this._opener = null;
    host.announce(host.lostEdit.said(message));
    return message;
  }
}
