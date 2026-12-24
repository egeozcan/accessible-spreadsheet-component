/** The find bar: a text to look for, and the matches to step through while the focus stays in it. */
import { html, nothing } from 'lit';
import type { CellCoord } from '../../types.js';
import type { PartHost } from './host.js';

export interface FindHost extends PartHost {
  /** The cells that show a text and can be gone to, in reading order */
  matches(query: string): CellCoord[];
  readonly activeCell: CellCoord;
  goToCell(cell: CellCoord): void;
}

export class FindBar {
  private _open = false;
  private _query = '';
  private _status = '';

  constructor(private readonly _host: FindHost) {}

  get isOpen(): boolean {
    return this._open;
  }

  /** Show it and put the focus in its input, with the text selected. */
  async open(): Promise<void> {
    this._open = true;
    this._host.requestUpdate();
    await this._host.updateComplete;
    const input = this._input();
    input?.focus();
    input?.select();
  }

  /** Close it; the active cell gets the focus. */
  close(): void {
    if (!this._open) return;
    this._open = false;
    this._say('');
    this._host.focusCell();
  }

  private _input(): HTMLInputElement | null {
    return this._host.renderRoot.querySelector<HTMLInputElement>('#find-input');
  }

  private _say(status: string): void {
    this._status = status;
    this._host.requestUpdate();
  }

  private readonly _handleInput = (e: Event): void => {
    this._query = (e.target as HTMLInputElement).value;
    // Like browser find: jump to the first match at or after the active cell
    this._step(1, true);
  };

  private readonly _handleKeydown = (e: KeyboardEvent): void => {
    if (e.key === 'Enter' || e.key === 'F3') this._step(e.shiftKey ? -1 : 1);
    else if (e.key === 'Escape') this.close();
    else if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'f') this._input()?.select();
    else return;
    e.preventDefault();
    e.stopPropagation();
  };

  /**
   * Move the active cell to the next (1) or previous (-1) match after the
   * active cell, wrapping around. With `inclusive`, the active cell itself
   * counts. Focus stays in the find input.
   */
  private _step(direction: 1 | -1, inclusive = false): void {
    if (!this._query) {
      this._say('');
      return;
    }
    const matches = this._host.matches(this._query);
    if (matches.length === 0) {
      this._say(this._host.t('noMatches'));
      return;
    }
    const active = this._host.activeCell;
    /** Below zero before the active cell, above it after */
    const from = ({ row, col }: CellCoord) => row - active.row || col - active.col;
    let index: number;
    if (direction === 1) {
      index = matches.findIndex((cell) => from(cell) > 0 || (inclusive && from(cell) === 0));
      if (index < 0) index = 0;
    } else {
      index = matches.length - 1;
      while (index >= 0 && from(matches[index]) >= 0) index--;
      if (index < 0) index = matches.length - 1;
    }
    this._host.goToCell(matches[index]);
    this._say(this._host.t('matchPosition', { index: index + 1, total: matches.length }));
  }

  render(): unknown {
    if (!this._open) return nothing;
    const { t } = this._host;
    return html`
      <div class="ls-find" role="search" aria-label="${t('findLabel')}">
        <input
          id="find-input"
          class="ls-find-input"
          type="text"
          aria-label="${t('find')}"
          aria-describedby="find-status"
          placeholder="${t('find')}"
          autocomplete="off"
          spellcheck="false"
          .value="${this._query}"
          @input="${this._handleInput}"
          @keydown="${this._handleKeydown}"
        />
        <span id="find-status" class="ls-find-status" role="status">${this._status}</span>
        <button
          type="button"
          class="ls-find-button"
          aria-label="${t('previousMatch')}"
          title="${t('previousMatchTitle')}"
          @click="${() => this._step(-1)}"
        ><span aria-hidden="true">&#x2191;</span></button>
        <button
          type="button"
          class="ls-find-button"
          aria-label="${t('nextMatch')}"
          title="${t('nextMatchTitle')}"
          @click="${() => this._step(1)}"
        ><span aria-hidden="true">&#x2193;</span></button>
        <button
          type="button"
          class="ls-find-button"
          aria-label="${t('closeFind')}"
          title="${t('closeFindTitle')}"
          @click="${() => this.close()}"
        ><span aria-hidden="true">&#x2715;</span></button>
      </div>
    `;
  }
}
