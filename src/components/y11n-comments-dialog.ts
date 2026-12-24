import { css, html, nothing } from 'lit';
import type { TemplateResult } from 'lit';
import { property, state } from 'lit/decorators.js';
import type { CommentThread } from '../comments/comment.js';
import { commentTime, excerpt } from '../comments/words.js';
import type { MessageParams } from '../i18n/messages.js';
import type { CommentStrings } from '../i18n/ns/comments.js';
import { coordToRef } from '../types.js';
import { ModalDialog } from './modal.js';

/** The threads of a sheet. */
export interface CommentGroup {
  sheet: string;
  name: string;
  threads: readonly CommentThread[];
}

type Filter = 'open' | 'resolved' | 'all';
/** More than anyone goes through in a list; the filter and the sheets have the rest */
const MAX_SHOWN = 500;

/**
 * Every thread of the workbook, by sheet. One Tab stop: the arrow keys, Home
 * and End go through the threads, Enter goes to the cell.
 *
 * @fires comment-go - `{ sheet, thread }`
 * @fires dialog-close
 */
export class Y11nCommentsDialog extends ModalDialog {
  @property({ attribute: false }) groups: readonly CommentGroup[] = [];

  @state() private _filter: Filter = 'open';
  /** The thread Tab stops at */
  @state() private _current = '';

  static styles = [
    ModalDialog.styles,
    css`
      ul {
        display: flex;
        flex-direction: column;
        gap: 4px;
        margin: 0;
        padding: 0;
        list-style: none;
      }

      li button {
        display: flex;
        flex-wrap: wrap;
        gap: 2px 8px;
        width: 100%;
        padding: 6px 8px;
        border-color: var(--ls-border-color, #e0e0e0);
        text-align: start;
      }

      .excerpt {
        flex-basis: 100%;
        overflow-wrap: anywhere;
      }
    `,
  ];

  private _t(key: keyof CommentStrings, params?: MessageParams): string {
    return this.l10n.t(this.l10n.strings.comments[key], params);
  }

  private _matching(threads: readonly CommentThread[]): CommentThread[] {
    return threads.filter(({ resolved }) => this._filter === 'all' || resolved === (this._filter === 'resolved'));
  }

  private get _buttons(): HTMLButtonElement[] {
    return [...this.renderRoot.querySelectorAll<HTMLButtonElement>('li button')];
  }

  focusInitial(): void {
    (this.renderRoot.querySelector<HTMLElement>('li button[tabindex="0"]') ?? this.renderRoot.querySelector<HTMLElement>('#comments-show'))?.focus();
  }

  protected _handleKeydown(e: KeyboardEvent): void {
    const buttons = this._buttons;
    const at = buttons.indexOf(e.target as HTMLButtonElement);
    const to = { ArrowDown: at + 1, ArrowUp: at - 1, Home: 0, End: buttons.length - 1 }[e.key];
    if (at >= 0 && to !== undefined && !e.ctrlKey && !e.altKey && !e.metaKey) {
      e.preventDefault();
      e.stopPropagation();
      const next = buttons[Math.min(Math.max(to, 0), buttons.length - 1)];
      this._current = next.dataset.id!;
      next.focus();
      return;
    }
    super._handleKeydown(e);
  }

  private _thread(sheet: string, { first, replies, resolved, cell }: CommentThread, stop: boolean): TemplateResult {
    return html`<li>
      <button type="button" data-id="${first.id}" tabindex="${stop ? 0 : -1}" @focus="${() => (this._current = first.id)}" @click="${() => this._emit('comment-go', { sheet, thread: first.id })}">
        <strong>${coordToRef(cell)}</strong>
        <span dir="auto">${first.author.name}</span>
        <time class="hint" datetime="${first.at}">${commentTime(first.at, this.l10n)}</time>
        ${replies.length > 0 ? html`<span class="hint">${this._t('replies', { count: replies.length })}</span>` : nothing}
        ${resolved && this._filter === 'all' ? html`<span class="hint">${this._t('resolved')}</span>` : nothing}
        <span class="excerpt" dir="auto">${excerpt(first.text, 160)}</span>
      </button>
    </li>`;
  }

  protected render(): TemplateResult {
    const filters = [['open', this._t('showOpen')], ['resolved', this._t('showResolved')], ['all', this._t('showAll')]] as const;
    let left = MAX_SHOWN;
    const groups = this.groups.map((group) => {
      const threads = this._matching(group.threads);
      const shown = threads.slice(0, Math.max(0, left));
      left -= shown.length;
      return { ...group, count: threads.length, shown };
    });
    const count = groups.reduce((sum, g) => sum + g.count, 0);
    const shown = groups.flatMap((g) => g.shown);
    const stop = shown.some(({ first }) => first.id === this._current) ? this._current : shown[0]?.first.id;
    return this._dialog(
      this._t('listTitle'),
      html`${this._selectField<Filter>('comments-show', this._t('show'), filters, this._filter, (filter) => (this._filter = filter))}
        ${groups.map(({ sheet, name, shown: threads }, i) =>
          threads.length === 0
            ? nothing
            : html`<h3 id="sheet-${i}">${name}</h3>
                <ul aria-labelledby="sheet-${i}">${threads.map((thread) => this._thread(sheet, thread, thread.first.id === stop))}</ul>`
        )}
        ${this._statusLine(this.status || (count === 0 ? this._t('none') : count > shown.length ? this._t('threadsShown', { shown: shown.length, count }) : this._t('threads', { count })))}
        <div class="buttons"><button id="comments-close" type="button" @click="${() => this._close()}">${this._t('close')}</button></div>`
    );
  }
}

if (!customElements.get('y11n-comments-dialog')) customElements.define('y11n-comments-dialog', Y11nCommentsDialog);

declare global {
  interface HTMLElementTagNameMap {
    'y11n-comments-dialog': Y11nCommentsDialog;
  }
}
