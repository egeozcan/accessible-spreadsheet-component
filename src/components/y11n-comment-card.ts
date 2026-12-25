import { css, html, nothing } from 'lit';
import type { PropertyValues, TemplateResult } from 'lit';
import { property, state } from 'lit/decorators.js';
import { repeat } from 'lit/directives/repeat.js';
import type { SheetComment } from '../types.js';
import { type CommentThread, MAX_COMMENT_LENGTH } from '../comments/comment.js';
import { type CommentAuthor, commentTime, excerpt, isOwn } from '../comments/words.js';
import type { MessageParams } from '../i18n/messages.js';
import type { CommentStrings } from '../i18n/ns/comments.js';
import { ModalDialog, bringIntoView } from './modal.js';

/**
 * What was typed and not sent, by what it is for: a thread's id, the cell for
 * a new thread, or `edit:` and a comment's id. Whoever stores a text deletes
 * it here.
 */
export type CommentDrafts = Map<string, string>;

/** Read with the dialog when it opens: the last comments, so that a long thread isn't read whole */
const READ_FIRST = 3;

/**
 * The comments of a cell: threads, their comments, and a field for a new
 * one. Texts are other people's: they are only ever shown as text.
 *
 * @fires comment-send - `{ text, thread }`; without a thread a new comment on the cell
 * @fires comment-edit - `{ id, text }`
 * @fires comment-remove - `{ id }`
 * @fires comment-resolve - `{ id, resolved }`
 * @fires comment-typed - Something was typed: what was said before is over
 * @fires dialog-close
 */
export class Y11nCommentCard extends ModalDialog {
  @property({ attribute: false }) threads: readonly CommentThread[] = [];
  /** The cell, as it is called */
  @property({ type: String }) ref = '';
  /** What drafts for a new comment on the cell are kept under */
  @property({ type: String }) place = '';
  /** Who reads and writes here */
  @property({ attribute: false }) user: CommentAuthor = { name: '' };
  /** Kept between openings by who opens it */
  @property({ attribute: false }) drafts: CommentDrafts = new Map();

  /** The thread a reply goes to; null for a new comment */
  @state() private _to: string | null = null;
  /** The comment being changed */
  @state() private _editing: string | null = null;
  @state() private _note = '';
  private _shown = '';
  /** What gets the focus once a removed comment is gone: its id, and the next one's */
  private _removed: { id: string; next: string | null } | null = null;
  /** What had the focus before a render: a co-editor can delete the comment it is in */
  private _held: HTMLElement | null = null;

  static styles = [
    ModalDialog.styles,
    css`
      /* Placed beside its cell */
      :host {
        transform: none;
      }

      ul {
        display: flex;
        flex-direction: column;
        gap: 10px;
        margin: 0;
        padding: 0;
        list-style: none;
      }

      li {
        display: flex;
        flex-direction: column;
        gap: 4px;
      }

      li.reply {
        padding-left: 10px;
        border-left: 2px solid var(--ls-border-color, #e0e0e0);
      }

      .who {
        display: flex;
        flex-wrap: wrap;
        gap: 2px 8px;
        align-items: baseline;
      }

      .who strong,
      .text {
        overflow-wrap: anywhere;
      }

      .text {
        white-space: pre-wrap;
      }

      .buttons.small button {
        min-height: 24px;
        padding: 0 8px;
        font-size: 12px;
      }

      textarea {
        min-height: 56px;
        resize: vertical;
      }

      @media (forced-colors: active) {
        li.reply {
          border-left-color: CanvasText;
        }
      }
    `,
  ];

  focusInitial(): void {
    const field = this.renderRoot.querySelector<HTMLElement>(this._editing === null ? '#comment-text' : '#comment-edit');
    (field ?? this.renderRoot.querySelector<HTMLElement>('#comment-close'))?.focus();
  }

  private _t(key: keyof CommentStrings, params?: MessageParams): string {
    return this.l10n.t(this.l10n.strings.comments[key], params);
  }

  private get _all(): SheetComment[] {
    return this.threads.flatMap(({ first, replies }) => [first, ...replies]);
  }

  private get _draftKey(): string {
    return this._to ?? this.place;
  }

  private _keep(key: string, text: string): void {
    if (text.trim() === '') this.drafts.delete(key);
    else this.drafts.set(key, text);
  }

  protected willUpdate(changed: PropertyValues): void {
    super.willUpdate(changed);
    if (changed.has('status') && this.status) this._note = '';
    this._held = changed.has('threads') ? (this.shadowRoot?.activeElement as HTMLElement | null) : null;
    if (!changed.has('threads') && !changed.has('place')) return;
    const ids = this.threads.map(({ first }) => first.id);
    const { _to: to } = this;
    if (this._shown !== this.place) {
      this._shown = this.place;
      this._note = '';
      this._to = ids.find((id) => this.drafts.has(id)) ?? this.threads.find((t) => !t.resolved)?.first.id ?? ids[0] ?? null;
      this._editing = this.readOnly ? null : (this._all.find((c) => this.drafts.has(`edit:${c.id}`) && isOwn(c, this.user))?.id ?? null);
      return;
    }
    const now = new Set(this._all.map((c) => c.id));
    const were = (changed.get('threads') as readonly CommentThread[] | undefined) ?? [];
    // By someone else: what the user deletes the grid says
    if (!this._removed && were.some(({ first, replies }) => [first, ...replies].some((c) => !now.has(c.id)))) this._note = this._t('deletedMeanwhile');
    // A thread began or went while something was typed: the text goes along
    if (to === null ? ids.length > 0 : !ids.includes(to)) {
      const from = this._draftKey;
      this._to = ids[0] ?? null;
      if (this._moveDraft(from) && this._note) this._note = this._t('goneMeanwhile');
    }
    const editing = this._editing;
    if (editing !== null && !now.has(editing)) {
      this._editing = null;
      if (this._removed?.id === editing) this.drafts.delete(`edit:${editing}`);
      else if (this._moveDraft(`edit:${editing}`)) this._note = this._t('goneMeanwhile');
    }
  }

  /** What was typed for something that is gone goes to the field, after what is there. */
  private _moveDraft(from: string): boolean {
    const text = this.drafts.get(from);
    this.drafts.delete(from);
    if (text !== undefined) this.drafts.set(this._draftKey, [this.drafts.get(this._draftKey), text].filter(Boolean).join('\n\n'));
    return text !== undefined;
  }

  protected updated(changed: PropertyValues): void {
    super.updated(changed);
    // What was sent or came in is over the field that has the focus, and pushes it down
    if (changed.has('threads') || changed.has('status')) void this.updateComplete.then(() => bringIntoView(this.shadowRoot?.activeElement));
    const held = this._held;
    this._held = null;
    const removed = this._removed;
    if (!removed || this._all.some((c) => c.id === removed.id)) {
      if (!held || this.shadowRoot?.activeElement === held) return;
      if (held.isConnected) held.focus();
      else this.focusInitial();
      return;
    }
    this._removed = null;
    const next = removed.next === null ? null : [...this.renderRoot.querySelectorAll<HTMLElement>('li')].find((li) => li.dataset.id === removed.next);
    if (next) next.focus();
    else this.focusInitial();
  }

  // ─── What is done ─────────────────────────────────────

  private _checked(text: string, field: string): boolean {
    const wrong = text.trim() === '' ? this._t('empty') : text.length > MAX_COMMENT_LENGTH ? this._t('tooLong', { max: MAX_COMMENT_LENGTH }) : null;
    this.problem = wrong === null ? null : { text: wrong, field };
    return wrong === null;
  }

  private _send(): void {
    const text = this.drafts.get(this._draftKey) ?? '';
    if (this._checked(text, 'comment-text')) this._emit('comment-send', { text, thread: this._to });
  }

  private _save(comment: SheetComment): void {
    const text = this.drafts.get(`edit:${comment.id}`) ?? comment.text;
    if (!this._checked(text, 'comment-edit')) return;
    if (text !== comment.text) this._emit('comment-edit', { id: comment.id, text });
    // Still there when it was refused, which is said
    if (text === comment.text || !this.drafts.has(`edit:${comment.id}`)) this._stopEditing(comment.id);
  }

  private _edit({ id }: SheetComment): void {
    this._editing = id;
    void this.updateComplete.then(() => this.focusInitial());
  }

  private _stopEditing(id: string): void {
    this.drafts.delete(`edit:${id}`);
    this._editing = null;
    if (this.problem?.field === 'comment-edit') this.problem = null;
    void this.updateComplete.then(() => this.renderRoot.querySelector<HTMLElement>(`li[data-id="${CSS.escape(id)}"] [data-edit]`)?.focus());
  }

  private _remove(comment: SheetComment): void {
    const all = this._all;
    const replies = this.threads.find(({ first }) => first === comment)?.replies.length ?? 0;
    const at = all.indexOf(comment);
    this._removed = { id: comment.id, next: (all[at + 1 + replies] ?? all[at - 1])?.id ?? null };
    this._emit('comment-remove', { id: comment.id });
  }

  private _typed(key: string, text: string): void {
    this._keep(key, text);
    this._note = '';
    if (this.status) this._emit('comment-typed');
    this.requestUpdate();
  }

  protected _handleKeydown(e: KeyboardEvent): void {
    const { id } = e.target as HTMLElement;
    const editing = id === 'comment-edit' ? this._all.find((c) => c.id === this._editing) : undefined;
    if (e.key === 'Enter' && (e.ctrlKey || e.metaKey) && !e.isComposing && (editing || id === 'comment-text')) {
      e.preventDefault();
      e.stopPropagation();
      if (editing) this._save(editing);
      else this._send();
      return;
    }
    if (e.key === 'Escape' && e.isComposing) return e.stopPropagation();
    super._handleKeydown(e);
  }

  // ─── Rendering ────────────────────────────────────────

  private _comment(comment: SheetComment, { first, resolved }: CommentThread, index: number): TemplateResult {
    const { id, author, at, edited, text } = comment;
    const own = !this.readOnly && isOwn(comment, this.user);
    const name = author.name;
    const starts = comment === first;
    return html`<li data-id="${id}" tabindex="-1" class="${starts ? '' : 'reply'}">
      ${starts && comment.parent !== undefined ? html`<span class="hint">${this._t('orphan')}</span>` : nothing}
      <div class="who" id="who-${index}">
        <strong dir="auto">${name}</strong>
        <time class="hint" datetime="${at}">${commentTime(at, this.l10n)}</time>
        ${edited ? html`<span class="hint">${this._t('edited', { time: commentTime(edited, this.l10n) })}</span>` : nothing}
        ${starts && resolved ? html`<span class="hint">${this._t('resolved')}</span>` : nothing}
      </div>
      ${this._editing === id && own
        ? html`${this._textField('comment-edit', this._t('editField', { name }), this.drafts.get(`edit:${id}`) ?? text, (value) => this._typed(`edit:${id}`, value), { lines: 3, hint: this._t('sendHint') })}
            <div class="buttons small">
              <button type="button" class="primary" @click="${() => this._save(comment)}">${this._t('save')}</button>
              <button type="button" @click="${() => this._stopEditing(id)}">${this._t('cancel')}</button>
            </div>`
        : html`<div class="text" id="text-${index}" dir="auto">${text}</div>
            ${own || (starts && !this.readOnly)
              ? html`<div class="buttons small">
                  ${own
                    ? html`<button type="button" data-edit aria-label="${this._t('editBy', { name })}" aria-describedby="who-${index}" @click="${() => this._edit(comment)}">${this._t('edit')}</button>
                        <button type="button" data-remove aria-label="${this._t('removeBy', { name })}" aria-describedby="who-${index}" @click="${() => this._remove(comment)}">${this._t('remove')}</button>`
                    : nothing}
                  ${starts
                    ? html`<button
                        type="button"
                        data-resolve
                        aria-label="${this._t(resolved ? 'reopenBy' : 'resolveBy', { name })}"
                        @click="${() => this._emit('comment-resolve', { id: first.id, resolved: !resolved })}"
                      >${this._t(resolved ? 'reopen' : 'resolve')}</button>`
                    : nothing}
                </div>`
              : nothing}`}
    </li>`;
  }

  private _field(): TemplateResult {
    const reply = this._to !== null;
    const targets = this.threads.map(({ first }) => [first.id, this._t('threadBy', { name: first.author.name, text: excerpt(first.text, 40) })] as const);
    return html`${targets.length > 1 ? this._selectField('comment-to', this._t('replyTo'), targets, this._to!, (id) => (this._to = id)) : nothing}
      ${this._textField('comment-text', this._t(reply ? 'replyField' : 'commentField'), this.drafts.get(this._draftKey) ?? '', (text) => this._typed(this._draftKey, text), {
        lines: 3,
        hint: this._t('sendHint'),
      })}`;
  }

  protected render(): TemplateResult {
    const index = this._all.length;
    const all = this.threads.flatMap((thread) => [thread.first, ...thread.replies].map((comment) => ({ comment, thread })));
    // Keyed: the focus stays with its comment when one before it goes
    const items = repeat(all, ({ comment }) => comment.id, ({ comment, thread }, i) => this._comment(comment, thread, i));
    const read = Array.from({ length: Math.min(index, READ_FIRST) }, (_, i) => index - Math.min(index, READ_FIRST) + i);
    return this._dialog(
      this._t(index > 0 ? 'cardTitle' : 'newTitle', { ref: this.ref }),
      html`${index > 0 ? html`<ul aria-label="${this._t('list')}">${items}</ul>` : nothing}
        ${this.readOnly ? nothing : this._field()} ${this._statusLine(this._note || this.status)}
        <div class="buttons">
          ${this.readOnly ? nothing : html`<button id="comment-send" type="button" class="primary" @click="${() => this._send()}">${this._t(this._to === null ? 'sendComment' : 'sendReply')}</button>`}
          <button id="comment-close" type="button" @click="${() => this._close()}">${this._t('close')}</button>
        </div>`,
      { describedBy: read.length > 0 ? read.map((i) => `who-${i} text-${i}`).join(' ') : undefined }
    );
  }
}

if (!customElements.get('y11n-comment-card')) customElements.define('y11n-comment-card', Y11nCommentCard);

declare global {
  interface HTMLElementTagNameMap {
    'y11n-comment-card': Y11nCommentCard;
  }
}
