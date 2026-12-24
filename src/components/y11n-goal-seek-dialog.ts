import { css, html, nothing } from 'lit';
import type { PropertyValues, TemplateResult } from 'lit';
import { property, state } from 'lit/decorators.js';
import type { MessageParams } from '../i18n/messages.js';
import type { WhatIfStrings } from '../i18n/ns/whatif.js';
import type { MoveText } from './follow.js';
import { ModalDialog } from './modal.js';

/** What is searched, as typed; the detail of `goal-find`. */
export interface GoalDraft {
  /** The cell with the formula */
  cell: string;
  value: string;
  changing: string;
}

/** How a search is getting on. What it found is said by `status`. */
export type GoalSearch = { state: 'searching'; step: number; max: number } | { state: 'found' | 'closest' };

/**
 * `<y11n-goal-seek-dialog>` -- Finds the value of a cell for which a formula
 * gives what is wanted. The grid searches; nothing is written before "Keep it".
 *
 * @fires goal-find - Search for what was filled in (`GoalDraft`)
 * @fires goal-stop - Stop searching
 * @fires goal-edit - Something was changed: a result is no longer the answer
 * @fires goal-keep - Write the result
 * @fires dialog-close - It was dismissed
 */
export class Y11nGoalSeekDialog extends ModalDialog {
  /** What it starts with */
  @property({ attribute: false }) start: GoalDraft | null = null;
  /** The search and its outcome; null before one */
  @property({ attribute: false }) search: GoalSearch | null = null;
  /** The sheet is read-only: searching changes nothing, so only a result can't be kept */
  @property({ type: Boolean }) lookOnly = false;

  @state() private _draft: GoalDraft = { cell: '', value: '', changing: '' };
  /** A button that is about to go had the focus */
  private _focusLost = false;

  static styles = [
    ModalDialog.styles,
    css`
      :host { --_dialog-width: 400px; }

      .progress { display: flex; align-items: center; gap: 8px; }
      progress { flex: 1; min-width: 0; }
    `,
  ];

  private _t(key: keyof WhatIfStrings, params?: MessageParams): string {
    return this.l10n.t(this.l10n.strings.whatif[key], params);
  }

  protected willUpdate(changed: PropertyValues<this>): void {
    if (!this.hasUpdated && this.start) this._draft = { ...this.start };
    if (!changed.has('search')) return;
    const active = this.shadowRoot?.activeElement?.id;
    this._focusLost = (active === 'goal-stop' && this.search?.state !== 'searching') || (active === 'goal-keep' && !this._canKeep);
  }

  protected updated(changed: PropertyValues): void {
    super.updated(changed);
    if (!this._focusLost) return;
    this._focusLost = false;
    this.renderRoot.querySelector<HTMLElement>(this._canKeep ? '#goal-keep' : '#goal-find')?.focus();
  }

  private get _canKeep(): boolean {
    return !this.lookOnly && (this.search?.state === 'found' || this.search?.state === 'closest');
  }

  protected _follow(move: MoveText): void {
    const { cell, changing } = this._draft;
    const now = { cell: move(cell, 'cells'), changing: move(changing, 'cells') };
    // What was found is still for what is in the fields, unless one of the cells is deleted
    if (`${now.cell} ${now.changing}`.includes('#REF!')) this._set(now);
    else this._draft = { ...this._draft, ...now };
  }

  private _set(changes: Partial<GoalDraft>): void {
    this._draft = { ...this._draft, ...changes };
    if (this.search) this._emit('goal-edit');
  }

  private _find(e: Event): void {
    e.preventDefault();
    if (this.search?.state !== 'searching') this._emit<GoalDraft>('goal-find', this._draft);
  }

  private _field(key: keyof GoalDraft, label: keyof WhatIfStrings, hint: keyof WhatIfStrings): TemplateResult {
    return this._textField(`goal-${key}`, this._t(label), this._draft[key], (text) => this._set({ [key]: text }), {
      hint: this._t(hint),
      number: key === 'value',
    });
  }

  protected render(): TemplateResult {
    const { search } = this;
    const searching = search?.state === 'searching' ? search : null;
    return this._dialog(
      this._t('goalTitle'),
      html`<form novalidate @submit="${this._find}">
        ${this._field('cell', 'goalCell', 'goalCellHint')} ${this._field('value', 'goalValue', 'goalValueHint')}
        ${this._field('changing', 'goalChanging', 'goalChangingHint')}
        ${searching
          ? html`<div class="progress">
              <progress aria-label="${this._t('goalSearching')}" max="${searching.max}" .value="${searching.step}"></progress>
              <span>${this._t('goalStep', { step: searching.step, max: searching.max })}</span>
            </div>`
          : nothing}
        ${this._statusLine()}
        ${this.lookOnly && search && !searching ? html`<div class="hint">${this._t('goalReadOnly')}</div>` : nothing}
        <div class="buttons">
          <button type="submit" id="goal-find" class="${this._canKeep ? '' : 'primary'}" aria-disabled="${searching ? 'true' : 'false'}">${this._t('goalFind')}</button>
          ${searching ? html`<button type="button" id="goal-stop" @click="${() => this._emit('goal-stop')}">${this._t('goalStop')}</button>` : nothing}
          ${this._canKeep
            ? html`<button type="button" id="goal-keep" class="primary" @click="${() => this._emit('goal-keep')}">
                ${this._t(search?.state === 'found' ? 'goalKeep' : 'goalKeepClosest')}
              </button>`
            : nothing}
          <button type="button" class="apart" @click="${this._close}">${this._t(this._canKeep ? 'cancel' : 'close')}</button>
        </div>
      </form>`
    );
  }
}

if (!customElements.get('y11n-goal-seek-dialog')) customElements.define('y11n-goal-seek-dialog', Y11nGoalSeekDialog);

declare global {
  interface HTMLElementTagNameMap {
    'y11n-goal-seek-dialog': Y11nGoalSeekDialog;
  }
}
