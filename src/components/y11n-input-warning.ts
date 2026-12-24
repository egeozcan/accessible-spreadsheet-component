import { html } from 'lit';
import type { TemplateResult } from 'lit';
import { property } from 'lit/decorators.js';
import { ModalDialog } from './modal.js';

/**
 * Asks whether to keep a value that breaks a rule which only warns. What was
 * typed stays as it is until one of the answers.
 *
 * @fires input-keep - Enter it all the same
 * @fires input-edit - Go on typing
 * @fires dialog-close - Leave the cell as it was
 */
export class Y11nInputWarning extends ModalDialog {
  /** The rule's title, or a default one */
  @property({ type: String }) heading = '';
  /** What is wrong */
  @property({ type: String }) message = '';
  /** What was typed, and where */
  @property({ type: String }) typed = '';

  focusInitial(): void {
    this.renderRoot.querySelector<HTMLElement>('#input-edit')?.focus();
  }

  protected render(): TemplateResult {
    const { validation } = this.l10n.strings;
    return this._dialog(
      this.heading || this.l10n.t(validation.warningTitle),
      html`<div id="dialog-text">
          <div>${this.typed}</div>
          <div class="status">${this.message}</div>
        </div>
        <div class="buttons">
          <button id="input-keep" type="button" @click="${() => this._emit('input-keep')}">${this.l10n.t(validation.keep)}</button>
          <button id="input-edit" type="button" class="primary" @click="${() => this._emit('input-edit')}">${this.l10n.t(validation.edit)}</button>
          <button id="input-cancel" type="button" @click="${this._close}">${this.l10n.t(validation.cancel)}</button>
        </div>`,
      { role: 'alertdialog', describedBy: 'dialog-text' }
    );
  }
}

if (!customElements.get('y11n-input-warning')) customElements.define('y11n-input-warning', Y11nInputWarning);

declare global {
  interface HTMLElementTagNameMap {
    'y11n-input-warning': Y11nInputWarning;
  }
}
