import { html } from 'lit';
import type { TemplateResult } from 'lit';
import { property } from 'lit/decorators.js';
import { ModalDialog } from './modal.js';

/**
 * Asks before merging cells clears values.
 *
 * @fires merge-confirm - Merge them
 * @fires dialog-close - Leave them as they are
 */
export class Y11nMergeDialog extends ModalDialog {
  /** How many values are cleared */
  @property({ type: Number }) count = 0;
  /** The cells of each row become one, instead of all of them */
  @property({ type: Boolean }) across = false;

  focusInitial(): void {
    this.renderRoot.querySelector<HTMLElement>('#merge-cancel')?.focus();
  }

  protected render(): TemplateResult {
    const { merges } = this.l10n.strings;
    return this._dialog(
      this.l10n.t(merges.title),
      html`<div id="dialog-text">${this.l10n.t(this.across ? merges.lostAcross : merges.lost, { count: this.count })}</div>
        <div class="buttons">
          <button id="merge-confirm" type="button" @click="${() => this._emit('merge-confirm')}">${this.l10n.t(merges.confirm)}</button>
          <button id="merge-cancel" type="button" class="primary" @click="${this._close}">${this.l10n.t(merges.cancel)}</button>
        </div>`,
      { role: 'alertdialog', describedBy: 'dialog-text' }
    );
  }
}

if (!customElements.get('y11n-merge-dialog')) customElements.define('y11n-merge-dialog', Y11nMergeDialog);

declare global {
  interface HTMLElementTagNameMap {
    'y11n-merge-dialog': Y11nMergeDialog;
  }
}
