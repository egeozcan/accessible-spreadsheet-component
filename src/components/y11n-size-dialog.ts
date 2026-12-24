import { css, html } from 'lit';
import type { TemplateResult } from 'lit';
import { property, state } from 'lit/decorators.js';
import { ModalDialog } from './modal.js';

/** Detail for the size dialog's `size-save`: whole px, within the limits given. */
export interface SizeDialogSaveDetail {
  size: number;
}

/** What the size dialog is for: rows or columns, their size now (null when they differ) and what is allowed. */
export interface SizeDialogStart {
  axis: 'row' | 'col';
  size: number | null;
  min: number;
  max: number;
  /** The size of a row or column without one of its own */
  default: number;
}

/**
 * `<y11n-size-dialog>` -- The height of the selected rows or the width of the
 * selected columns as a number, for those who don't drag.
 *
 * @fires size-save - The size that was typed (`SizeDialogSaveDetail`)
 * @fires dialog-close - It was dismissed
 */
export class Y11nSizeDialog extends ModalDialog {
  @property({ attribute: false }) start: SizeDialogStart = { axis: 'row', size: null, min: 1, max: 1, default: 1 };

  @state() private _text = '';

  static styles = [
    ModalDialog.styles,
    css`
      :host { --_dialog-width: 280px; }
    `,
  ];

  protected willUpdate(): void {
    if (!this.hasUpdated) this._text = this.start.size === null ? '' : String(this.start.size);
  }

  focusInitial(): void {
    super.focusInitial();
    // What is there is replaced by what is typed
    this.renderRoot.querySelector('input')?.select();
  }

  private _save(e: Event): void {
    e.preventDefault();
    const { min, max } = this.start;
    const text = this._text.trim();
    const size = /^\d+([.,]\d+)?$/.test(text) ? Math.round(Number(text.replace(',', '.'))) : NaN;
    if (size >= min && size <= max) this._emit<SizeDialogSaveDetail>('size-save', { size });
    else this.problem = { field: 'size', text: this.l10n.t(this.l10n.strings.sizes.bad, { min, max }) };
  }

  protected render(): TemplateResult {
    const { sizes: strings } = this.l10n.strings;
    const { axis, size, min, max } = this.start;
    const isRow = axis === 'row';
    const hint = this.l10n.t(strings.hint, { min, max, size: this.start.default });
    return this._dialog(
      this.l10n.t(isRow ? strings.heightTitle : strings.widthTitle),
      html`<form novalidate @submit="${this._save}">
        ${this._textField('size', this.l10n.t(isRow ? strings.height : strings.width), this._text, (text) => (this._text = text), {
          number: true,
          hint: size === null ? `${this.l10n.t(strings.different)} ${hint}` : hint,
        })}
        ${this._statusLine()}
        <div class="buttons">
          <button id="size-save" type="submit" class="primary">${this.l10n.t(strings.save)}</button>
          <button id="size-cancel" type="button" @click="${this._close}">${this.l10n.t(strings.cancel)}</button>
        </div>
      </form>`
    );
  }
}

if (!customElements.get('y11n-size-dialog')) customElements.define('y11n-size-dialog', Y11nSizeDialog);

declare global {
  interface HTMLElementTagNameMap {
    'y11n-size-dialog': Y11nSizeDialog;
  }
}
