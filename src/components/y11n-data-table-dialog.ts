import { html, nothing } from 'lit';
import type { TemplateResult } from 'lit';
import { property, state } from 'lit/decorators.js';
import type { WhatIfStrings } from '../i18n/ns/whatif.js';
import type { MoveText } from './follow.js';
import { ModalDialog } from './modal.js';

/** A data table as it is filled in, and the detail of `data-table-save`. */
export interface DataTableDraft {
  /** The values, the formulas and the results */
  range: string;
  /** The cell the values above the results are put into; empty for none */
  row: string;
  /** The cell the values to the left of the results are put into; empty for none */
  col: string;
}

/**
 * `<y11n-data-table-dialog>` -- Creates a data table (`=TABLE(…)`), or
 * changes one. The grid writes the formula and says what is wrong.
 *
 * @fires data-table-save - What was filled in (`DataTableDraft`)
 * @fires data-table-remove - "Remove data table"
 * @fires dialog-close - It was dismissed
 */
export class Y11nDataTableDialog extends ModalDialog {
  /** What it starts with */
  @property({ attribute: false }) start: DataTableDraft | null = null;
  /** It changes a data table that is there */
  @property({ type: Boolean }) existing = false;

  @state() private _draft: DataTableDraft = { range: '', row: '', col: '' };

  static styles = [ModalDialog.styles];

  private _t(key: keyof WhatIfStrings): string {
    return this.l10n.t(this.l10n.strings.whatif[key]);
  }

  protected willUpdate(): void {
    if (!this.hasUpdated && this.start) this._draft = { ...this.start };
  }

  protected _follow(move: MoveText): void {
    const { range, row, col } = this._draft;
    this._draft = { range: move(range, 'cells'), row: move(row, 'cells'), col: move(col, 'cells') };
  }

  private _save(e: Event): void {
    e.preventDefault();
    if (!this.readOnly) this._emit<DataTableDraft>('data-table-save', this._draft);
  }

  private _field(key: keyof DataTableDraft, label: keyof WhatIfStrings, hint: keyof WhatIfStrings): TemplateResult {
    return this._textField(`data-table-${key}`, this._t(label), this._draft[key], (text) => (this._draft = { ...this._draft, [key]: text }), {
      hint: this._t(hint),
    });
  }

  protected render(): TemplateResult {
    const { existing, readOnly } = this;
    return this._dialog(
      this._t(existing ? 'tableEditTitle' : 'tableTitle'),
      html`<form novalidate @submit="${this._save}">
        <div class="hint">${this._t('tableIntro')}</div>
        ${this._field('range', 'tableRange', 'tableRangeHint')} ${this._field('row', 'tableRow', 'tableRowHint')}
        ${this._field('col', 'tableCol', 'tableColHint')} ${this._statusLine()}
        <div class="buttons">
          ${readOnly ? nothing : html`<button type="submit" class="primary">${this._t(existing ? 'tableSave' : 'tableCreate')}</button>`}
          <button type="button" @click="${this._close}">${this._t(readOnly ? 'close' : 'cancel')}</button>
          ${existing && !readOnly
            ? html`<button type="button" class="apart" @click="${() => this._emit('data-table-remove')}">${this._t('tableRemove')}</button>`
            : nothing}
        </div>
      </form>`
    );
  }
}

if (!customElements.get('y11n-data-table-dialog')) customElements.define('y11n-data-table-dialog', Y11nDataTableDialog);

declare global {
  interface HTMLElementTagNameMap {
    'y11n-data-table-dialog': Y11nDataTableDialog;
  }
}
