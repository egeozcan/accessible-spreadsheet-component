/** The Paste Special dialog: what of the copied cells to paste, and whether to transpose. */
import { html, nothing } from 'lit';
import { trapTab } from '../../components/modal.js';
import type { SelectionRange } from '../../types.js';
import { type PartHost, Popup } from './host.js';

/**
 * What a paste brings over: everything (validation rules and comments of
 * cells copied in the grid too), only values (no formulas or formats), only
 * formats, only validation rules, or only comments.
 */
export type PasteMode = 'all' | 'values' | 'formats' | 'validation' | 'comments';

/** Options for `paste()`. */
export interface PasteSpecialOptions {
  /** Default: 'all' */
  mode?: PasteMode;
  /** Swap rows and columns. Default: false */
  transpose?: boolean;
}

export interface PasteSpecialHost extends PartHost {
  paste(options: Required<PasteSpecialOptions>): void;
  /** Where it is pasted */
  readonly target: SelectionRange;
}

export class PasteSpecial extends Popup<Required<PasteSpecialOptions>, PasteSpecialHost> {
  constructor(host: PasteSpecialHost) {
    super(host, '.ls-paste-special');
  }

  async open(): Promise<void> {
    this._show({ mode: 'all', transpose: false }, this._host.target);
    await this._focus('.ls-paste-special input:checked');
  }

  protected _giveFocusBack(kept: boolean): void {
    this._host.returnFocus(kept);
  }

  private readonly _apply = (): void => {
    const options = this.state;
    if (!options) return;
    this.close(true);
    this._host.paste(options);
  };

  private readonly _handleKeydown = (e: KeyboardEvent): void => {
    e.stopPropagation();
    if (e.key === 'Escape') {
      e.preventDefault();
      this.close(true);
      this._host.announce(this._host.t('pasteSpecialClosed'));
    } else if (e.key === 'Enter' && (e.target as HTMLElement).tagName !== 'BUTTON') {
      e.preventDefault();
      this._apply();
    } else trapTab(e, e.currentTarget as HTMLElement);
  };

  render(): unknown {
    const options = this.state;
    if (!options) return nothing;
    const { t } = this._host;
    const modes: Array<[PasteMode, string]> = [
      ['all', t('pasteAll')],
      ['values', t('pasteValues')],
      ['formats', t('pasteFormats')],
      ['validation', t('pasteValidation')],
      ['comments', t('pasteComments')],
    ];
    return html`
      <div
        class="ls-paste-special"
        role="dialog"
        aria-modal="true"
        aria-labelledby="paste-special-title"
        @keydown="${this._handleKeydown}"
      >
        <div id="paste-special-title" class="ls-paste-special-title">${t('pasteSpecialTitle')}</div>
        <fieldset class="ls-paste-special-group">
          <legend>${t('pasteLegend')}</legend>
          ${modes.map(
            ([mode, label]) => html`
              <label class="ls-filter-option">
                <input
                  type="radio"
                  name="paste-mode"
                  value="${mode}"
                  .checked=${options.mode === mode}
                  @change="${() => this._update({ ...options, mode })}"
                />
                <span>${label}</span>
              </label>
            `
          )}
        </fieldset>
        <label class="ls-filter-option">
          <input
            type="checkbox"
            .checked=${options.transpose}
            @change="${(e: Event) => this._update({ ...options, transpose: (e.target as HTMLInputElement).checked })}"
          />
          <span>${t('transpose')}</span>
        </label>
        <div class="ls-filter-row ls-filter-buttons">
          <button type="button" class="ls-filter-ok" @click="${this._apply}">${t('ok')}</button>
          <button type="button" class="ls-filter-action" @click="${() => this.close(true)}"
            >${t('cancel')}</button
          >
        </div>
      </div>
    `;
  }
}
