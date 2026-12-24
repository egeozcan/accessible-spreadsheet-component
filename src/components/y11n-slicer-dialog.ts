import { html, nothing } from 'lit';
import type { TemplateResult } from 'lit';
import { property, state } from 'lit/decorators.js';
import type { SortDirection } from '../types.js';
import type { SlicersStrings } from '../i18n/ns/slicers.js';
import { ModalDialog } from './modal.js';

/** Something slicers can filter. */
export interface SlicerSourceChoice {
  /** What the grid knows it by */
  key: string;
  label: string;
  fields: readonly string[];
}

/** What new slicers are to be for. */
export interface SlicerCreateDetail {
  source: string;
  fields: string[];
}

/** The settings of a slicer as they are filled in: numbers as typed. */
export interface SlicerSettings {
  title: string;
  columns: string;
  sort: SortDirection;
  width: string;
  height: string;
}

/**
 * `<y11n-slicer-dialog>` -- Inserts slicers, one for each column that is
 * checked, or changes one. It holds none: the grid passes in what there is
 * and applies what is chosen.
 *
 * @fires slicer-create - The columns chosen (`SlicerCreateDetail`)
 * @fires slicer-save - The settings of the slicer (`SlicerSettings`)
 * @fires dialog-close - It was dismissed
 */
export class Y11nSlicerDialog extends ModalDialog {
  /** What there is to filter, when it is to insert slicers */
  @property({ attribute: false }) sources: readonly SlicerSourceChoice[] = [];
  /** The source chosen at first */
  @property({ type: String }) source = '';
  /** The settings of the slicer that is changed; null to insert some */
  @property({ attribute: false }) settings: SlicerSettings | null = null;

  @state() private _source: string | null = null;
  @state() private _fields: ReadonlySet<string> = new Set();
  @state() private _draft: SlicerSettings | null = null;

  private _t(key: keyof SlicersStrings): string {
    return this.l10n.t(this.l10n.strings.slicers[key]);
  }

  protected willUpdate(): void {
    this._draft ??= this.settings;
    this._source ??= this.source || (this.sources[0]?.key ?? '');
  }

  private _set(changes: Partial<SlicerSettings>): void {
    this._draft = { ...this._draft!, ...changes };
  }

  private _save(e: Event): void {
    e.preventDefault();
    if (this.readOnly) return;
    if (this._draft) return this._emit<SlicerSettings>('slicer-save', this._draft);
    const fields = this._choice?.fields.filter((field) => this._fields.has(field)) ?? [];
    this._emit<SlicerCreateDetail>('slicer-create', { source: this._source!, fields });
  }

  private get _choice(): SlicerSourceChoice | undefined {
    return this.sources.find(({ key }) => key === this._source);
  }

  private _renderFields(): TemplateResult {
    const error = this._fault('slicer-fields');
    return html`${this.sources.length > 1
        ? this._selectField(
            'slicer-source',
            this._t('source'),
            this.sources.map(({ key, label }) => [key, label] as const),
            this._source!,
            (source) => {
              this._source = source;
              this._fields = new Set();
            }
          )
        : html`<div>${this._choice?.label}</div>`}
      <fieldset id="slicer-fields" tabindex="-1" aria-describedby=${error ? 'slicer-fields-error' : nothing}>
        <legend>${this._t('fields')}</legend>
        ${this._choice?.fields.map((field, i) =>
          this._checkField(`slicer-field-${i}`, field, this._fields.has(field), (on) => {
            const next = new Set(this._fields);
            if (on) next.add(field);
            else next.delete(field);
            this._fields = next;
          })
        )}
        ${error ? html`<span id="slicer-fields-error" class="status">${error}</span>` : nothing}
      </fieldset>`;
  }

  private _renderSettings(draft: SlicerSettings): TemplateResult {
    const number = (key: 'columns' | 'width' | 'height') =>
      this._textField(`slicer-${key}`, this._t(key), draft[key], (text) => this._set({ [key]: text }), { number: true });
    return html`${this._textField('slicer-title', this._t('title'), draft.title, (title) => this._set({ title }), { hint: this._t('titleHint') })}
      ${this._selectField('slicer-order', this._t('order'), [['ascending', this._t('ascending')], ['descending', this._t('descending')]], draft.sort, (sort) => this._set({ sort }))}
      ${number('columns')} ${number('width')} ${number('height')}`;
  }

  protected render(): TemplateResult {
    const existing = this._draft !== null;
    return this._dialog(
      this._t(existing ? 'editTitle' : 'createTitle'),
      html`<form novalidate @submit=${this._save}>
        ${this._draft ? this._renderSettings(this._draft) : this._renderFields()} ${this._statusLine()}
        <div class="buttons">
          ${this.readOnly ? nothing : html`<button id="slicer-save" type="submit" class="primary">${this._t(existing ? 'save' : 'create')}</button>`}
          <button id="slicer-close" type="button" @click=${this._close}>${this._t(this.readOnly ? 'close' : 'cancel')}</button>
        </div>
      </form>`
    );
  }
}

if (!customElements.get('y11n-slicer-dialog')) customElements.define('y11n-slicer-dialog', Y11nSlicerDialog);

declare global {
  interface HTMLElementTagNameMap {
    'y11n-slicer-dialog': Y11nSlicerDialog;
  }
}
