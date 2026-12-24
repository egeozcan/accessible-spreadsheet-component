import { html, nothing } from 'lit';
import type { TemplateResult } from 'lit';
import { property, state } from 'lit/decorators.js';
import type { SheetSparkline } from '../types.js';
import { SERIES_COLORS } from '../charts/palette.js';
import type { ChartsStrings } from '../i18n/ns/charts.js';
import type { MoveText } from './follow.js';
import { ModalDialog } from './modal.js';

/** Sparklines as they are filled in: what is stored, with range and data as text. */
export interface SparklineDraft extends Omit<SheetSparkline, 'id' | 'range' | 'source'> {
  range: string;
  source: string;
}

type Text = Exclude<keyof ChartsStrings, 'types' | 'typesShort' | 'stackedTypes' | 'legends'>;

/**
 * `<y11n-sparkline-dialog>` -- Adds sparklines to cells, or changes them. It
 * holds none: the grid passes them in and applies what is saved.
 *
 * @fires sparkline-save - What was filled in (`SparklineDraft`)
 * @fires sparkline-remove - "Remove sparklines"
 * @fires dialog-close - It was dismissed
 */
export class Y11nSparklineDialog extends ModalDialog {
  /** What it starts with */
  @property({ attribute: false }) start: SparklineDraft | null = null;
  @property({ type: Boolean }) existing = false;

  @state() private _draft: SparklineDraft | null = null;

  private _t(key: Text): string {
    return this.l10n.t(this.l10n.strings.charts[key]);
  }

  protected willUpdate(): void {
    this._draft ??= this.start;
  }

  protected _follow(move: MoveText): void {
    const { source, range } = this._draft!;
    this._set({ source: move(source, 'cells'), range: move(range, 'cells') });
  }

  private _set(changes: Partial<SparklineDraft>): void {
    this._draft = { ...this._draft!, ...changes };
  }

  private _save(e: Event): void {
    e.preventDefault();
    if (!this.readOnly && this._draft) this._emit<SparklineDraft>('sparkline-save', this._draft);
  }

  protected render(): TemplateResult | typeof nothing {
    const draft = this._draft;
    if (!draft) return nothing;
    return this._dialog(
      this._t(this.existing ? 'sparklineEditTitle' : 'sparklineTitle'),
      html`<form novalidate @submit="${this._save}">
        ${this._textField('sparkline-source', this._t('sparklineSource'), draft.source, (source) => this._set({ source }), { hint: this._t('sparklineSourceHint') })}
        ${this._textField('sparkline-range', this._t('sparklineRange'), draft.range, (range) => this._set({ range }))}
        ${this._selectField(
          'sparkline-type',
          this._t('sparklineType'),
          [['line', this._t('sparklineLine')], ['column', this._t('sparklineColumn')], ['winLoss', this._t('sparklineWinLossType')]],
          draft.type,
          (type) => this._set({ type })
        )}
        ${draft.type === 'line' ? this._checkField('sparkline-markers', this._t('sparklineMarkers'), draft.markers, (markers) => this._set({ markers })) : nothing}
        ${draft.type === 'winLoss' ? nothing : this._checkField('sparkline-axis', this._t('sparklineSameScale'), draft.axis === 'group', (on) => this._set({ axis: on ? 'group' : 'own' }))}
        <div class="row">
          ${this._checkField('sparkline-own', this._t('ownColor'), draft.color !== undefined, (on) => this._set({ color: on ? SERIES_COLORS[0] : undefined }))}
          ${draft.color !== undefined
            ? html`<label class="check"
                >${this._t('color')}<input
                  type="color"
                  id="sparkline-color"
                  ?disabled=${this.readOnly}
                  .value="${/^#[0-9a-f]{6}$/i.test(draft.color) ? draft.color : '#000000'}"
                  @input="${(e: Event) => this._set({ color: (e.target as HTMLInputElement).value })}"
              /></label>`
            : nothing}
        </div>
        ${this._statusLine()}
        <div class="buttons">
          ${this.readOnly ? nothing : html`<button id="sparkline-save" type="submit" class="primary">${this._t(this.existing ? 'save' : 'create')}</button>`}
          <button id="sparkline-close" type="button" @click="${this._close}">${this._t(this.readOnly ? 'close' : 'cancel')}</button>
          ${this.existing && !this.readOnly
            ? html`<button id="sparkline-remove" type="button" class="apart" @click="${() => this._emit('sparkline-remove')}">${this._t('sparklineRemove')}</button>`
            : nothing}
        </div>
      </form>`
    );
  }
}

if (!customElements.get('y11n-sparkline-dialog')) customElements.define('y11n-sparkline-dialog', Y11nSparklineDialog);

declare global {
  interface HTMLElementTagNameMap {
    'y11n-sparkline-dialog': Y11nSparklineDialog;
  }
}
