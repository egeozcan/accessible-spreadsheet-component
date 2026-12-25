import { css, html, nothing } from 'lit';
import type { PropertyValues, TemplateResult } from 'lit';
import { property, state } from 'lit/decorators.js';
import type { FormatChoice } from '../formats/categories.js';
import type { SelectionFormat, SelectionFormatChange } from '../formats/merge.js';
import type { MessageParams } from '../i18n/messages.js';
import type { BorderEdge } from '../types.js';
import { borderTab } from './format/border-tab.js';
import type { FormatSampleCell, FormatText, TabContext } from './format/context.js';
import { type Draft, EMPTY_DRAFT, FORMAT_TABS, type FormatTab, changeOf, readTyped } from './format/draft.js';
import { alignmentTab, fillTab, fontTab, protectionTab } from './format/look-tabs.js';
import { choiceFor, numberTab, readCode, sampleText, setNumberFormat } from './format/number-tab.js';
import { ModalDialog } from './modal.js';

export type { FormatSampleCell } from './format/context.js';
export type { FormatTab } from './format/draft.js';

/** Below this width the tabs are above what they show. */
const NARROW = 460;
/** How long the sample has to stay the same to be said. */
const SAMPLE_DELAY = 600;

/** The tab each typed field is on. */
const FIELD_TABS = { code: 'number', decimals: 'number', indent: 'alignment', family: 'font', size: 'font' } as const;

/**
 * `<y11n-format-dialog>` -- The Format cells dialog: number format,
 * alignment, font, borders, fill and protection of the selected cells. It
 * holds no cells: the grid says what they have, and gets what was touched.
 *
 * @fires format-save - What to change (`SelectionFormatChange`)
 * @fires dialog-close - It was dismissed, or applied without a change
 */
export class Y11nFormatDialog extends ModalDialog {
  @property({ type: String }) tab: FormatTab = 'number';
  /** What the selected cells have */
  @property({ attribute: false }) selection: SelectionFormat | null = null;
  @property({ attribute: false }) cell: FormatSampleCell = { value: null, text: '' };
  /** The codes of the workbook's custom number formats */
  @property({ attribute: false }) codes: readonly string[] = [];
  /** The sheet is protected: cells can't be locked or unlocked */
  @property({ type: Boolean }) sheetProtected = false;

  @state() private _draft: Draft = EMPTY_DRAFT;
  @state() private _choice: FormatChoice | null = null;
  @state() private _line: BorderEdge = { style: 'thin' };
  @state() private _narrow = false;
  @state() private _saidSample = '';
  private _sampleTimer: ReturnType<typeof setTimeout> | null = null;
  private _observer: ResizeObserver | null = null;

  static styles = [
    ModalDialog.styles,
    css`
      :host {
        --_dialog-width: 620px;
      }

      .tabs-and-panel {
        display: flex;
        gap: 14px;
        min-height: 300px;
      }

      [role='tablist'] {
        display: flex;
        flex: 0 0 auto;
        flex-direction: column;
        gap: 2px;
        border-right: 1px solid var(--ls-border-color, #e0e0e0);
      }

      [role='tab'] {
        border-color: transparent;
        border-right: 3px solid transparent;
        border-radius: 3px 0 0 3px;
        text-align: left;
      }

      [role='tab'][aria-selected='true'] {
        border-right-color: currentColor;
        background: var(--ls-header-bg, #f3f3f3);
        font-weight: 600;
      }

      [role='tabpanel'] {
        display: flex;
        flex: 1;
        flex-direction: column;
        gap: 10px;
        min-width: 0;
      }

      .narrow .tabs-and-panel {
        flex-direction: column;
        min-height: 0;
      }

      .narrow [role='tablist'] {
        flex-flow: row wrap;
        border-right: 0;
        border-bottom: 1px solid var(--ls-border-color, #e0e0e0);
      }

      .narrow [role='tab'] {
        border-right: 1px solid transparent;
        border-bottom: 3px solid transparent;
        border-radius: 3px 3px 0 0;
      }

      .narrow [role='tab'][aria-selected='true'] {
        border-right-color: transparent;
        border-bottom-color: currentColor;
      }

      p {
        margin: 0;
      }

      .label {
        font-weight: 600;
      }

      .sample {
        min-height: 30px;
        padding: 5px 8px;
        border: 1px solid var(--ls-border-color, #e0e0e0);
        overflow: hidden;
        text-overflow: ellipsis;
        white-space: pre;
      }

      .line-sample {
        width: 120px;
      }

      button.toggle[aria-pressed='true'] {
        border-width: 2px;
        background: var(--ls-header-selected-bg, #dbe7fb);
        font-weight: 600;
      }

      button.toggle[aria-pressed='mixed'] {
        border-style: dashed;
      }

      .border-edges {
        display: flex;
        flex-wrap: wrap;
        gap: 12px;
        align-items: center;
      }

      .border-edges .row {
        flex: 1 1 200px;
      }

      .border-preview {
        flex: 0 0 auto;
        padding: 6px;
        background: var(--ls-editor-bg, #fff);
      }

      .border-preview-row {
        display: flex;
      }

      .border-preview-row > div {
        display: flex;
        align-items: center;
        justify-content: center;
        width: 52px;
        height: 32px;
      }

      .border-preview-row span {
        width: 26px;
        height: 4px;
        background: var(--ls-border-color, #e0e0e0);
      }

      @media (forced-colors: active) {
        /* A transparent border is drawn there */
        [role='tab'],
        .narrow [role='tab'] {
          border-color: ButtonFace;
        }

        [role='tab'][aria-selected='true'],
        .narrow [role='tab'][aria-selected='true'],
        button.toggle[aria-pressed='true'] {
          border-color: Highlight;
        }
      }
    `,
  ];

  private _t(key: FormatText, params?: MessageParams): string {
    return this.l10n.t(this.l10n.strings.format[key], params);
  }

  disconnectedCallback(): void {
    super.disconnectedCallback();
    if (this._sampleTimer !== null) clearTimeout(this._sampleTimer);
    this._observer?.disconnect();
    this._observer = null;
  }

  protected firstUpdated(): void {
    if (typeof ResizeObserver === 'undefined') return;
    // In the next frame: what it changes is measured again in this one
    this._observer = new ResizeObserver(() => requestAnimationFrame(() => (this._narrow = this.offsetWidth < NARROW)));
    this._observer.observe(this);
  }

  protected willUpdate(): void {
    if (!this.hasUpdated && this.selection) this._choice = choiceFor(this._context(this.selection));
  }

  protected updated(changed: PropertyValues): void {
    super.updated(changed);
    if (this.tab !== 'number' || !this.selection) return;
    const text = sampleText(this._context(this.selection), this._choice);
    if (this._sampleTimer !== null) clearTimeout(this._sampleTimer);
    // The first one is read with the dialog; typing says it once it is done
    this._sampleTimer = setTimeout(() => {
      this._saidSample = text === '' ? '' : `${this._t('sample')}: ${text}`;
    }, SAMPLE_DELAY);
  }

  private _context(selection: SelectionFormat): TabContext {
    return {
      l10n: this.l10n,
      draft: this._draft,
      selection,
      cell: this.cell,
      codes: this.codes,
      t: (key, params) => this._t(key, params),
      touch: (change) => (this._draft = { ...this._draft, ...change }),
      text: (id, label, value, set, options) => this._textField(id, label, value, set, options),
      select: (id, label, options, value, change) => this._selectField(id, label, options, value, change),
    };
  }

  private _choose(choice: FormatChoice): void {
    // What is typed belongs to the category it was typed in
    if (choice.category !== this._choice?.category) this._draft = { ...this._draft, typed: { ...this._draft.typed, code: undefined, decimals: undefined } };
    this._choice = choice;
    setNumberFormat(this._context(this.selection!), choice);
  }

  /** The first field that can't be applied, shown and focused. */
  private _firstProblem(): boolean {
    for (const [field, tab] of Object.entries(FIELD_TABS) as Array<[keyof typeof FIELD_TABS, FormatTab]>) {
      const typed = this._draft.typed[field];
      if (typed === undefined) continue;
      const wrong = field === 'code' ? readCode(typed, this.l10n).problem !== null : 'problem' in readTyped(field, typed);
      if (!wrong) continue;
      this.tab = tab;
      void this.updateComplete.then(() => this.renderRoot.querySelector<HTMLElement>(`#format-${field}`)?.focus());
      return true;
    }
    return false;
  }

  private _save(e: Event): void {
    e.preventDefault();
    if (this._firstProblem()) return;
    const change = changeOf(this._draft);
    if (change) this._emit<SelectionFormatChange>('format-save', change);
    else this._close();
  }

  focusInitial(): void {
    this.renderRoot.querySelector<HTMLElement>('[data-initial]')?.focus();
  }

  private _handleTabKeydown(e: KeyboardEvent): void {
    const i = FORMAT_TABS.indexOf(this.tab);
    const n = FORMAT_TABS.length;
    const next = { ArrowDown: i + 1, ArrowRight: i + 1, ArrowUp: i - 1, ArrowLeft: i - 1, Home: 0, End: n - 1 }[e.key];
    if (next === undefined || e.ctrlKey || e.altKey || e.metaKey) return;
    e.preventDefault();
    this.tab = FORMAT_TABS[(next + n) % n];
    void this.updateComplete.then(() => this.renderRoot.querySelector<HTMLElement>('[role="tab"][aria-selected="true"]')?.focus());
  }

  private _panel(tab: TabContext): TemplateResult {
    // The theme's colors, which cells without their own have
    const colors = () => {
      const style = getComputedStyle(this);
      return { text: style.color, background: style.getPropertyValue('--ls-cell-bg').trim() || '#ffffff' };
    };
    switch (this.tab) {
      case 'number':
        return numberTab(tab, this._choice, (choice) => this._choose(choice));
      case 'alignment':
        return alignmentTab(tab);
      case 'font':
        return fontTab(tab, colors());
      case 'border':
        return borderTab(tab, this._line, (line) => (this._line = line));
      case 'fill':
        return fillTab(tab, colors());
      case 'protection':
        return protectionTab(tab, this.sheetProtected);
    }
  }

  protected render() {
    if (!this.selection) return nothing;
    return this._dialog(
      this._t('title'),
      html`<form novalidate class="${this._narrow ? 'narrow' : ''}" @submit="${this._save}">
        <div class="tabs-and-panel">
          <div role="tablist" aria-label="${this._t('tabs')}" aria-orientation="${this._narrow ? 'horizontal' : 'vertical'}" @keydown="${this._handleTabKeydown}">
            ${FORMAT_TABS.map(
              (tab) => html`<button
                type="button" role="tab" id="format-tab-${tab}"
                aria-selected="${String(tab === this.tab)}"
                aria-controls="${tab === this.tab ? 'format-panel' : nothing}"
                tabindex="${tab === this.tab ? 0 : -1}"
                ?data-initial=${tab === this.tab}
                @click="${() => (this.tab = tab)}"
              >${this._t(tab)}</button>`
            )}
          </div>
          <div role="tabpanel" id="format-panel" aria-labelledby="format-tab-${this.tab}">${this._panel(this._context(this.selection))}</div>
        </div>
        <div class="sr-only" role="status">${this._saidSample}</div>
        ${this._statusLine()}
        <div class="buttons">
          <button id="format-apply" type="submit" class="primary">${this._t('apply')}</button>
          <button id="format-cancel" type="button" @click="${this._close}">${this._t('cancel')}</button>
        </div>
      </form>`
    );
  }
}

if (!customElements.get('y11n-format-dialog')) customElements.define('y11n-format-dialog', Y11nFormatDialog);

declare global {
  interface HTMLElementTagNameMap {
    'y11n-format-dialog': Y11nFormatDialog;
  }
}
