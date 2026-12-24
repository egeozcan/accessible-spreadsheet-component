import { LitElement, html, css } from 'lit';
import { customElement, property, state } from 'lit/decorators.js';
import { live } from 'lit/directives/live.js';
import { growField, insertText, isComposing, isEnterInput, isLineBreakKey, pasteLine, shrinkField } from '../controllers/text-field.js';
import { DEFAULT_LOCALIZATION, type Localization } from '../i18n/messages.js';
import { plainBreaks } from '../utils/line-breaks.js';

/** Display mode for the formula bar input. */
export type FormulaBarMode = 'raw' | 'formatted';

/** Characters that fit one line of the field, unless it is hardly there */
const ONE_LINE = 40;

/** Detail for the `formula-bar-commit` event. */
interface FormulaBarCommitDetail {
  /** The committed value from the input field */
  value: string;
  /** The cell reference the value applies to (e.g. "A1") */
  cellRef: string;
}

/** Detail for the `name-box-commit` event. */
export interface NameBoxCommitDetail {
  /** What was typed into the Name Box: a cell reference, a range or a name */
  value: string;
}

/** Detail for the `formula-bar-mode-change` event. */
interface FormulaBarModeChangeDetail {
  /** The newly selected display mode */
  mode: FormulaBarMode;
}

/**
 * `<y11n-formula-bar>` -- Reusable formula bar sub-component.
 *
 * Has the Name Box (the active cell's reference, or the name of the
 * selection; type a reference or a name and press Enter to go there, or a new
 * name to name the selection) and a text field for editing cell values. It is
 * one line high, and while it has the focus as tall as its text, over what is
 * below it. Enter commits, Alt+Enter starts a new line.
 * Supports toggling between raw (formula) and formatted (display) modes.
 * All data persistence is handled by the parent component; this component
 * communicates via custom events:
 *
 * @fires formula-bar-commit - Fired on Enter or blur when the draft differs from the source value
 * @fires formula-bar-mode-change - Fired when the user toggles between raw and formatted mode
 * @fires name-box-commit - Fired on Enter in the Name Box, with what was typed
 * @fires name-box-cancel - Fired on Escape in the Name Box
 * @fires formula-bar-line-break - Fired when Alt+Enter started a new line
 */
@customElement('y11n-formula-bar')
export class Y11nFormulaBar extends LitElement {
  @property({ type: String, attribute: 'cell-ref' }) cellRef = 'A1';
  @property({ type: String, attribute: 'raw-value' }) rawValue = '';
  @property({ type: String, attribute: 'display-value' }) displayValue = '';
  @property({ type: String }) mode: FormulaBarMode = 'raw';
  @property({ type: Boolean, attribute: 'read-only', reflect: true }) readOnly = false;
  /**
   * Text shown greyed out while the input is empty. The spreadsheet uses it
   * for the formula behind a spilled value, which can't be edited in that cell.
   */
  @property({ type: String }) placeholder = '';

  /** The defined name the selection matches, shown in the Name Box instead of the cell reference */
  @property({ type: String, attribute: 'selection-label' }) selectionLabel = '';
  /** Defined names, offered as suggestions in the Name Box */
  @property({ attribute: false }) names: string[] = [];
  /** Language of the labels; the grid passes its own */
  @property({ attribute: false }) l10n: Localization = DEFAULT_LOCALIZATION;

  /** How tall the field can get while it is edited, in px; the grid makes it half of its own height */
  @property({ type: Number, attribute: 'max-field-height' }) maxFieldHeight = 200;
  /** Whether Alt+Enter starts a new line; if not, it commits as Enter does */
  @property({ attribute: false }) lineBreaks = true;

  @state() private _draft = '';
  /** The draft the next update leaves alone (`keepDraft()`) */
  private _kept: string | null = null;
  /** The draft was committed: the field shows what became of it */
  private _committed = false;
  @state() private _focused = false;
  @state() private _nameDraft = '';

  static styles = css`
    :host {
      display: grid;
      grid-template-columns: minmax(48px, auto) auto minmax(0, 1fr);
      align-items: stretch;
      gap: 8px;
      padding: 8px;
      border-bottom: 1px solid var(--ls-border-color, #e0e0e0);
      background: var(--ls-formula-bar-bg, #f8fafc);
      color: var(--ls-text-color, #333);
      font-family: var(--ls-font-family, system-ui, -apple-system, sans-serif);
      font-size: var(--ls-font-size, 13px);
    }

    input.cell-ref {
      box-sizing: border-box;
      width: var(--ls-name-box-width, 9em);
      min-width: 48px;
      padding: 0 8px;
      text-align: center;
      font-weight: 600;
      background: var(--ls-formula-ref-bg, #fff);
    }

    .mode-toggle {
      display: inline-flex;
      border: 1px solid var(--ls-border-color, #e0e0e0);
      border-radius: 4px;
      overflow: hidden;
      background: var(--ls-formula-input-bg, #fff);
    }

    .mode-toggle button {
      border: 0;
      background: transparent;
      padding: 0 10px;
      min-height: 32px;
      cursor: pointer;
      font: inherit;
      color: inherit;
    }

    .mode-toggle button[aria-pressed='true'] {
      background: var(--ls-formula-mode-active-bg, #dbeafe);
      font-weight: 600;
    }

    /* Above the grid, which the field can grow over */
    :host(:focus-within) {
      position: relative;
      z-index: 30;
    }

    .field {
      position: relative;
      min-height: 32px;
    }

    .formula-input {
      position: absolute;
      inset: 0 0 auto;
      height: 100%;
      /* One line in the middle, as in an input: 6px where the browser can't work it out */
      padding-block: 6px;
      padding-block: max(0px, round(down, (30px - 1lh) / 2, 1px));
      overflow-y: hidden;
      resize: none;
      scrollbar-width: thin;
    }

    input,
    textarea {
      box-sizing: border-box;
      width: 100%;
      min-height: 32px;
      padding: 0 10px;
      border: 1px solid var(--ls-border-color, #e0e0e0);
      border-radius: 4px;
      font: inherit;
      color: inherit;
      outline: none;
      background: var(--ls-formula-input-bg, #fff);
    }

    input:focus,
    textarea:focus {
      border-color: #1a73e8;
      box-shadow: 0 0 0 1px rgba(26, 115, 232, 0.2);
    }

    button:disabled,
    input:disabled,
    textarea:disabled {
      opacity: 0.7;
      cursor: not-allowed;
    }
  `;

  willUpdate(changedProps: Map<string, unknown>): void {
    if (
      changedProps.has('mode') ||
      changedProps.has('cellRef') ||
      changedProps.has('rawValue') ||
      changedProps.has('displayValue')
    ) {
      // What is being typed stays when only what is in the cell changes under it
      const typing = this._focused && !this._committed && !changedProps.has('cellRef') && !changedProps.has('mode') && this._draft !== this._sourceBefore(changedProps);
      if (!typing) this._draft = this._kept ?? this._sourceValue();
    }
    if (changedProps.has('cellRef') || changedProps.has('selectionLabel')) {
      this._nameDraft = this._nameSource();
    }
  }

  protected updated(changed: Map<string, unknown>): void {
    const field = this._field;
    if (!field) return;
    // Measuring is a layout with every move to another cell: not for what takes one line anyway
    if (!this._focused && field.value.length <= ONE_LINE && !field.value.includes('\n')) {
      shrinkField(field);
      if (changed.get('_focused')) field.scrollTop = 0;
      return;
    }
    growField(field, this._focused ? this.maxFieldHeight : 0);
    if (!this._focused) field.scrollTop = 0;
  }

  private get _field(): HTMLTextAreaElement | null {
    return this.renderRoot.querySelector<HTMLTextAreaElement>('.formula-input');
  }

  /**
   * Discard the draft and show the cell's value again. The spreadsheet calls
   * this when it rejects a commit (read-only cell, failed validation, or a
   * cancelled `before-change`), so the rejected text isn't committed later.
   */
  resetDraft(): void {
    this._kept = null;
    this._draft = this._sourceValue();
  }

  /** Whether the focus is in the formula field. */
  get editing(): boolean {
    return this._focused;
  }

  /** What was typed and not committed yet, or null. */
  get draft(): string | null {
    return this._draft === this._sourceValue() ? null : this._draft;
  }

  /**
   * Go on with this text although the cell shown, or what is in it, is
   * another with the update of the grid that `updated` waits for: a
   * co-editor's change moved the cell or wrote to it.
   */
  keepDraft(text: string, updated: Promise<unknown>): void {
    const field = this._field;
    const caret = field && text !== this._draft ? [field.value.length - field.selectionStart, field.value.length - field.selectionEnd] : null;
    this._draft = text;
    this._kept = text;
    void updated
      .then(() => this.updateComplete)
      .then(() => {
        this._kept = null;
        // References before it can be longer or shorter now
        if (caret && field) field.setSelectionRange(Math.max(0, text.length - caret[0]), Math.max(0, text.length - caret[1]));
      });
  }

  /** Discard what was typed into the Name Box and show the selection again. */
  resetNameBox(): void {
    this._nameDraft = this._nameSource();
  }

  /** Go on typing in the formula field. */
  focusFormula(): void {
    this._field?.focus();
  }

  /** Focus the Name Box with its text selected, ready to type a reference or a name. */
  focusNameBox(): void {
    const box = this.shadowRoot?.querySelector<HTMLInputElement>('.name-box');
    box?.focus();
    box?.select();
  }

  private _nameSource(): string {
    return this.selectionLabel || this.cellRef;
  }

  private _onNameInput(e: Event): void {
    this._nameDraft = (e.target as HTMLInputElement).value;
  }

  private _onNameKeydown(e: KeyboardEvent): void {
    if (e.key === 'Enter') {
      e.preventDefault();
      const value = this._nameDraft.trim();
      if (value === '') {
        this._nameDraft = this._nameSource();
        return;
      }
      this.dispatchEvent(
        new CustomEvent<NameBoxCommitDetail>('name-box-commit', { detail: { value }, bubbles: true, composed: true })
      );
    } else if (e.key === 'Escape') {
      e.preventDefault();
      this._nameDraft = this._nameSource();
      this.dispatchEvent(new CustomEvent('name-box-cancel', { bubbles: true, composed: true }));
    }
  }

  private _onNameFocus(e: FocusEvent): void {
    (e.target as HTMLInputElement).select();
  }

  private _onNameBlur(): void {
    this._nameDraft = this._nameSource();
  }

  private _sourceValue(): string {
    // As the field has it, so that text nobody changed is not a draft
    return plainBreaks(this.mode === 'raw' ? this.rawValue : this.displayValue);
  }

  /** The same before an update. */
  private _sourceBefore(changed: Map<string, unknown>): string {
    const name = this.mode === 'raw' ? 'rawValue' : 'displayValue';
    return plainBreaks(changed.has(name) ? ((changed.get(name) as string | undefined) ?? '') : this[name]);
  }

  private _setMode(mode: FormulaBarMode): void {
    if (this.mode === mode) return;
    this.dispatchEvent(
      new CustomEvent<FormulaBarModeChangeDetail>('formula-bar-mode-change', {
        detail: { mode },
        bubbles: true,
        composed: true,
      })
    );
  }

  private _onInput(e: Event): void {
    this._committed = false;
    this._draft = (e.target as HTMLTextAreaElement).value;
  }

  private _commit(): void {
    this._committed = true;
    this.dispatchEvent(
      new CustomEvent<FormulaBarCommitDetail>('formula-bar-commit', {
        detail: { value: this._draft, cellRef: this.cellRef },
        bubbles: true,
        composed: true,
      })
    );
  }

  private _onKeydown(e: KeyboardEvent): void {
    if (isComposing(e)) return;
    if (this.lineBreaks && isLineBreakKey(e)) {
      e.preventDefault();
      insertText(e.target as HTMLTextAreaElement, '\n');
      this.dispatchEvent(new CustomEvent('formula-bar-line-break', { bubbles: true, composed: true }));
    } else if (e.key === 'Enter') {
      e.preventDefault();
      this._commit();
    } else if (e.key === 'Escape') {
      e.preventDefault();
      // Reverting the draft is enough: blur only commits when the draft
      // differs from the source, so no extra suppression flag is needed
      // (a sticky flag would silently drop edits typed after Escape).
      this._draft = this._sourceValue();
    }
  }

  private _onBeforeInput(e: InputEvent): void {
    if (!isEnterInput(e)) return;
    e.preventDefault();
    this._commit();
  }

  private _onBlur(): void {
    this._focused = false;
    if (this._draft !== this._sourceValue()) {
      this._commit();
    }
  }

  render() {
    const l10n = this.l10n;
    const text = l10n.strings.formulaBar;
    return html`
      <input
        class="cell-ref name-box"
        type="text"
        list="name-list"
        autocomplete="off"
        spellcheck="false"
        aria-label="${l10n.t(text.nameBox)}"
        title="${l10n.t(text.nameBoxTitle)}"
        .value="${live(this._nameDraft)}"
        @input="${this._onNameInput}"
        @keydown="${this._onNameKeydown}"
        @focus="${this._onNameFocus}"
        @blur="${this._onNameBlur}"
      />
      <datalist id="name-list">
        ${this.names.map((name) => html`<option value="${name}"></option>`)}
      </datalist>
      <div class="mode-toggle" role="group" aria-label="${l10n.t(text.modeGroup)}">
        <button
          type="button"
          aria-pressed="${this.mode === 'raw'}"
          @click="${() => this._setMode('raw')}"
        >
          ${l10n.t(text.modeRaw)}
        </button>
        <button
          type="button"
          aria-pressed="${this.mode === 'formatted'}"
          @click="${() => this._setMode('formatted')}"
        >
          ${l10n.t(text.modeFormatted)}
        </button>
      </div>
      <div class="field">
        <textarea
          class="formula-input"
          rows="1"
          enterkeyhint="done"
          .value="${live(this._draft)}"
          ?disabled="${this.readOnly}"
          placeholder="${this.placeholder}"
          @beforeinput="${this._onBeforeInput}"
          @input="${this._onInput}"
          @keydown="${this._onKeydown}"
          @paste="${pasteLine}"
          @focus="${() => (this._focused = true)}"
          @blur="${this._onBlur}"
          aria-label="${l10n.t(text.input)}"
        ></textarea>
      </div>
    `;
  }
}

declare global {
  interface HTMLElementTagNameMap {
    'y11n-formula-bar': Y11nFormulaBar;
  }
}
