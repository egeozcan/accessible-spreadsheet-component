import { css, html, nothing } from 'lit';
import type { PropertyValues, TemplateResult } from 'lit';
import { property, state } from 'lit/decorators.js';
import type { MessageParams } from '../i18n/messages.js';
import type { ValidationStrings } from '../i18n/ns/validation.js';
import type { SheetValidationOperator, SheetValidationType } from '../types.js';
import { parseA1Range } from '../utils/conditional-format.js';
import { VALIDATION_OPERATORS, VALIDATION_TYPES, hasLimits, takesTwo } from '../validation/rule.js';
import { readLimit, readerLocale } from '../validation/words.js';
import type { MoveText, TextKind } from './follow.js';
import { ModalDialog } from './modal.js';

type ErrorStyle = 'stop' | 'warning' | 'information';

/** A rule as it is written in the dialog: every field in the reader's language. */
export interface ValidationDraft {
  type: SheetValidationType;
  operator: SheetValidationOperator;
  /** The limit, the formula, or the cells a list is in */
  formula1: string;
  formula2: string;
  /** Where a list has its values */
  source: 'values' | 'cells';
  /** One on each line */
  values: string;
  ignoreBlank: boolean;
  dropdown: boolean;
  prompt: { title: string; text: string };
  error: { style: ErrorStyle; title: string; text: string };
  /** For all cells that have the rule, not only the selected ones */
  everywhere: boolean;
}

const TABS = ['settings', 'prompt', 'error'] as const;
type Tab = (typeof TABS)[number];
const ERROR_STYLES: readonly ErrorStyle[] = ['stop', 'warning', 'information'];
const EMPTY: ValidationDraft = {
  type: 'any',
  operator: 'between',
  formula1: '',
  formula2: '',
  source: 'values',
  values: '',
  ignoreBlank: true,
  dropdown: true,
  prompt: { title: '', text: '' },
  error: { style: 'stop', title: '', text: '' },
  everywhere: false,
};

type Text = { [K in keyof ValidationStrings]: ValidationStrings[K] extends string | { other: string } ? K : never }[keyof ValidationStrings];

/**
 * What may be entered in the selected cells, the message shown with them,
 * and what happens to a value that isn't allowed.
 *
 * @fires validation-save - What was written (`ValidationDraft`)
 * @fires validation-remove - `{ everywhere }`: also from the cells that aren't selected
 * @fires dialog-close - It was dismissed
 */
export class Y11nValidationDialog extends ModalDialog {
  /** What it starts with */
  @property({ attribute: false }) start: ValidationDraft = EMPTY;
  /** The selected cells, and the first of them, which formulas are written for */
  @property({ type: String }) cells = '';
  @property({ type: String }) first = '';
  /** How a date, a time and a range are written */
  @property({ attribute: false }) examples = { date: '', time: '', cells: '' };
  /** The cells have a rule */
  @property({ type: Boolean }) exists = false;
  /** They don't all have the same */
  @property({ type: Boolean }) several = false;
  /** Other cells have it too */
  @property({ type: Boolean }) shared = false;
  /** What is said about a refused value when the draft has no message; empty while it can't be known */
  @property({ attribute: false }) errorDefault: ((draft: ValidationDraft) => string) | null = null;

  @state() private _draft: ValidationDraft = EMPTY;
  @state() private _tab: Tab = 'settings';

  static styles = [
    ModalDialog.styles,
    css`
      [role='tablist'] {
        display: flex;
        flex-wrap: wrap;
        gap: 2px;
        border-bottom: 1px solid var(--ls-border-color, #e0e0e0);
      }

      [role='tab'] {
        border-color: transparent;
        border-bottom: 3px solid transparent;
        border-radius: 3px 3px 0 0;
      }

      [role='tab'][aria-selected='true'] {
        border-bottom-color: currentColor;
        background: var(--ls-header-bg, #f3f3f3);
        font-weight: 600;
      }

      [role='tabpanel'] {
        display: flex;
        flex-direction: column;
        gap: 10px;
        min-width: 0;
      }

      p {
        margin: 0;
      }

      @media (forced-colors: active) {
        /* A transparent border is drawn there */
        [role='tab'] {
          border-color: ButtonFace;
        }

        [role='tab'][aria-selected='true'] {
          border-color: Highlight;
        }
      }
    `,
  ];

  private _t(key: Text, params?: MessageParams): string {
    return this.l10n.t(this.l10n.strings.validation[key], params);
  }

  protected willUpdate(changed: PropertyValues): void {
    if (changed.has('start')) this._draft = this.start;
    // The tab the field to correct is on
    const field = changed.has('problem') && this.problem?.field;
    if (field) this._tab = TABS.find((tab) => field.startsWith(`validation-${tab}-`)) ?? 'settings';
  }

  protected _follow(move: MoveText): void {
    const { type, source, formula1, formula2 } = this._draft;
    const of = { at: parseA1Range(this.cells) };
    const locale = readerLocale(this.l10n);
    // A limit is a number, a date or a time (`10:3` is on its way to one), or else names cells, also without a `=`
    const limit = (text: string): TextKind => (/^\s*\d/.test(text) || readLimit(text, locale) !== null ? 'text' : 'cells');
    const kind = (text: string): TextKind => (type === 'custom' ? 'formula' : type === 'list' && source === 'cells' ? 'cells' : limit(text));
    this._set({ formula1: move(formula1, kind(formula1), of), formula2: move(formula2, kind(formula2), of) });
    // The grid says so too, but not before the next change when several come at once
    this.cells = move(this.cells, 'cells');
  }

  private _set(change: Partial<ValidationDraft>): void {
    this._draft = { ...this._draft, ...change };
  }

  private _handleTabKeydown(e: KeyboardEvent): void {
    const i = TABS.indexOf(this._tab);
    const next = { ArrowRight: i + 1, ArrowLeft: i - 1, Home: 0, End: TABS.length - 1 }[e.key];
    if (next === undefined || e.ctrlKey || e.altKey || e.metaKey) return;
    e.preventDefault();
    this._tab = TABS[(next + TABS.length) % TABS.length];
    void this.updateComplete.then(() => this.renderRoot.querySelector<HTMLElement>('[role="tab"][aria-selected="true"]')?.focus());
  }

  private readonly _save = (e: Event): void => {
    e.preventDefault();
    this._emit<ValidationDraft>('validation-save', this._draft);
  };

  private _settings(): TemplateResult {
    const { type, operator, formula1, formula2, source, values, ignoreBlank, dropdown } = this._draft;
    const { strings } = this.l10n;
    const words = strings.validation;
    const two = takesTwo(operator);
    const hint =
      type === 'date' ? this._t('dateHint', { example: this.examples.date }) : type === 'time' ? this._t('timeHint', { example: this.examples.time }) : this._t('limitHint');
    const first = operator === 'equal' || operator === 'notEqual' ? 'value' : operator.startsWith('less') ? 'maximum' : 'minimum';
    // A formula of one kind means nothing in another
    const kind = (t: SheetValidationType) => (hasLimits(t) ? 'limits' : t);
    return html`
      ${this._selectField<SheetValidationType>(
        'validation-type',
        this._t('allow'),
        VALIDATION_TYPES.map((t) => [t, this.l10n.t(words.types[t])] as const),
        type,
        (next) => this._set({ type: next, ...(kind(next) === kind(type) ? {} : { formula1: '', formula2: '' }) })
      )}
      ${type === 'list'
        ? html`<fieldset>
            <legend>${this._t('source')}</legend>
            ${(['values', 'cells'] as const).map(
              (from) => html`<label class="radio"
                ><input type="radio" name="validation-source" value="${from}" .checked=${from === source} @change="${() => this._set({ source: from })}" />${this._t(from === 'values' ? 'sourceValues' : 'sourceCells')}</label
              >`
            )}
            ${source === 'values'
              ? this._textField('validation-values', this._t('values'), values, (text) => this._set({ values: text }), { hint: this._t('valuesHint'), lines: 6 })
              : this._textField('validation-reference', this._t('reference'), formula1, (text) => this._set({ formula1: text }), {
                  hint: this._t('referenceHint', { example: this.examples.cells }),
                })}
          </fieldset>`
        : nothing}
      ${type === 'custom'
        ? this._textField('validation-formula', this._t('formula'), formula1, (text) => this._set({ formula1: text }), { hint: this._t('formulaHint', { ref: this.first }) })
        : nothing}
      ${hasLimits(type)
        ? html`${this._selectField<SheetValidationOperator>(
              'validation-operator',
              this._t('compare'),
              VALIDATION_OPERATORS.map((o) => [o, this.l10n.t(words.operators[o])] as const),
              operator,
              (next) => this._set({ operator: next })
            )}
            ${this._textField('validation-min', this._t(first), formula1, (text) => this._set({ formula1: text }), { hint })}
            ${two ? this._textField('validation-max', this._t('maximum'), formula2, (text) => this._set({ formula2: text })) : nothing}`
        : nothing}
      ${type === 'any' ? nothing : this._checkField('validation-ignore-blank', this._t('ignoreBlank'), ignoreBlank, (on) => this._set({ ignoreBlank: on }))}
      ${type === 'list' ? this._checkField('validation-dropdown', this._t('dropdown'), dropdown, (on) => this._set({ dropdown: on })) : nothing}
    `;
  }

  private _prompt(): TemplateResult {
    const { prompt } = this._draft;
    return html`
      <p class="hint">${this._t('promptHint')}</p>
      ${this._textField('validation-prompt-title', this._t('promptTitle'), prompt.title, (title) => this._set({ prompt: { ...prompt, title } }))}
      ${this._textField('validation-prompt-text', this._t('promptText'), prompt.text, (text) => this._set({ prompt: { ...prompt, text } }), { lines: 4 })}
    `;
  }

  private _error(): TemplateResult {
    const { error } = this._draft;
    const words = this.l10n.strings.validation;
    const text = this.errorDefault?.(this._draft) ?? '';
    return html`
      <fieldset>
        <legend>${this._t('errorStyle')}</legend>
        ${ERROR_STYLES.map(
          (style) => html`<label class="radio"
            ><input
              type="radio"
              name="validation-style"
              value="${style}"
              .checked=${style === error.style}
              @change="${() => this._set({ error: { ...error, style } })}"
            /><span>${this.l10n.t(words.errorStyles[style])} <span class="hint">${this.l10n.t(words.errorStyleHints[style])}</span></span></label
          >`
        )}
      </fieldset>
      ${this._textField('validation-error-title', this._t('errorTitle'), error.title, (title) => this._set({ error: { ...error, title } }))}
      ${this._textField('validation-error-text', this._t('errorText'), error.text, (next) => this._set({ error: { ...error, text: next } }), {
        lines: 4,
        hint: text ? this._t('errorTextHint', { text }) : undefined,
      })}
    `;
  }

  protected render() {
    const panel = { settings: () => this._settings(), prompt: () => this._prompt(), error: () => this._error() }[this._tab];
    return this._dialog(
      this._t('title'),
      html`<form novalidate @submit="${this._save}">
        <p>${this._t('cells', { range: this.cells })}</p>
        ${this.several ? html`<p class="status">${this._t('severalRules')}</p>` : nothing}
        <div role="tablist" aria-label="${this._t('tabs')}" @keydown="${this._handleTabKeydown}">
          ${TABS.map(
            (tab) => html`<button
              type="button"
              role="tab"
              id="validation-tab-${tab}"
              aria-selected="${String(tab === this._tab)}"
              aria-controls="${tab === this._tab ? 'validation-panel' : nothing}"
              tabindex="${tab === this._tab ? 0 : -1}"
              @click="${() => (this._tab = tab)}"
            >${this._t(tab)}</button>`
          )}
        </div>
        <div role="tabpanel" id="validation-panel" aria-labelledby="validation-tab-${this._tab}">${panel()}</div>
        ${this.shared ? this._checkField('validation-everywhere', this._t('everywhere'), this._draft.everywhere, (everywhere) => this._set({ everywhere })) : nothing}
        ${this._statusLine()}
        <div class="buttons">
          <button id="validation-save" type="submit" class="primary">${this._t('save')}</button>
          <button id="validation-cancel" type="button" @click="${this._close}">${this._t('cancel')}</button>
          ${this.exists
            ? html`<button id="validation-remove" type="button" class="apart" @click="${() => this._emit('validation-remove', { everywhere: this._draft.everywhere })}">${this._t('remove')}</button>`
            : nothing}
        </div>
      </form>`
    );
  }

  focusInitial(): void {
    this.renderRoot.querySelector<HTMLElement>('#validation-type')?.focus();
  }
}

if (!customElements.get('y11n-validation-dialog')) customElements.define('y11n-validation-dialog', Y11nValidationDialog);

declare global {
  interface HTMLElementTagNameMap {
    'y11n-validation-dialog': Y11nValidationDialog;
  }
}
