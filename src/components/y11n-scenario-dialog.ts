import { css, html, nothing } from 'lit';
import type { PropertyValues, TemplateResult } from 'lit';
import { property, state } from 'lit/decorators.js';
import type { MessageParams } from '../i18n/messages.js';
import type { WhatIfStrings } from '../i18n/ns/whatif.js';
import { MAX_SCENARIO_CELLS } from '../whatif/scenarios.js';
import type { MoveText } from './follow.js';
import { ModalDialog } from './modal.js';

/** A scenario in the list. */
export interface ScenarioItem {
  id: string;
  name: string;
  comment: string;
  /** What it does, in words */
  effect: string;
}

/** A scenario as it is filled in, and the detail of `scenario-save`. */
export interface ScenarioDraft {
  /** Null for a new one */
  id: string | null;
  name: string;
  /** The changing cells, as typed */
  cells: string;
  comment: string;
  /** What is typed for each cell, by its reference */
  values: Readonly<Record<string, string>>;
}

/** A changing cell in the editor. */
export interface ScenarioField {
  ref: string;
  /** Its name with its reference, or just that */
  label: string;
  /** What it holds now, or in the scenario that is edited */
  value: string;
}

/** What the dialog shows; a new object opens that view. */
export type ScenarioView =
  | { kind: 'list'; selected?: string }
  | { kind: 'edit'; draft: ScenarioDraft }
  | { kind: 'summary'; results: string };

/** What the dialog asks the grid. */
export interface ScenarioTools {
  /** The cells a text names, or what is wrong with it */
  fields(cells: string, id: string | null): ScenarioField[] | string;
}

/**
 * `<y11n-scenario-dialog>` -- The scenarios of a sheet: shows, adds, edits
 * and deletes them and makes a summary. It holds none; the grid gives it
 * the view to show and applies what is chosen.
 *
 * @fires scenario-show - Put its values into the cells (`detail.id`)
 * @fires scenario-open - Go to the editor (`detail.id`, null for a new one)
 * @fires scenario-save - What was filled in (`ScenarioDraft`)
 * @fires scenario-remove - Delete it (`detail.id`)
 * @fires scenario-summary - Go to the summary's options, or with `detail.results` make it
 * @fires scenario-back - Go back to the list
 * @fires dialog-close - It was dismissed
 */
export class Y11nScenarioDialog extends ModalDialog {
  /** Name of the sheet */
  @property({ type: String }) sheet = '';
  @property({ attribute: false }) scenarios: readonly ScenarioItem[] = [];
  @property({ attribute: false }) view: ScenarioView = { kind: 'list' };
  @property({ attribute: false }) tools: ScenarioTools | null = null;
  /** Scenarios can be shown, not changed: the sheet is protected */
  @property({ type: Boolean }) locked = false;

  @state() private _selected: string | null = null;
  @state() private _draft: ScenarioDraft = { id: null, name: '', cells: '', comment: '', values: {} };
  @state() private _fields: ScenarioField[] = [];
  @state() private _results = '';
  /** What to focus after the next update */
  private _focusNext: string | null = null;

  static styles = [
    ModalDialog.styles,
    css`
      select[size] { min-height: 0; padding: 2px; }
      option { padding: 3px 4px; }

      .detail { display: flex; flex-direction: column; gap: 4px; overflow-wrap: anywhere; }
      .comment { white-space: pre-line; }
      .values { display: grid; grid-template-columns: repeat(auto-fill, minmax(180px, 1fr)); gap: 8px; max-height: 220px; overflow: auto; padding: 2px; }
      .values label { overflow-wrap: anywhere; }
    `,
  ];

  private _t(key: keyof WhatIfStrings, params?: MessageParams): string {
    return this.l10n.t(this.l10n.strings.whatif[key], params);
  }

  protected willUpdate(changed: PropertyValues<this>): void {
    if (changed.has('view')) {
      if (!changed.has('problem')) this.problem = null;
      this._open(changed.get('view'));
    }
    if (this.view.kind !== 'list' || this.scenarios.some((s) => s.id === this._selected)) return;
    // The one that was chosen is gone: the next in its place
    const before = (changed.get('scenarios') as readonly ScenarioItem[] | undefined) ?? [];
    const at = Math.max(0, before.findIndex((s) => s.id === this._selected));
    this._selected = this.scenarios[Math.min(at, this.scenarios.length - 1)]?.id ?? null;
    if (before.length > 0 && this.scenarios.length === 0) this._focusNext ??= '#scenario-add';
  }

  /** Show another view, with the focus where it starts, or where it came from. */
  private _open(from: ScenarioView | undefined): void {
    const { view } = this;
    if (view.kind === 'edit') {
      this._draft = view.draft;
      this._readFields();
      this._focusNext = '#scenario-name';
    } else if (view.kind === 'summary') {
      this._results = view.results;
      this._focusNext = '#scenario-results';
    } else {
      this._selected = view.selected ?? this._selected;
      if (from?.kind === 'edit') this._focusNext = from.draft.id === null ? '#scenario-add' : '#scenario-edit';
      else if (from?.kind === 'summary') this._focusNext = '#scenario-summary';
    }
  }

  protected updated(changed: PropertyValues): void {
    super.updated(changed);
    const next = this._focusNext;
    if (next === null) return;
    this._focusNext = null;
    // The grid focuses it when it opens
    if (changed.has('view') && changed.get('view') === undefined) return;
    this.renderRoot.querySelector<HTMLElement>(next)?.focus();
  }

  private _back(): void {
    this._emit('scenario-back');
  }

  protected _handleKeydown(e: KeyboardEvent): void {
    // Escape goes one step back, not out with what was typed
    if (e.key === 'Escape' && this.view.kind !== 'list') {
      e.stopPropagation();
      e.preventDefault();
      this._back();
    } else super._handleKeydown(e);
  }

  // ─── The list ─────────────────────────────────────────

  private _show(): void {
    if (this._selected !== null && !this.readOnly) this._emit('scenario-show', { id: this._selected });
  }

  private _renderList(): TemplateResult {
    const { scenarios, readOnly } = this;
    const chosen = scenarios.find((s) => s.id === this._selected);
    const fixed = readOnly || this.locked;
    return html`${scenarios.length === 0
        ? html`<p class="hint">${this._t('noScenarios')}</p>`
        : html`<div class="field">
              <label for="scenario-list">${this._t('scenarioList')}</label>
              <select
                id="scenario-list"
                data-initial
                size="${Math.max(2, Math.min(8, scenarios.length))}"
                aria-describedby="scenario-detail"
                @change="${(e: Event) => (this._selected = (e.target as HTMLSelectElement).value)}"
                @dblclick="${this._show}"
                @keydown="${(e: KeyboardEvent) => {
                  if (e.key !== 'Enter') return;
                  e.preventDefault();
                  this._show();
                }}"
              >
                ${scenarios.map(({ id, name }) => html`<option value="${id}" .selected=${id === this._selected}>${name}</option>`)}
              </select>
            </div>
            <div class="detail" id="scenario-detail">
              ${chosen?.comment ? html`<div class="comment">${chosen.comment}</div>` : nothing}
              <div class="hint">${chosen?.effect}</div>
            </div>`}
      ${this._statusLine()}
      <div class="buttons">
        ${chosen
          ? html`<button type="button" id="scenario-show" class="primary" ?disabled=${readOnly} @click="${this._show}">${this._t('scenarioShow')}</button>
              <button type="button" id="scenario-edit" ?disabled=${fixed} @click="${() => this._emit('scenario-open', { id: chosen.id })}">${this._t('scenarioEdit')}</button>
              <button type="button" id="scenario-delete" ?disabled=${fixed} @click="${() => this._emit('scenario-remove', { id: chosen.id })}">${this._t('scenarioDelete')}</button>`
          : nothing}
        <button type="button" id="scenario-add" ?disabled=${fixed} @click="${() => this._emit('scenario-open', { id: null })}">${this._t('scenarioAdd')}</button>
        ${chosen
          ? html`<button type="button" id="scenario-summary" ?disabled=${readOnly} @click="${() => this._emit('scenario-summary', {})}">${this._t('scenarioSummarize')}</button>`
          : nothing}
        <button type="button" class="apart" @click="${this._close}">${this._t('close')}</button>
      </div>`;
  }

  // ─── The editor ───────────────────────────────────────

  private _set(changes: Partial<ScenarioDraft>): void {
    this._draft = { ...this._draft, ...changes };
  }

  private _fieldsNow(): ScenarioField[] | string {
    return this.tools?.fields(this._draft.cells, this._draft.id) ?? [];
  }

  /** The fields for the cells named; those already filled in keep what was typed. False when the text is wrong. */
  private _readFields(): boolean {
    const fields = this._fieldsNow();
    if (typeof fields === 'string') {
      this.problem = { field: 'scenario-cells', text: fields };
      return false;
    }
    this._fields = fields;
    return true;
  }

  protected readonly _readsLate = true;

  protected _follow(move: MoveText): void {
    if (this.view.kind === 'summary') this._results = move(this._results, 'cells');
    if (this.view.kind !== 'edit') return;
    const { cells, values } = this._draft;
    // What was typed goes with the cell it is for
    const kept = Object.entries(values).map(([ref, text]) => [move(ref, 'cells'), move(text, 'text')]);
    this._set({ cells: move(cells, 'cells'), values: Object.fromEntries(kept) });
    const fields = this._fieldsNow();
    // Cells that are still being typed are not wrong yet: the fields there are stay those of the cells they were for
    if (typeof fields !== 'string') this._fields = fields;
    else {
      this._fields = this._fields.map(({ ref, label, value }) => {
        const now = move(ref, 'cells');
        return { ref: now, label: label.replace(ref, () => now), value };
      });
    }
  }

  private _value({ ref, value }: ScenarioField): string {
    const { values } = this._draft;
    return Object.prototype.hasOwnProperty.call(values, ref) ? values[ref] : value;
  }

  private _save(e: Event): void {
    e.preventDefault();
    // Enter in the field of the cells comes before its change event
    if (!this._readFields()) return;
    this._emit<ScenarioDraft>('scenario-save', { ...this._draft, values: Object.fromEntries(this._fields.map((f) => [f.ref, this._value(f)])) });
  }

  private _renderEditor(): TemplateResult {
    const { _draft: draft } = this;
    return html`<form novalidate @submit="${this._save}">
      ${this._textField('scenario-name', this._t('scenarioName'), draft.name, (name) => this._set({ name }))}
      ${this._textField(
        'scenario-cells',
        this._t('scenarioChanging'),
        draft.cells,
        (cells) => {
          this._set({ cells });
          this._readFields();
        },
        { hint: this._t('scenarioChangingHint', { max: MAX_SCENARIO_CELLS }), when: 'change' }
      )}
      ${this._fields.length > 0
        ? html`<fieldset aria-describedby="scenario-values-hint">
            <legend>${this._t('scenarioValues')}</legend>
            <span class="hint" id="scenario-values-hint">${this._t('scenarioValuesHint')}</span>
            <div class="values">
              ${this._fields.map((field) =>
                this._textField(`scenario-value-${field.ref}`, field.label, this._value(field), (text) => this._set({ values: { ...this._draft.values, [field.ref]: text } }))
              )}
            </div>
          </fieldset>`
        : nothing}
      ${this._textField('scenario-comment', this._t('scenarioComment'), draft.comment, (comment) => this._set({ comment }), { lines: 2 })} ${this._statusLine()}
      <div class="buttons">
        <button type="submit" class="primary">${this._t('scenarioSave')}</button>
        <button type="button" @click="${this._back}">${this._t('back')}</button>
      </div>
    </form>`;
  }

  // ─── The summary ──────────────────────────────────────

  private _summarize(e: Event): void {
    e.preventDefault();
    this._emit('scenario-summary', { results: this._results });
  }

  private _renderSummary(): TemplateResult {
    return html`<form novalidate @submit="${this._summarize}">
      ${this._textField('scenario-results', this._t('summaryResults'), this._results, (results) => (this._results = results), { hint: this._t('summaryResultsHint') })}
      ${this._statusLine()}
      <div class="buttons">
        <button type="submit" class="primary">${this._t('summaryCreate')}</button>
        <button type="button" @click="${this._back}">${this._t('back')}</button>
      </div>
    </form>`;
  }

  protected render(): TemplateResult {
    const { view } = this;
    if (view.kind === 'edit') {
      const { id, name } = view.draft;
      return this._dialog(id === null ? this._t('scenarioAddTitle') : this._t('scenarioEditTitle', { name }), this._renderEditor());
    }
    if (view.kind === 'summary') return this._dialog(this._t('summaryTitle'), this._renderSummary());
    return this._dialog(this._t('scenariosTitle', { sheet: this.sheet }), this._renderList());
  }
}

if (!customElements.get('y11n-scenario-dialog')) customElements.define('y11n-scenario-dialog', Y11nScenarioDialog);

declare global {
  interface HTMLElementTagNameMap {
    'y11n-scenario-dialog': Y11nScenarioDialog;
  }
}
