/** The list of a cell whose validation rule offers one. */
import { html, nothing } from 'lit';
import { keyed } from 'lit/directives/keyed.js';
import { trapTab } from '../../components/modal.js';
import { inlineStyle } from '../../directives/inline-style.js';
import { coordToRef, parseKey } from '../../types.js';
import type { Choice, Choices } from '../objects-host.js';
import { type PartHost, Popup } from './host.js';

export interface ChoiceHost extends PartHost {
  /** Changes when rows or columns are inserted or deleted */
  readonly structureRevision: number;
  /** Whether a cell can be given one of the rule's choices now: it is still the active cell, has the rule and can be written */
  canChoose(key: string, rule: object): boolean;
  /** What is stored in a cell */
  storedValue(key: string): string | undefined;
  choose(key: string, choice: Choice): void;
  /** Focus the active cell, unless it is being edited or the focus is outside the grid */
  releaseFocus(): void;
}

interface ChoiceState {
  key: string;
  rule: object;
  choices: readonly Choice[];
  revision: number;
}

export class ChoicePicker extends Popup<ChoiceState, ChoiceHost> {
  constructor(host: ChoiceHost) {
    super(host, '.ls-choice-picker');
  }

  /** Returns false when there is nothing to choose from. */
  open(key: string, { rule, list }: Choices): boolean {
    const choices = list();
    if (choices.length === 0) return false;
    this._host.announce('');
    this._show({ key, rule, choices, revision: this._host.structureRevision });
    void this._focus('#validation-choices');
    return true;
  }

  /** A host can replace rules, protect a sheet or move the selection while it is open: then it has to close. */
  get isCurrent(): boolean {
    const { state } = this;
    return !!state && state.revision === this._host.structureRevision && this._host.canChoose(state.key, state.rule);
  }

  protected _giveFocusBack(): void {
    this._host.releaseFocus();
  }

  private readonly _apply = (): void => {
    const { state } = this;
    if (!state) return;
    const label = this._element<HTMLSelectElement>('#validation-choices')?.value;
    const choice = label && this.isCurrent && state.choices.find((c) => c.label === label);
    this.close(true);
    if (choice) this._host.choose(state.key, choice);
  };

  private readonly _handleKeydown = (e: KeyboardEvent): void => {
    e.stopPropagation();
    if (e.key === 'Escape') {
      e.preventDefault();
      this.close(true);
    } else if (e.key === 'Enter' && e.target instanceof HTMLSelectElement) {
      e.preventDefault();
      this._apply();
    } else trapTab(e, e.currentTarget as HTMLElement);
  };

  render(): unknown {
    const { state } = this;
    if (!state) return nothing;
    const { key, choices } = state;
    const { t } = this._host;
    const cell = parseKey(key);
    const raw = this._host.storedValue(key);
    const selected = Math.max(0, choices.findIndex(({ rawValue }) => rawValue === raw));
    return keyed(state, html`
      <div
        class="ls-choice-picker"
        role="dialog"
        aria-modal="true"
        aria-labelledby="validation-title"
        style=${inlineStyle(this._host.popupStyle(cell))}
        @keydown=${this._handleKeydown}
      >
        <label id="validation-title" for="validation-choices">${t('validationTitle', { ref: coordToRef(cell) })}</label>
        <select id="validation-choices" size=${Math.max(2, Math.min(8, choices.length))} @dblclick=${this._apply}>
          ${choices.map(({ label }, i) => html`<option value=${label} .selected=${selected === i}>${label}</option>`)}
        </select>
        <div class="ls-filter-row ls-filter-buttons">
          <button type="button" class="ls-filter-ok" @click=${this._apply}>${t('ok')}</button>
          <button type="button" class="ls-filter-action" @click=${() => this.close(true)}>${t('cancel')}</button>
        </div>
      </div>
    `);
  }
}
