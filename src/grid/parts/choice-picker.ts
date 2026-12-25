/** The list of a cell whose validation rule offers one. */
import { html, nothing } from 'lit';
import { keyed } from 'lit/directives/keyed.js';
import { trapTab } from '../../components/modal.js';
import { inlineStyle } from '../../directives/inline-style.js';
import { cellKey, coordToRef, parseKey } from '../../types.js';
import type { Choice, Choices } from '../objects-host.js';
import { type PartHost, Popup } from './host.js';

export interface ChoiceHost extends PartHost {
  /** The rule that gives a cell its choices */
  choiceRule(key: string): object | undefined;
  /** Whether a cell can be given one of the rule's choices now: it is still the active cell, has the rule and can be written */
  canChoose(key: string, rule: object): boolean;
  /** What is stored in a cell */
  storedValue(key: string): string | undefined;
  choose(key: string, choice: Choice): void;
  /** Focus the active cell, unless it is being edited or the focus is outside the grid */
  releaseFocus(): void;
}

interface ChoiceState {
  rule: object;
  choices: readonly Choice[];
  /** The one that was in the cell when it was opened: what others write there meanwhile changes nothing about what the user picks */
  selected: number;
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
    const cell = parseKey(key);
    const raw = this._host.storedValue(key);
    const selected = Math.max(0, choices.findIndex(({ rawValue }) => rawValue === raw));
    this._show({ rule, choices, selected }, { start: cell, end: cell });
    void this._focus('#validation-choices');
    return true;
  }

  /** The cell it is open for, where it is now. */
  get key(): string | undefined {
    const cell = this.about?.cell;
    return cell && cellKey(cell.row, cell.col);
  }

  /** Rows or columns moved, and its rule with them. */
  followed(): void {
    const rule = this.isOpen && !this.about!.gone && this._host.choiceRule(this.key!);
    if (rule) this._update({ ...this.state!, rule });
  }

  /** A host can replace rules, protect a sheet or move the selection while it is open: then it has to close. */
  get isCurrent(): boolean {
    const { state, key } = this;
    return !!state && this._host.canChoose(key!, state.rule);
  }

  protected _giveFocusBack(): void {
    this._host.releaseFocus();
  }

  private readonly _apply = (): void => {
    const { state, key } = this;
    if (!state) return;
    const label = this._element<HTMLSelectElement>('#validation-choices')?.value;
    const choice = label && this.isCurrent && state.choices.find((c) => c.label === label);
    this.close(true);
    if (choice) this._host.choose(key!, choice);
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
    const { choices, selected } = state;
    const { t } = this._host;
    const { cell } = this.about!;
    // A new element for every opening, the same one while it follows its cell
    return keyed(this.about, html`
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
