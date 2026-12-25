/**
 * What the grid's dialogs have in common: they keep Tab inside, close on
 * Escape, keep their keys from the grid and say outcomes in a status region.
 */
import { LitElement, css, html, nothing } from 'lit';
import type { CSSResultGroup, PropertyValues, TemplateResult } from 'lit';
import { property, state } from 'lit/decorators.js';
import { DEFAULT_LOCALIZATION, type Localization } from '../i18n/messages.js';
import { type Follows, type MoveText, followTyped } from './follow.js';

const FOCUSABLE = 'button:not(:disabled), input:not(:disabled), select:not(:disabled), textarea:not(:disabled), a[href], [tabindex="0"]';

/** Keep Tab and Shift+Tab inside a dialog, going round at its ends. */
export function trapTab(e: KeyboardEvent, root: ShadowRoot | HTMLElement, selector = FOCUSABLE): void {
  if (e.key !== 'Tab') return;
  // Only one radio button of a group is a Tab stop
  const stops = [...root.querySelectorAll<HTMLElement>(selector)].filter((el) => {
    if (el instanceof HTMLInputElement && el.type === 'radio' && !el.checked) {
      return !root.querySelector(`input[type="radio"][name="${el.name}"]:checked`);
    }
    return el.tabIndex >= 0 && el.closest('[hidden]') === null;
  });
  const first = stops[0];
  const last = stops[stops.length - 1];
  const current = (root.getRootNode() as ShadowRoot).activeElement;
  if (e.shiftKey ? current === first || current === null : current === last || current === null) {
    e.preventDefault();
    (e.shiftKey ? last : first)?.focus();
  }
}

/** Scroll until what is used with the keyboard can be seen whole, in the dialog and in the window. */
export function bringIntoView(focused: EventTarget | null | undefined): void {
  if (focused instanceof HTMLElement && focused.matches(':focus-visible')) focused.scrollIntoView?.({ block: 'nearest', inline: 'nearest' });
}

/** For `focusin`: browsers bring in only the line of a text field the caret is in. */
export const showWhole = (e: FocusEvent): void => bringIntoView(e.composedPath()[0]);

/** Whether what had the focus (`before` it was drawn again) can't have it any more: it is gone, or disabled. */
export function lostControl(before: Element | null | undefined): boolean {
  return !!before && (!before.isConnected || before.matches(':disabled'));
}

/** Why a dialog's changes were not made, with the id of the field to correct when there is one. A new object for each attempt. */
export interface FormProblem {
  text: string;
  field?: string;
}

/** A modal dialog over the grid. Holds no document state: it is given what to show and fires what was chosen. */
export abstract class ModalDialog extends LitElement implements Follows {
  /** Language of the dialog */
  @property({ attribute: false }) l10n: Localization = DEFAULT_LOCALIZATION;
  /** It can be looked at, not used */
  @property({ type: Boolean }) readOnly = false;
  /** Outcome of the last change or what is wrong with it, set by the grid */
  @property({ type: String }) status = '';
  /** What is wrong with what was saved last: shown at its field, which gets the focus */
  @property({ attribute: false }) problem: FormProblem | null = null;
  /** The problem again, for a screen reader that has said it already */
  @state() private _repeated = '';

  static styles: CSSResultGroup = css`
    :host {
      position: absolute;
      top: 8px;
      left: 50%;
      transform: translateX(-50%);
      z-index: 20;
      display: flex;
      flex-direction: column;
      box-sizing: border-box;
      width: min(var(--_dialog-width, 480px), calc(100% - 16px));
      max-height: calc(100% - 16px);
      overflow: hidden;
      background: var(--ls-filter-menu-bg, #fff);
      color: var(--ls-text-color, #333);
      border: 1px solid var(--ls-border-color, #e0e0e0);
      border-radius: 4px;
      box-shadow: var(--ls-editor-shadow, 0 2px 6px rgba(0, 0, 0, 0.2));
      font-family: var(--ls-font-family, system-ui, -apple-system, sans-serif);
      font-size: 13px;
    }

    *,
    *::before,
    *::after {
      box-sizing: border-box;
    }

    .dialog {
      display: flex;
      flex-direction: column;
      gap: 10px;
      min-height: 0;
      padding: 12px;
      overflow: auto;
    }

    /* It scrolls: a part with less room than it needs is drawn over the next one */
    .dialog > *,
    form > * {
      flex-shrink: 0;
    }

    h2 {
      margin: 0;
      font-size: 15px;
      overflow-wrap: anywhere;
    }

    h3 {
      margin: 0;
      font-size: 13px;
    }

    form {
      display: contents;
    }

    fieldset {
      display: flex;
      flex-direction: column;
      gap: 6px;
      min-width: 0;
      margin: 0;
      padding: 8px 10px;
      border: 1px solid var(--ls-border-color, #e0e0e0);
      border-radius: 4px;
    }

    legend {
      padding: 0 4px;
      font-weight: 600;
    }

    .field {
      display: flex;
      flex-direction: column;
      gap: 4px;
    }

    .field > label {
      font-weight: 600;
    }

    .check,
    .radio {
      display: flex;
      align-items: center;
      gap: 6px;
      min-height: 24px;
    }

    .row {
      display: flex;
      flex-wrap: wrap;
      gap: 6px 14px;
      align-items: center;
    }

    input:not([type='checkbox']):not([type='radio']):not([type='color']),
    select,
    textarea {
      width: 100%;
      min-height: 28px;
      padding: 2px 6px;
      border: 1px solid var(--ls-dialog-control-border, currentColor);
      border-radius: 3px;
      background: var(--ls-editor-bg, #fff);
      color: inherit;
      font: inherit;
    }

    input[type='checkbox'],
    input[type='radio'] {
      flex: 0 0 auto;
      width: 16px;
      height: 16px;
      margin: 0;
    }

    input[aria-invalid='true'],
    textarea[aria-invalid='true'] {
      border-color: var(--ls-validation-border, #d93025);
    }

    .hint {
      color: color-mix(in srgb, currentColor 80%, var(--ls-filter-menu-bg, #fff));
      font-size: 12px;
    }

    .buttons {
      display: flex;
      flex-wrap: wrap;
      gap: 8px;
    }

    .buttons .apart {
      margin-left: auto;
    }

    button {
      min-width: 24px;
      min-height: 28px;
      padding: 2px 10px;
      border: 1px solid var(--ls-dialog-control-border, currentColor);
      border-radius: 3px;
      background: var(--ls-editor-bg, #fff);
      color: inherit;
      font: inherit;
      cursor: pointer;
    }

    button:disabled,
    button[aria-disabled='true'] {
      opacity: 0.5;
      cursor: default;
    }

    button.primary {
      border-width: 2px;
      font-weight: 600;
    }

    button:focus-visible,
    input:focus-visible,
    select:focus-visible,
    textarea:focus-visible,
    [tabindex]:focus-visible {
      outline: var(--ls-focus-ring, 2px solid #1a73e8);
      outline-offset: 1px;
    }

    .status:not(:empty) {
      padding: 6px 8px;
      border-left: 3px solid currentColor;
      background: var(--ls-header-bg, #f3f3f3);
      overflow-wrap: anywhere;
    }

    .sr-only {
      position: absolute;
      width: 1px;
      height: 1px;
      margin: -1px;
      padding: 0;
      overflow: hidden;
      clip: rect(0, 0, 0, 0);
      border: 0;
      white-space: nowrap;
    }

    @media (forced-colors: active) {
      :host {
        border-color: CanvasText;
      }

      button:focus-visible,
      input:focus-visible,
      select:focus-visible,
      textarea:focus-visible,
      [tabindex]:focus-visible {
        outline-color: Highlight;
      }

      input[aria-invalid='true'],
      textarea[aria-invalid='true'] {
        border-width: 2px;
      }
    }
  `;

  /** Focus the control a keyboard user should start on. */
  focusInitial(): void {
    const first = this.renderRoot.querySelector<HTMLElement>('[data-initial]:not(:disabled), input:not(:disabled), select:not(:disabled), button:not(:disabled)');
    // Tab stops at the button of a radio group that is on
    const on = first instanceof HTMLInputElement && first.type === 'radio' && this.renderRoot.querySelector<HTMLElement>(`input[type="radio"][name="${first.name}"]:checked`);
    (on || first)?.focus();
  }

  /** What has the focus while it is drawn again */
  private _focused: Element | null | undefined;

  protected update(changed: PropertyValues): void {
    this._focused = this.shadowRoot?.activeElement;
    super.update(changed);
  }

  protected updated(changed: PropertyValues): void {
    if (changed.has('readOnly') && lostControl(this._focused)) this.focusInitial();
    if (!changed.has('problem')) return;
    this._repeated = '';
    const { problem } = this;
    if (!problem) return;
    const field = problem.field ? this.renderRoot.querySelector<HTMLElement>(`#${problem.field}`) : null;
    const focused = this.shadowRoot?.activeElement === field;
    field?.focus();
    // Going to a field reads its error; nothing is read when the focus is there already, or for a text that didn't change
    const before = changed.get('problem') as FormProblem | null | undefined;
    if (field ? focused || !field.matches('input, select, textarea') : before?.text === problem.text) {
      setTimeout(() => {
        if (this.problem === problem) this._repeated = problem.text;
      }, 100);
    }
  }

  /** Rows, columns or a sheet's name changed while it is open. */
  follow(move: MoveText): void {
    followTyped(this.shadowRoot!, () => this.updateComplete, () => this._follow(move), this._readsLate);
  }

  /** Whether fields with references are read when they are left */
  protected readonly _readsLate: boolean = false;

  /** Rewrite the references in what was typed, also in fields that are not shown now. */
  protected _follow(_move: MoveText): void {}

  /** What is wrong with a field. */
  protected _fault(id: string): string | undefined {
    return this.problem?.field === id ? this.problem.text : undefined;
  }

  /** The outcome of the last change, or a problem no field has. */
  protected _statusLine(text = this.status): TemplateResult {
    return html`<div class="status" role="status">${this.problem && !this.problem.field ? this.problem.text : text}</div>
      <div class="sr-only" role="status">${this._repeated}</div>`;
  }

  /** A text field with its label, a hint, and what is wrong with what is in it. */
  protected _textField(
    id: string,
    label: string,
    value: string,
    set: (value: string) => void,
    { hint, error = this._fault(id), number, lines, list, when = 'input' }: { hint?: string; error?: string; number?: boolean; lines?: number; list?: readonly string[]; when?: 'input' | 'change' } = {}
  ): TemplateResult {
    const described = [error && `${id}-error`, hint && `${id}-hint`].filter(Boolean).join(' ') || nothing;
    const read = (on: string) => (e: Event) => {
      if (this.problem?.field === id) this.problem = null;
      if (on === when) set((e.target as HTMLInputElement).value);
    };
    return html`<div class="field">
      <label for="${id}">${label}</label>
      ${lines
        ? html`<textarea id="${id}" rows="${lines}" aria-invalid="${error ? 'true' : 'false'}" aria-describedby="${described}" ?readonly=${this.readOnly} .value="${value}" @input="${read('input')}" @change="${read('change')}"></textarea>`
        : html`<input
            id="${id}"
            type="text"
            inputmode="${number ? 'decimal' : nothing}"
            list="${list ? `${id}-list` : nothing}"
            autocomplete="off"
            autocapitalize="off"
            spellcheck="false"
            aria-invalid="${error ? 'true' : 'false'}"
            aria-describedby="${described}"
            ?readonly=${this.readOnly}
            .value="${value}"
            @input="${read('input')}"
            @change="${read('change')}"
          />`}
      ${list ? html`<datalist id="${id}-list">${list.map((text) => html`<option value="${text}"></option>`)}</datalist>` : nothing}
      ${error ? html`<span id="${id}-error" class="status">${error}</span>` : nothing}
      ${hint ? html`<span class="hint" id="${id}-hint">${hint}</span>` : nothing}
    </div>`;
  }

  /** A select with its label, which can be for screen readers only. */
  protected _selectField<T extends string>(id: string, label: string, options: ReadonlyArray<readonly [T, string]>, value: T, change: (value: T) => void, hidden = false): TemplateResult {
    return html`<div class="field">
      <label for="${id}" class="${hidden ? 'sr-only' : ''}">${label}</label>
      <select id="${id}" ?disabled=${this.readOnly} @change="${(e: Event) => change((e.target as HTMLSelectElement).value as T)}">
        ${options.map(([key, text]) => html`<option value="${key}" ?selected=${key === value} .selected=${key === value}>${text}</option>`)}
      </select>
    </div>`;
  }

  protected _checkField(id: string, label: string, checked: boolean, change: (on: boolean) => void, hint?: string): TemplateResult {
    const field = html`<label class="check"
      ><input type="checkbox" id="${id}" aria-describedby="${hint ? `${id}-hint` : nothing}" .checked=${checked} ?disabled=${this.readOnly} @change="${(e: Event) => change((e.target as HTMLInputElement).checked)}" />${label}</label
    >`;
    return hint ? html`<div>${field}<span class="hint" id="${id}-hint">${hint}</span></div>` : field;
  }

  protected _emit<T>(name: string, detail?: T): void {
    this.dispatchEvent(new CustomEvent<T>(name, { detail, bubbles: true, composed: true }));
  }

  protected _close(): void {
    this._emit('dialog-close');
  }

  protected _handleKeydown(e: KeyboardEvent): void {
    // Keys typed in the dialog are not grid shortcuts
    e.stopPropagation();
    if (e.key === 'Escape') {
      e.preventDefault();
      this._close();
    } else trapTab(e, this.renderRoot as ShadowRoot);
  }

  /** The dialog around its content; `title` is its heading and its name. */
  protected _dialog(title: string, content: unknown, { role = 'dialog', describedBy }: { role?: 'dialog' | 'alertdialog'; describedBy?: string } = {}): TemplateResult {
    return html`
      <div
        class="dialog"
        role="${role}"
        aria-modal="true"
        aria-labelledby="dialog-title"
        aria-describedby="${describedBy ?? nothing}"
        lang="${this.l10n.explicit ? this.l10n.tag : nothing}"
        @keydown="${this._handleKeydown}"
        @focusin="${showWhole}"
      >
        <h2 id="dialog-title">${title}</h2>
        ${content}
      </div>
    `;
  }
}
