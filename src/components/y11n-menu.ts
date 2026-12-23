import { LitElement, css, html, nothing } from 'lit';
import { property, state } from 'lit/decorators.js';

export interface MenuItem {
  id: string;
  label: string;
  /** For a choice that is on or off */
  checked?: boolean;
  disabled?: boolean;
  /** Set apart from the item before it */
  separate?: boolean;
}

/**
 * `<y11n-menu>` -- A menu of commands (the ARIA menu pattern): arrows, Home
 * and End move, a letter goes to the next item that starts with it, Enter
 * and Space choose, Escape and Tab close.
 *
 * @fires menu-select - An item was chosen (`detail.id`)
 * @fires dialog-close - It was dismissed
 */
export class Y11nMenu extends LitElement {
  @property({ type: String }) label = '';
  @property({ attribute: false }) items: readonly MenuItem[] = [];
  @state() private _current = 0;

  static styles = css`
    :host {
      position: absolute;
      z-index: 20;
      box-sizing: border-box;
      min-width: 160px;
      max-width: min(320px, calc(100% - 8px));
      max-height: calc(100% - 8px);
      overflow: auto;
      padding: 4px 0;
      background: var(--ls-filter-menu-bg, #fff);
      color: var(--ls-text-color, #333);
      border: 1px solid var(--ls-dialog-control-border, currentColor);
      border-radius: 4px;
      box-shadow: var(--ls-editor-shadow, 0 2px 6px rgba(0, 0, 0, 0.2));
      font-family: var(--ls-font-family, system-ui, -apple-system, sans-serif);
      font-size: 13px;
    }

    .item {
      display: flex;
      align-items: center;
      gap: 6px;
      min-height: 28px;
      padding: 2px 14px 2px 8px;
      cursor: pointer;
      outline: none;
    }

    .item[aria-disabled='true'] {
      opacity: 0.55;
      cursor: default;
    }

    .item:focus {
      background: var(--ls-header-bg, #f3f3f3);
      outline: var(--ls-focus-ring, 2px solid #1a73e8);
      outline-offset: -2px;
    }

    .mark {
      flex: 0 0 14px;
      text-align: center;
    }

    .separator {
      margin: 4px 0;
      border-top: 1px solid var(--ls-border-color, #e0e0e0);
    }

    @media (forced-colors: active) {
      .item:focus {
        outline-color: Highlight;
      }

      .item[aria-disabled='true'] {
        color: GrayText;
        opacity: 1;
      }
    }
  `;

  focusInitial(): void {
    this._go(0);
  }

  private _go(index: number): void {
    const n = this.items.length;
    if (n === 0) return;
    this._current = (index + n) % n;
    void this.updateComplete.then(() => this.renderRoot.querySelectorAll<HTMLElement>('.item')[this._current]?.focus());
  }

  private _close(): void {
    this.dispatchEvent(new CustomEvent('dialog-close', { bubbles: true, composed: true }));
  }

  private _choose(item: MenuItem | undefined): void {
    if (!item || item.disabled) return;
    this.dispatchEvent(new CustomEvent<{ id: string }>('menu-select', { detail: { id: item.id }, bubbles: true, composed: true }));
  }

  private _handleKeydown(e: KeyboardEvent): void {
    e.stopPropagation();
    if (e.ctrlKey || e.metaKey || e.altKey) return;
    switch (e.key) {
      case 'ArrowDown':
        this._go(this._current + 1);
        break;
      case 'ArrowUp':
        this._go(this._current - 1);
        break;
      case 'Home':
        this._go(0);
        break;
      case 'End':
        this._go(this.items.length - 1);
        break;
      case 'Enter':
      case ' ':
        this._choose(this.items[this._current]);
        break;
      case 'Escape':
      case 'Tab':
        this._close();
        break;
      default: {
        if ([...e.key].length !== 1) return;
        const key = e.key.toLocaleLowerCase();
        const after = [...this.items.keys()].map((i) => (this._current + 1 + i) % this.items.length);
        const next = after.find((i) => this.items[i].label.toLocaleLowerCase().startsWith(key));
        if (next !== undefined) this._go(next);
      }
    }
    e.preventDefault();
  }

  protected render() {
    return html`<div role="menu" aria-label="${this.label}" @keydown="${this._handleKeydown}">
      ${this.items.map(
        (item, i) => html`${item.separate && i > 0 ? html`<div class="separator" role="separator"></div>` : nothing}
          <div
            class="item"
            role="${item.checked === undefined ? 'menuitem' : 'menuitemcheckbox'}"
            aria-checked="${item.checked === undefined ? nothing : String(item.checked)}"
            aria-disabled="${item.disabled ? 'true' : nothing}"
            tabindex="${i === this._current ? 0 : -1}"
            data-id="${item.id}"
            @click="${() => this._choose(item)}"
            @pointermove="${() => {
              if (this._current !== i) this._go(i);
            }}"
          ><span class="mark" aria-hidden="true">${item.checked ? '✓' : ''}</span>${item.label}</div>`
      )}
    </div>`;
  }
}

if (!customElements.get('y11n-menu')) customElements.define('y11n-menu', Y11nMenu);

declare global {
  interface HTMLElementTagNameMap {
    'y11n-menu': Y11nMenu;
  }
}
