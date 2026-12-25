import { LitElement, css, html, nothing } from 'lit';
import type { PropertyValues } from 'lit';
import { property, state } from 'lit/decorators.js';
import { DEFAULT_LOCALIZATION, type Localization } from '../i18n/messages.js';

export interface MenuItem {
  id: string;
  label: string;
  /** Said and shown small under the label, e.g. why it is disabled */
  description?: string;
  /** For a choice that is on or off */
  checked?: boolean;
  disabled?: boolean;
  /** Set apart from the item before it */
  separate?: boolean;
}

const SEPARATOR = html`<div class="separator" role="separator"></div>`;

/** Items set apart from others, under a heading when they have a label. */
export interface MenuSection {
  label?: string;
  items: readonly MenuItem[];
}

/**
 * `<y11n-menu>` -- A menu of commands (the ARIA menu pattern): arrows, Home
 * and End move, a letter goes to the next item that starts with it, Enter
 * and Space choose, Escape and Tab close. Disabled items can be reached, so
 * that their description is found. It moves to where it is all in view.
 *
 * @fires menu-select - An item was chosen (`detail.id`)
 * @fires dialog-close - It was dismissed
 */
export class Y11nMenu extends LitElement {
  /** Language of the labels, whose letters lead to them */
  @property({ attribute: false }) l10n: Localization = DEFAULT_LOCALIZATION;
  @property({ type: String }) label = '';
  @property({ attribute: false }) sections: readonly MenuSection[] = [];
  @state() private _current = 0;

  private get _items(): MenuItem[] {
    return this.sections.flatMap((section) => section.items);
  }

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
      cursor: default;
    }

    .item[aria-disabled='true'] .label,
    .item[aria-disabled='true'] > .mark {
      opacity: 0.55;
    }

    .label {
      min-width: 0;
      overflow-wrap: anywhere;
    }

    /* Of several items, before the first of its section */
    .description.shared {
      padding-top: 4px;
    }

    /* Beside the item, not in it: the item's name is all of its text */
    .description {
      padding: 0 14px 4px 28px;
      font-size: 12px;
      overflow-wrap: anywhere;
    }

    .heading {
      padding: 4px 14px 2px 28px;
      font-size: 12px;
      font-weight: 600;
      overflow-wrap: anywhere;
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

      .item[aria-disabled='true'] .label,
      .item[aria-disabled='true'] > .mark {
        color: GrayText;
        opacity: 1;
      }
    }
  `;

  constructor() {
    super();
    // The browser's own menu has no place over this one
    this.addEventListener('contextmenu', (e) => e.preventDefault());
  }

  protected updated(changed: PropertyValues<this>): void {
    if (!changed.has('sections') && !changed.has('label')) return;
    const area = this.offsetParent;
    if (!area) return;
    // Beside where it was asked for when it would end outside; its place is an inline style of its owner
    const over = (end: number, room: number) => Math.min(0, room - end - 4);
    const x = Math.max(4 - this.offsetLeft, over(this.offsetLeft + this.offsetWidth, area.clientWidth));
    const y = Math.max(4 - this.offsetTop, over(this.offsetTop + this.offsetHeight, area.clientHeight));
    this.style.transform = x < 0 || y < 0 ? `translate(${Math.min(0, x)}px, ${Math.min(0, y)}px)` : '';
  }

  focusInitial(): void {
    this._go(0);
  }

  private _go(index: number): void {
    const n = this._items.length;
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
        this._go(this._items.length - 1);
        break;
      case 'Enter':
      case ' ':
        this._choose(this._items[this._current]);
        break;
      case 'Escape':
      case 'Tab':
        this._close();
        break;
      default: {
        if ([...e.key].length !== 1) return;
        const { tag } = this.l10n;
        const key = e.key.toLocaleLowerCase(tag);
        const after = [...this._items.keys()].map((i) => (this._current + 1 + i) % this._items.length);
        const next = after.find((i) => this._items[i].label.toLocaleLowerCase(tag).startsWith(key));
        if (next !== undefined) this._go(next);
      }
    }
    e.preventDefault();
  }

  protected render() {
    let i = 0;
    const { sections } = this;
    return html`<div role="menu" aria-label="${this.label}" @keydown="${this._handleKeydown}">
      ${sections.map(({ label, items }, n) => {
        // What several items have in common, such as why they are disabled, is shown once
        const shared = [...new Set(items.map((item) => item.description ?? ''))].filter((text) => text && items.filter((item) => item.description === text).length > 1);
        const notes = shared.map((text, k) => html`<div class="description shared" id="shared-${n}-${k}" aria-hidden="true">${text}</div>`);
        const list = items.map((item, k) => {
          const note = shared.indexOf(item.description ?? '');
          return html`${item.separate && k > 0 ? SEPARATOR : nothing}${this._renderItem(item, i++, note < 0 ? undefined : `shared-${n}-${note}`)}`;
        });
        const content = [...notes, ...list];
        return html`${n > 0 ? SEPARATOR : nothing}
          ${label ? html`<div role="group" aria-label="${label}"><div class="heading" aria-hidden="true">${label}</div>${content}</div>` : content}`;
      })}
    </div>`;
  }

  private _renderItem(item: MenuItem, i: number, shared?: string) {
    return html`<div
      class="item"
      role="${item.checked === undefined ? 'menuitem' : 'menuitemcheckbox'}"
      aria-checked="${item.checked === undefined ? nothing : String(item.checked)}"
      aria-disabled="${item.disabled ? 'true' : nothing}"
      aria-labelledby="item-${i}"
      aria-describedby="${shared ?? (item.description ? `description-${i}` : nothing)}"
      tabindex="${i === this._current ? 0 : -1}"
      data-id="${item.id}"
      @click="${() => this._choose(item)}"
      @pointermove="${() => {
        if (this._current !== i) this._go(i);
      }}"
    ><span class="mark" aria-hidden="true">${item.checked ? '✓' : ''}</span><span class="label" id="item-${i}">${item.label}</span></div>
      ${item.description && !shared ? html`<div class="description" id="description-${i}" aria-hidden="true">${item.description}</div>` : nothing}`;
  }
}

if (!customElements.get('y11n-menu')) customElements.define('y11n-menu', Y11nMenu);

declare global {
  interface HTMLElementTagNameMap {
    'y11n-menu': Y11nMenu;
  }
}
