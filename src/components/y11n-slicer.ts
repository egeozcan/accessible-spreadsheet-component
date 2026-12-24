import { LitElement, css, html, nothing, svg } from 'lit';
import type { PropertyValues, TemplateResult } from 'lit';
import { property, state } from 'lit/decorators.js';
import { repeat } from 'lit/directives/repeat.js';
import { inlineStyle } from '../directives/inline-style.js';
import { DEFAULT_LOCALIZATION, type Localization, type MessageParams } from '../i18n/messages.js';
import type { SlicersStrings } from '../i18n/ns/slicers.js';
import type { SlicerItem } from '../slicers/source.js';

/** What the user chose: a value, alone or (`toggle`) beside the others; without a key, all of them. */
export interface SlicerSelectDetail {
  key: string | null;
  toggle: boolean;
}

type Action = 'settings' | 'move' | 'size' | 'delete';

const ICONS = {
  all: svg`<path d="M2 4.5l1.5 1.5L6 3M2 11.5L3.5 13 6 10M8.5 4.5H14M8.5 11.5H14"/>`,
  several: svg`<rect x="2" y="2" width="8.5" height="8.5" rx="1"/><path d="M13.5 5.5v8h-8M4 6.25l1.5 1.5 3-3"/>`,
  settings: svg`<path d="M3 13l.7-3L11 2.7l2.3 2.3L6 12.3zM9.5 4.2l2.3 2.3"/>`,
  move: svg`<path d="M8 2v12M2 8h12M6 4l2-2 2 2M6 12l2 2 2-2M4 6L2 8l2 2M12 6l2 2-2 2"/>`,
  size: svg`<path d="M3 3l10 10M3 7V3h4M13 9v4H9"/>`,
  delete: svg`<path d="M3 4.5h10M6 4.5V3h4v1.5M4.5 4.5l.5 9h6l.5-9M7 7v4M9 7v4"/>`,
};

/** From how many values on there is a search field. */
const SEARCH_FROM = 20;
/** Rows drawn beyond those in view. */
const BUFFER = 5;
const ITEM_HEIGHT = 28;
/** How long typed letters belong together, in ms. */
const TYPING = 800;

/**
 * `<y11n-slicer>` -- The values of a column to choose from, as a list whose
 * choice filters a table or pivot table. It holds no filter: the grid passes
 * in the values and which are selected, and applies what is chosen.
 *
 * @fires slicer-select - A value, or all of them, were chosen (`SlicerSelectDetail`)
 * @fires slicer-several - "Several values" was switched (`{ on }`)
 * @fires slicer-action - One of its buttons (`{ id }`)
 */
export class Y11nSlicer extends LitElement {
  @property({ attribute: false }) l10n: Localization = DEFAULT_LOCALIZATION;
  @property({ type: String, attribute: 'slicer-title' }) slicerTitle = '';
  @property({ attribute: false }) items: readonly SlicerItem[] = [];
  /** The keys of the values that are selected; null: all */
  @property({ attribute: false }) selected: ReadonlySet<string> | null = null;
  /** Values side by side */
  @property({ type: Number }) columns = 1;
  /** Whether a plain click adds and removes */
  @property({ type: Boolean }) several = false;
  /** In place of the values: why there are none */
  @property({ type: String }) problem = '';
  /** Nothing can be chosen */
  @property({ type: Boolean }) locked = false;
  /** Without the buttons that change the slicer itself */
  @property({ type: Boolean }) fixed = false;
  @property({ type: Boolean }) idle = false;

  /** The value with the tab stop */
  @state() private _active: string | null = null;
  @state() private _search = '';
  @state() private _scroll = 0;
  @state() private _height = 0;
  @state() private _itemHeight = ITEM_HEIGHT;
  private _typed = { text: '', at: 0 };
  /** The list had the focus on a value that is gone */
  private _refocus = false;
  private _observer: ResizeObserver | null = null;

  static styles = css`
    :host {
      display: flex;
      flex-direction: column;
      box-sizing: border-box;
      min-width: 0;
      height: 100%;
      color: var(--ls-text-color, #333);
      background: var(--ls-cell-bg, #fff);
      font-family: var(--ls-font-family, system-ui, -apple-system, sans-serif);
      font-size: 13px;
      --_accent: var(--ls-slicer-accent, #1a73e8);
    }

    * { box-sizing: border-box; }

    .slicer {
      display: flex;
      flex-direction: column;
      gap: 4px;
      min-height: 0;
      height: 100%;
      padding: 6px;
    }

    .head { flex: none; }

    h2 {
      margin: 0;
      padding: 2px;
      overflow: hidden;
      font-size: 13px;
      font-weight: 600;
      text-overflow: ellipsis;
      white-space: nowrap;
    }

    .buttons {
      display: flex;
      flex-wrap: wrap;
      gap: 2px;
    }

    .buttons .apart { margin-inline-start: auto; }

    button {
      min-width: 24px;
      min-height: 24px;
      padding: 3px;
      border: 1px solid transparent;
      border-radius: 3px;
      background: transparent;
      color: inherit;
      font: inherit;
      cursor: pointer;
    }

    button:hover { border-color: currentColor; }

    button[aria-pressed='true'] {
      border-color: currentColor;
      background: color-mix(in srgb, var(--_accent) 18%, transparent);
    }

    button[aria-disabled='true'] {
      opacity: 0.5;
      cursor: default;
    }

    button svg {
      display: block;
      width: 16px;
      height: 16px;
      fill: none;
      stroke: currentColor;
      stroke-width: 1.5;
      pointer-events: none;
    }

    input {
      flex: none;
      width: 100%;
      min-height: 26px;
      padding: 2px 6px;
      border: 1px solid var(--ls-dialog-control-border, currentColor);
      border-radius: 3px;
      background: var(--ls-editor-bg, #fff);
      color: inherit;
      font: inherit;
    }

    .list {
      position: relative;
      flex: 1;
      min-height: 28px;
      overflow: auto;
      border-radius: 2px;
    }

    .all { position: relative; }

    [role='option'] {
      position: absolute;
      display: flex;
      align-items: center;
      gap: 4px;
      height: max(28px, 2em);
      padding: 0 6px 0 4px;
      border: 1px solid var(--ls-border-color, #e0e0e0);
      border-radius: 3px;
      background: var(--ls-cell-bg, #fff);
      cursor: pointer;
      user-select: none;
    }

    [role='option'][aria-selected='true'] {
      border-color: var(--_accent);
      background: color-mix(in srgb, var(--_accent) 18%, var(--ls-cell-bg, #fff));
    }

    [role='option']:hover { border-color: currentColor; }

    .locked [role='option'] { cursor: default; }

    .check {
      flex: none;
      width: 12px;
      height: 12px;
      fill: none;
      stroke: currentColor;
      stroke-width: 2;
      visibility: hidden;
    }

    [aria-selected='true'] > .check { visibility: visible; }

    .text {
      flex: 0 1 auto;
      min-width: 0;
      overflow: hidden;
      text-overflow: ellipsis;
      white-space: nowrap;
    }

    .none {
      flex: none;
      margin-inline-start: auto;
      font-size: 11px;
      font-style: italic;
    }

    .problem {
      margin: 0;
      padding: 4px;
      overflow: auto;
      overflow-wrap: anywhere;
    }

    .remove {
      align-self: flex-start;
      padding: 2px 10px;
      border-color: currentColor;
    }

    button:focus-visible,
    input:focus-visible,
    [role='option']:focus-visible {
      outline: var(--ls-focus-ring, 2px solid #1a73e8);
      outline-offset: -2px;
    }

    @media (forced-colors: active) {
      [role='option'],
      button[aria-pressed='true'] { border-color: ButtonBorder; }

      [role='option'][aria-selected='true'],
      button[aria-pressed='true'] {
        forced-color-adjust: none;
        border-color: Highlight;
        background: Highlight;
        color: HighlightText;
      }

      button:focus-visible,
      input:focus-visible,
      [role='option']:focus-visible { outline: 2px solid CanvasText; outline-offset: 1px; }
    }
  `;

  private _t(key: keyof SlicersStrings, params?: MessageParams): string {
    return this.l10n.t(this.l10n.strings.slicers[key], params);
  }

  private _label(item: SlicerItem): string {
    return item.text === '' ? this._t('blank') : item.text;
  }

  private _fold(text: string): string {
    return text.toLocaleLowerCase(this.l10n.explicit ? this.l10n.tag : undefined);
  }

  /** The values listed: those the search finds. */
  private get _listed(): readonly SlicerItem[] {
    const needle = this._fold(this._search.trim());
    return needle && this._searchable ? this.items.filter((item) => this._fold(this._label(item)).includes(needle)) : this.items;
  }

  private get _searchable(): boolean {
    return this.items.length >= SEARCH_FROM;
  }

  private get _listElement(): HTMLElement | null {
    return this.renderRoot.querySelector<HTMLElement>('.list');
  }

  connectedCallback(): void {
    super.connectedCallback();
    if (typeof ResizeObserver === 'undefined') return;
    this._observer = new ResizeObserver(() => this._measure());
    if (this._listElement) this._observer.observe(this._listElement);
  }

  disconnectedCallback(): void {
    super.disconnectedCallback();
    this._observer?.disconnect();
  }

  private _measure(): void {
    this._height = this._listElement?.clientHeight ?? 0;
    const option = this.renderRoot.querySelector<HTMLElement>('[role="option"]');
    if (option?.offsetHeight) this._itemHeight = option.offsetHeight;
  }

  protected willUpdate(changed: PropertyValues): void {
    // Its buttons and values go with what it filters
    if (changed.has('problem') && this.hasUpdated && this.shadowRoot?.activeElement) this._refocus = true;
    if (!changed.has('items') && !changed.has('_search')) return;
    const listed = this._listed;
    if (listed.some((item) => item.key === this._active)) return;
    // The value that took the place of one that is gone, else the first selected
    const was = (changed.get('items') as readonly SlicerItem[] | undefined)?.findIndex((item) => item.key === this._active) ?? -1;
    this._refocus ||= was >= 0 && this._focusedOption !== null;
    const next = was >= 0 ? listed[Math.min(was, listed.length - 1)] : listed.find((item) => this.selected?.has(item.key));
    this._active = (next ?? listed[0])?.key ?? null;
  }

  protected updated(): void {
    const list = this._listElement;
    if (list) this._observer?.observe(list);
    if (this._refocus) {
      this._refocus = false;
      this.focus();
    }
  }

  private get _focusedOption(): HTMLElement | null {
    const active = this.shadowRoot?.activeElement;
    return active instanceof HTMLElement && active.getAttribute('role') === 'option' ? active : null;
  }

  /** Focus the list where the user left it; without one, the button that removes it, or why there is none. */
  focus(): void {
    if (this._active !== null && this._listElement) void this._focusOption(this._active);
    else (this.renderRoot.querySelector<HTMLElement>('.remove') ?? this.renderRoot.querySelector<HTMLElement>('input, button') ?? this.renderRoot.querySelector<HTMLElement>('.problem'))?.focus();
  }

  /** Focus the button that starts moving or sizing it. */
  focusAction(id: 'move' | 'size'): void {
    this.renderRoot.querySelector<HTMLElement>(`[data-action="${id}"]`)?.focus();
  }

  private async _focusOption(key: string): Promise<void> {
    this._active = key;
    const list = this._listElement;
    const index = this._listed.findIndex((item) => item.key === key);
    if (list && index >= 0 && this._height > 0) {
      const top = Math.floor(index / this.columns) * this._itemHeight;
      if (top < list.scrollTop) list.scrollTop = top;
      else if (top + this._itemHeight > list.scrollTop + this._height) list.scrollTop = top + this._itemHeight - this._height;
      this._scroll = list.scrollTop;
    }
    await this.updateComplete;
    this.renderRoot.querySelector<HTMLElement>('[role="option"][tabindex="0"]')?.focus({ preventScroll: true });
  }

  private _fire<T>(name: string, detail: T): void {
    this.dispatchEvent(new CustomEvent<T>(name, { detail, bubbles: true, composed: true }));
  }

  private _choose(key: string | null, toggle: boolean): void {
    this._fire<SlicerSelectDetail>('slicer-select', { key, toggle });
  }

  private _handleClick(e: MouseEvent, { key }: SlicerItem): void {
    void this._focusOption(key);
    this._choose(key, this.several || e.ctrlKey || e.metaKey);
  }

  private _handleKeydown(e: KeyboardEvent): void {
    const listed = this._listed;
    const at = listed.findIndex((item) => item.key === this._active);
    if (e.altKey || at < 0) return;
    const ctrl = e.ctrlKey || e.metaKey;
    const step: Record<string, number> = { ArrowDown: this.columns, ArrowUp: -this.columns };
    if (this.columns > 1) Object.assign(step, { ArrowRight: 1, ArrowLeft: -1 });
    const page = Math.max(1, Math.floor((this._height || ITEM_HEIGHT * 5) / this._itemHeight) - 1) * this.columns;
    let to: number | null = null;
    // A space goes on with what is typed only where a value has it
    if (e.key === ' ' && !ctrl && this._goesOn(' ')) return this._type(e, ' ');
    if (e.key === ' ' || e.key === 'Enter') this._choose(listed[at].key, this.several || ctrl);
    else if (ctrl && e.key.toLowerCase() === 'a') this._choose(null, false);
    else if (e.key === 'Home') to = 0;
    else if (e.key === 'End') to = listed.length - 1;
    else if (e.key === 'PageDown') to = Math.min(listed.length - 1, at + page);
    else if (e.key === 'PageUp') to = Math.max(0, at - page);
    else if (step[e.key]) to = listed[at + step[e.key]] ? at + step[e.key] : at;
    else if (e.key.length === 1 && !ctrl) return this._type(e, e.key);
    else return;
    e.preventDefault();
    e.stopPropagation();
    if (to !== null) void this._focusOption(listed[to].key);
  }

  private _goesOn(letter: string): boolean {
    const { text, at } = this._typed;
    return Date.now() - at < TYPING && this._listed.some((item) => this._fold(this._label(item)).startsWith(text + letter));
  }

  /** Typing goes to the next value that starts with it. */
  private _type(e: KeyboardEvent, letter: string): void {
    e.preventDefault();
    e.stopPropagation();
    const now = Date.now();
    const text = this._fold((now - this._typed.at < TYPING ? this._typed.text : '') + letter);
    this._typed = { text, at: now };
    const listed = this._listed;
    const at = listed.findIndex((item) => item.key === this._active);
    // The same letter again goes on to the next one
    const same = [...text].every((c) => c === text[0]);
    const find = same ? text[0] : text;
    const from = text.length === 1 || same ? at + 1 : at;
    const found = [...listed.slice(from), ...listed.slice(0, from)].find((item) => this._fold(this._label(item)).startsWith(find));
    if (found) void this._focusOption(found.key);
  }

  private _handleSearchKeydown(e: KeyboardEvent): void {
    // Letters typed here are no shortcuts of the grid; Escape on an empty field leads back to the cells
    if (e.key === 'Escape' && this._search !== '') {
      this._search = '';
      (e.currentTarget as HTMLInputElement).value = '';
      e.preventDefault();
    } else if (e.key === 'ArrowDown' && this._active !== null) {
      e.preventDefault();
      this.focus();
    }
    if (!e.altKey) e.stopPropagation();
  }

  private _button(id: 'all' | 'several' | Action, label: string, act: () => void, { pressed, disabled, apart }: { pressed?: boolean; disabled?: boolean; apart?: boolean } = {}): TemplateResult {
    return html`<button
      type="button"
      class=${apart ? 'apart' : ''}
      data-action=${id}
      aria-label=${label}
      title=${label}
      aria-pressed=${pressed === undefined ? nothing : String(pressed)}
      aria-disabled=${disabled ? 'true' : nothing}
      @click=${() => void (disabled || act())}
    ><svg viewBox="0 0 16 16" aria-hidden="true">${ICONS[id]}</svg></button>`;
  }

  private _renderList(): TemplateResult {
    const listed = this._listed;
    const { columns, _itemHeight: height } = this;
    const first = Math.max(0, Math.floor(this._scroll / height) - BUFFER) * columns;
    const last = (Math.ceil((this._scroll + (this._height || 400)) / height) + BUFFER) * columns;
    // The one with the tab stop is always there, so that the focus isn't lost by scrolling
    const drawn = listed.map((item, index) => ({ item, index })).filter(({ item, index }) => (index >= first && index < last) || item.key === this._active);
    return html`<div
        class="list ${this.locked ? 'locked' : ''}"
        role="listbox"
        aria-multiselectable="true"
        aria-label=${this._t('values', { title: this.slicerTitle })}
        aria-disabled=${this.locked ? 'true' : nothing}
        @scroll=${(e: Event) => (this._scroll = (e.currentTarget as HTMLElement).scrollTop)}
        @keydown=${this._handleKeydown}
      >
        <div class="all" role="presentation" style=${inlineStyle({ height: `${Math.ceil(listed.length / columns) * height}px` })}>
          ${repeat(
            drawn,
            ({ item }) => item.key,
            ({ item, index }) => {
              const text = this._label(item);
              return html`<div
                role="option"
                tabindex=${item.key === this._active ? 0 : -1}
                aria-selected=${String(this.selected === null || this.selected.has(item.key))}
                aria-setsize=${listed.length}
                aria-posinset=${index + 1}
                title=${text}
                style=${inlineStyle({ top: `${Math.floor(index / columns) * height}px`, left: `${((index % columns) * 100) / columns}%`, width: `${100 / columns}%` })}
                @click=${(e: MouseEvent) => this._handleClick(e, item)}
                @focus=${() => (this._active = item.key)}
              ><svg class="check" viewBox="0 0 12 12" aria-hidden="true"><path d="M1.5 6.5l3 3 6-7" /></svg><span class="text">${text}</span>${item.hasRows
                ? nothing
                : html`<span class="none"><span aria-hidden="true">·</span> ${this._t('noRows')}</span>`}</div>`;
            }
          )}
        </div>
      </div>
      ${listed.length === 0 ? html`<p class="problem" role="status">${this._t('noMatch')}</p>` : nothing}`;
  }

  protected render(): TemplateResult {
    const { problem, fixed, slicerTitle: title } = this;
    const act = (id: Action) => () => this._fire('slicer-action', { id });
    return html`<div class="slicer" role="group" aria-label=${this._t('group', { title })} lang=${this.l10n.explicit ? this.l10n.tag : nothing}>
      <div class="head" part="head">
        <h2 title=${title}>${title}</h2>
        <div class="buttons">
          ${problem
            ? nothing
            : html`${this._button('all', this._t('selectAll'), () => this._choose(null, false), { disabled: this.selected === null || this.locked })}
              ${this._button('several', this._t('several'), () => this._fire('slicer-several', { on: !this.several }), { pressed: this.several, disabled: this.locked })}`}
          ${fixed || problem
            ? nothing
            : html`${this._button('settings', this._t('settings'), act('settings'), { apart: true })} ${this._button('move', this._t('move'), act('move'))}
              ${this._button('size', this._t('size'), act('size'))} ${this._button('delete', this._t('delete'), act('delete'))}`}
        </div>
      </div>
      ${problem
        ? html`<p class="problem" tabindex="-1">${problem}</p>
            ${fixed ? nothing : html`<button type="button" class="remove" @click=${act('delete')}>${this._t('delete')}</button>`}`
        : this.idle
          ? nothing
          : html`${this._searchable
              ? html`<input
                  type="search"
                  autocomplete="off"
                  aria-label=${this._t('search')}
                  placeholder=${this._t('search')}
                  .value=${this._search}
                  @input=${(e: Event) => (this._search = (e.target as HTMLInputElement).value)}
                  @keydown=${this._handleSearchKeydown}
                />`
              : nothing}
            ${this._renderList()}`}
    </div>`;
  }
}

if (!customElements.get('y11n-slicer')) customElements.define('y11n-slicer', Y11nSlicer);

declare global {
  interface HTMLElementTagNameMap {
    'y11n-slicer': Y11nSlicer;
  }
}
