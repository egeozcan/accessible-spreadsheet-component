/** The popup with the values of a cell that holds several (a list or an array), nested ones included. */
import { type TemplateResult, html, nothing } from 'lit';
import { trapTab } from '../../components/modal.js';
import { inlineStyle } from '../../directives/inline-style.js';
import { localArrayItemText, localArrayText } from '../../engine/display.js';
import { type CellArray, cellKey, coordToRef, parseKey } from '../../types.js';
import { arrayItemText, arrayText, describeArray } from '../array-text.js';
import { type PartHost, Popup } from './host.js';

export interface ValuesCardHost extends PartHost {
  /** The values of a cell, when it holds several */
  arrayOf(key: string): CellArray | undefined;
}

/** The path into nested arrays. */
interface CardState {
  path: number[];
}

/** Most rows and columns shown of one array */
const MAX_ROWS = 200;
const MAX_COLS = 20;

export class ValuesCard extends Popup<CardState, ValuesCardHost> {
  constructor(host: ValuesCardHost) {
    super(host, '.ls-array-card');
  }

  /** The cell whose values are shown, where it is now. */
  get key(): string | undefined {
    const cell = this.about?.cell;
    return cell && cellKey(cell.row, cell.col);
  }

  get isCurrent(): boolean {
    return this._host.arrayOf(this.key!) !== undefined;
  }

  async open(key: string): Promise<void> {
    const cell = parseKey(key);
    this._show({ path: [] }, { start: cell, end: cell });
    this._host.announce('');
    await this._focus('.ls-array-card-body');
  }

  /** Another cell is active: it closes, but when its own was deleted, which is for `GridDialogs` to say. */
  selected(active: string): void {
    if (!this.isOpen || this.about!.gone || this.key === active) return;
    this.close(this._element()?.contains((this._host.renderRoot as ShadowRoot).activeElement) ?? false);
  }

  /** Show another level (into a nested array, or back out). */
  private _go(path: number[]): void {
    if (!this.state) return;
    this._update({ path });
    void this._focus('.ls-array-card-body');
  }

  private readonly _handleKeydown = (e: KeyboardEvent): void => {
    e.stopPropagation();
    const path = this.state?.path ?? [];
    if (e.key === 'Escape') {
      e.preventDefault();
      this.close(true);
    } else if (e.key === 'Backspace' && path.length > 0) {
      e.preventDefault();
      this._go(path.slice(0, -1));
    } else trapTab(e, e.currentTarget as HTMLElement);
  };

  render(): unknown {
    const card = this.state;
    const root = card && this._host.arrayOf(this.key!);
    if (!root) return nothing;
    const { t, l10n } = this._host;
    let array = root;
    const trail: string[] = [];
    for (const index of card.path) {
      const item = array.values[index];
      if (item === null || typeof item !== 'object') break;
      trail.push(t('valuesItem', { index: index + 1 }));
      array = item;
    }
    const { cell } = this.about!;
    const title = [coordToRef(cell), ...trail].join(' › ');
    const { body, more } = this._renderValues(array, card.path.slice(0, trail.length));

    return html`
      <div
        class="ls-array-card"
        role="dialog"
        aria-modal="true"
        aria-label="${t('valuesIn', { title })}"
        style=${inlineStyle(this._host.popupStyle(cell))}
        @keydown="${this._handleKeydown}"
      >
        <div class="ls-array-card-head">
          ${trail.length > 0
            ? html`<button
                type="button"
                class="ls-array-back"
                @click="${() => this._go(card.path.slice(0, trail.length - 1))}"
              >${t('valuesBack')}</button>`
            : nothing}
          <span class="ls-array-card-title" id="array-card-title"
            >${t('valuesTitle', { title, description: describeArray(array, l10n) })}</span
          >
          <button type="button" class="ls-array-close" aria-label="${t('close')}" @click="${() => this.close(true)}">×</button>
        </div>
        <div class="ls-array-card-body" tabindex="0" role="group" aria-labelledby="array-card-title">
          ${body}
          ${more > 0 ? html`<p class="ls-array-more">${t('valuesMore', { count: more })}</p>` : nothing}
        </div>
      </div>
    `;
  }

  /** The values of an array as a list or a table, and how many of them are left out. */
  private _renderValues(array: CellArray, path: number[]): { body: TemplateResult; more: number } {
    const { t, l10n, locale } = this._host;
    const item = (index: number) => {
      const value = array.values[index];
      if (value !== null && typeof value === 'object') {
        return html`<button
          type="button"
          class="ls-array-nested"
          @click="${() => this._go([...path, index])}"
        >${describeArray(value, l10n)}: ${locale ? localArrayText(value, locale) : arrayText(value)}</button>`;
      }
      if (value === null) return html`<span class="ls-array-blank">${t('blankValue')}</span>`;
      return locale ? localArrayItemText(value, locale) : arrayItemText(value);
    };
    const total = array.rows * array.cols;
    if (array.cols === 1 || array.rows === 1) {
      const shown = Math.min(total, MAX_ROWS);
      return {
        more: total - shown,
        body: html`<ol class="ls-array-list">
          ${Array.from({ length: shown }, (_, i) => html`<li>${item(i)}</li>`)}
        </ol>`,
      };
    }
    const rows = Math.min(array.rows, MAX_ROWS);
    const cols = Math.min(array.cols, MAX_COLS);
    return {
      more: total - rows * cols,
      body: html`<table class="ls-array-table">
        <thead>
          <tr>
            <td></td>
            ${Array.from({ length: cols }, (_, c) => html`<th scope="col">${c + 1}</th>`)}
          </tr>
        </thead>
        <tbody>
          ${Array.from(
            { length: rows },
            (_, r) => html`<tr>
              <th scope="row">${r + 1}</th>
              ${Array.from({ length: cols }, (_, c) => html`<td>${item(r * array.cols + c)}</td>`)}
            </tr>`
          )}
        </tbody>
      </table>`,
    };
  }
}
