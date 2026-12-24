import { css, html, nothing } from 'lit';
import type { PropertyValues } from 'lit';
import { property, state } from 'lit/decorators.js';
import type { SelectionRange, SheetTable, TableStyle, TableStyleName } from '../types.js';
import type { MessageParams } from '../i18n/messages.js';
import type { TablesStrings } from '../i18n/ns/tables.js';
import { DEFAULT_TABLE_STYLE, TABLE_STYLE_NAMES } from '../tables/table.js';
import { TABLE_TOTALS, type TableTotal } from '../tables/totals.js';
import { parseA1Range, rangeToA1 } from '../utils/conditional-format.js';
import type { MoveText } from './follow.js';
import { ModalDialog } from './modal.js';

/** Detail for the table dialog's `table-save`: the table as it was filled in. */
export interface TableDialogSaveDetail {
  name: string;
  range: SelectionRange;
  /** For a new table: its first row holds the column names */
  hasHeaders: boolean;
  /** The table has a filter */
  filter: boolean;
  totalsRow: boolean;
  /** Totals that were changed, by column */
  totals: Record<string, TableTotal>;
  style: TableStyle;
}

type StyleFlag = Exclude<keyof TableStyle, 'name'>;
const STYLE_FLAGS: readonly StyleFlag[] = ['bandedRows', 'bandedColumns', 'firstColumn', 'lastColumn'];

/**
 * `<y11n-table-dialog>` -- Creates a table, or changes one. It holds no
 * table: the grid passes it in and applies what is saved.
 *
 * @fires table-save - What was filled in (`TableDialogSaveDetail`)
 * @fires table-convert - "Convert to range"
 * @fires dialog-close - It was dismissed
 */
export class Y11nTableDialog extends ModalDialog {
  /** The table to change; null to create one */
  @property({ attribute: false }) table: SheetTable | null = null;
  /** What a new table starts with */
  @property({ attribute: false }) suggestion: { name: string; range: SelectionRange } | null = null;
  /** The table's columns and their totals */
  @property({ attribute: false }) columns: Array<{ column: string; total: TableTotal | 'custom' }> = [];
  /** Whether the table has a filter */
  @property({ type: Boolean }) filtered = false;

  @state() private _name = '';
  @state() private _range = '';
  @state() private _hasHeaders = true;
  @state() private _filter = false;
  @state() private _totalsRow = false;
  @state() private _totals: Record<string, TableTotal> = {};
  @state() private _style: TableStyle = { ...DEFAULT_TABLE_STYLE };

  static styles = [
    ModalDialog.styles,
    css`
      .totals {
        display: grid;
        grid-template-columns: repeat(auto-fill, minmax(150px, 1fr));
        gap: 8px;
      }

      .totals label {
        display: block;
        overflow: hidden;
        text-overflow: ellipsis;
        white-space: nowrap;
      }
    `,
  ];

  private _t(key: Exclude<keyof TablesStrings, 'styles' | 'totalNames' | 'problems'>, params?: MessageParams): string {
    return this.l10n.t(this.l10n.strings.tables[key], params);
  }

  protected willUpdate(changed: PropertyValues<this>): void {
    // What it starts with; what was typed stays when the grid renders it again
    if (this.hasUpdated || !(changed.has('table') || changed.has('suggestion'))) return;
    const { table, suggestion } = this;
    this._name = table?.name ?? suggestion?.name ?? '';
    const range = table?.range ?? suggestion?.range;
    this._range = range ? rangeToA1(range) : '';
    this._filter = table ? this.filtered : suggestion !== null;
    this._totalsRow = table?.totalsRow ?? false;
    this._style = { ...(table?.style ?? DEFAULT_TABLE_STYLE) };
  }

  protected _follow(move: MoveText): void {
    this._range = move(this._range, 'cells');
  }

  private _save(e: Event): void {
    e.preventDefault();
    if (this.readOnly) return;
    const range = parseA1Range(this._range);
    if (!range) {
      this.problem = { field: 'table-range', text: this._t('badRange') };
      return;
    }
    this._emit<TableDialogSaveDetail>('table-save', {
      name: this._name.trim(),
      range,
      hasHeaders: this._hasHeaders,
      filter: this._filter,
      totalsRow: this._totalsRow,
      totals: this._totals,
      style: this._style,
    });
  }

  protected render() {
    const { table } = this;
    const { strings } = this.l10n;
    const example = this.columns[0]?.column ?? 'Amount';
    return this._dialog(
      table ? this._t('editTitle', { name: table.name }) : this._t('createTitle'),
      html`
        <form novalidate @submit="${this._save}">
          ${this._textField('table-name', this._t('name'), this._name, (name) => (this._name = name), {
            hint: this._t('nameHint', { name: this._name || 'Table1', column: example }),
          })}
          ${this._textField('table-range', this._t('range'), this._range, (range) => (this._range = range), { hint: this._t('rangeHint') })}
          ${table
            ? nothing
            : this._checkField('table-headers', this._t('hasHeaders'), this._hasHeaders, (on) => (this._hasHeaders = on), this._t('hasHeadersHint'))}
          <div class="row">
            ${this._checkField('table-filter', this._t('filterButtons'), this._filter, (on) => (this._filter = on))}
            ${this._checkField('table-totals-row', this._t('totalsRow'), this._totalsRow, (on) => (this._totalsRow = on))}
          </div>
          ${table?.totalsRow && this._totalsRow
            ? html`<fieldset>
                <legend>${this._t('totals')}</legend>
                <div class="totals">
                  ${this.columns.map(({ column, total }, i) => {
                    const chosen = Object.prototype.hasOwnProperty.call(this._totals, column) ? this._totals[column] : total;
                    const options: Array<TableTotal | 'custom'> = total === 'custom' ? [...TABLE_TOTALS, 'custom'] : [...TABLE_TOTALS];
                    return html`<div class="field">
                      <label for="table-total-${i}" title="${column}"><span class="sr-only">${this._t('totalFor', { column })}</span><span aria-hidden="true">${column}</span></label>
                      <select
                        id="table-total-${i}"
                        ?disabled=${this.readOnly}
                        @change="${(e: Event) => {
                          const value = (e.target as HTMLSelectElement).value as TableTotal | 'custom';
                          const rest = { ...this._totals };
                          delete rest[column];
                          this._totals = value === total || value === 'custom' ? rest : { ...rest, [column]: value };
                        }}"
                      >
                        ${options.map((o) => html`<option value="${o}" ?selected=${o === chosen}>${this.l10n.t(strings.tables.totalNames[o])}</option>`)}
                      </select>
                    </div>`;
                  })}
                </div>
              </fieldset>`
            : nothing}
          <div class="field">
            <label for="table-style">${this._t('style')}</label>
            <select
              id="table-style"
              ?disabled=${this.readOnly}
              @change="${(e: Event) => (this._style = { ...this._style, name: (e.target as HTMLSelectElement).value as TableStyleName })}"
            >
              ${TABLE_STYLE_NAMES.map((s) => html`<option value="${s}" ?selected=${s === this._style.name}>${this.l10n.t(strings.tables.styles[s])}</option>`)}
            </select>
          </div>
          <fieldset>
            <legend>${this._t('styleOptions')}</legend>
            <div class="row">
              ${STYLE_FLAGS.map((flag) =>
                this._checkField(`table-${flag}`, this._t(flag), this._style[flag], (on) => (this._style = { ...this._style, [flag]: on }))
              )}
            </div>
          </fieldset>
          ${this._statusLine()}
          <div class="buttons">
            ${this.readOnly
              ? nothing
              : html`<button id="table-save" type="submit" class="primary">${this._t(table ? 'save' : 'create')}</button>`}
            <button id="table-close" type="button" @click="${this._close}">${this._t(this.readOnly ? 'close' : 'cancel')}</button>
            ${table && !this.readOnly
              ? html`<button id="table-convert" type="button" class="apart" @click="${() => this._emit('table-convert')}">${this._t('convert')}</button>`
              : nothing}
          </div>
        </form>
      `
    );
  }
}

if (!customElements.get('y11n-table-dialog')) customElements.define('y11n-table-dialog', Y11nTableDialog);

declare global {
  interface HTMLElementTagNameMap {
    'y11n-table-dialog': Y11nTableDialog;
  }
}
