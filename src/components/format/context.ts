/** What the tabs of the Format cells dialog get from it: its state and its kinds of field. */
import { type TemplateResult, html, nothing } from 'lit';
import { live } from 'lit/directives/live.js';
import { parseColor } from '../../formats/contrast.js';
import { colorName } from '../../formats/describe.js';
import type { SelectionFormat } from '../../formats/merge.js';
import type { Localization, MessageParams } from '../../i18n/messages.js';
import type { FormatStrings } from '../../i18n/ns/format.js';
import type { CellFormat } from '../../types.js';
import { type Draft, type FormatKey, MIXED, type TypedField, currentFormat, readTyped } from './draft.js';

/** Messages without forms or groups. */
export type FormatText = { [K in keyof FormatStrings]: FormatStrings[K] extends string | { other: string } ? K : never }[keyof FormatStrings];

/** The active cell, whose value the sample shows. */
export interface FormatSampleCell {
  /** A number, when it holds one */
  value: number | null;
  text: string;
}

export interface TabContext {
  readonly l10n: Localization;
  readonly draft: Draft;
  readonly selection: SelectionFormat;
  readonly cell: FormatSampleCell;
  /** The codes of the workbook's custom formats */
  readonly codes: readonly string[];
  t(key: FormatText, params?: MessageParams): string;
  /** Set what was touched */
  touch(change: Partial<Draft>): void;
  text(id: string, label: string, value: string, set: (value: string) => void, options?: { hint?: string; error?: string; number?: boolean; list?: readonly string[] }): TemplateResult;
  select<T extends string>(id: string, label: string, options: ReadonlyArray<readonly [T, string]>, value: T, change: (value: T) => void): TemplateResult;
}

export const setFormat = (tab: TabContext, change: Partial<CellFormat>): void => tab.touch({ format: { ...tab.draft.format, ...change } });

export const formatOf = <K extends FormatKey>(tab: TabContext, key: K): CellFormat[K] | typeof MIXED => currentFormat(key, tab.draft, tab.selection);

/** A choice; with a mixed selection it starts on "Different values", which changes nothing. */
export function choiceField<T extends string>(
  tab: TabContext, id: string, label: string, options: ReadonlyArray<readonly [T, string]>, value: T | typeof MIXED, change: (value: T) => void
): TemplateResult {
  if (value !== MIXED) return tab.select(id, label, options, value, change);
  return tab.select<T | ''>(id, label, [['', tab.t('mixed')], ...options], '', (chosen) => {
    if (chosen !== '') change(chosen);
  });
}

/** An on/off property. A mixed one stays as it is until it is pressed. */
export function toggleField(id: string, label: string, value: boolean | 'mixed', change: (on: boolean) => void, { hint, disabled = false }: { hint?: string; disabled?: boolean } = {}): TemplateResult {
  const field = html`<label class="check"
    ><input
      type="checkbox"
      id="${id}"
      aria-describedby="${hint ? `${id}-hint` : nothing}"
      .checked=${live(value === true)}
      .indeterminate=${live(value === 'mixed')}
      ?disabled=${disabled}
      @change="${(e: Event) => change((e.target as HTMLInputElement).checked)}"
    />${label}</label
  >`;
  return hint ? html`<div>${field}<span class="hint" id="${id}-hint">${hint}</span></div>` : field;
}

/** A field whose text is checked as it is typed and sets a property once it is right. */
export function typedField(
  tab: TabContext, field: Exclude<TypedField, 'code' | 'decimals'>, key: 'indent' | 'fontFamily' | 'fontSize', label: string, hint: string, list?: readonly string[]
): TemplateResult {
  const value = formatOf(tab, key);
  const typed = tab.draft.typed[field];
  const read = typed === undefined ? null : readTyped(field, typed);
  const decimal = (n: string | number | undefined) => String(n ?? '').replace('.', typeof n === 'number' ? tab.l10n.locale.number.decimal : '.');
  return tab.text(
    `format-${field}`, label, typed ?? (value === MIXED ? '' : decimal(value)),
    (text) => {
      const next = readTyped(field, text);
      const format = { ...tab.draft.format };
      if ('value' in next) (format as Record<string, unknown>)[key] = next.value;
      else delete format[key];
      tab.touch({ typed: { ...tab.draft.typed, [field]: text }, format });
    },
    {
      hint: value === MIXED && typed === undefined ? `${tab.t('mixed')}. ${hint}` : hint,
      error: read && 'problem' in read ? tab.t(read.problem) : undefined,
      number: field !== 'family',
      list,
    }
  );
}

/** For `<input type="color">`, which takes `#rrggbb` only. */
const hexOf = (color: string | undefined, otherwise: string): string =>
  color === undefined ? otherwise : `#${(parseColor(color) ?? [0, 0, 0]).map((c) => c.toString(16).padStart(2, '0')).join('')}`;

/** A color with its name in words, and a button that takes it away. */
export function colorField(
  tab: TabContext, id: string, label: string, color: string | undefined | typeof MIXED, change: (color: string | undefined) => void, { none, start }: { none: string; start: string }
): TemplateResult {
  const { l10n } = tab;
  const name = color === MIXED ? tab.t('mixed') : color === undefined ? none : colorName(color, l10n);
  return html`<div class="field">
    <label for="${id}">${label}</label>
    <div class="row">
      <input
        type="color" id="${id}" aria-describedby="${id}-name"
        .value="${live(hexOf(color === MIXED ? undefined : color, start))}"
        @input="${(e: Event) => change((e.target as HTMLInputElement).value)}"
        @change="${(e: Event) => change((e.target as HTMLInputElement).value)}"
      />
      <span id="${id}-name" class="color-name">${name}</span>
      ${color === undefined
        ? nothing
        : html`<button type="button" id="${id}-remove" @click="${(e: Event) => {
            // The button goes away with the color
            (e.currentTarget as HTMLElement).parentElement?.querySelector('input')?.focus();
            change(undefined);
          }}">${tab.t('removeColor', { field: label })}</button>`}
    </div>
  </div>`;
}
