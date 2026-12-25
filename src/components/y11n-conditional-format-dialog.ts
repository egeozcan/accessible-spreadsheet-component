import { LitElement, type PropertyValues, html, css, nothing } from 'lit';
import { customElement, property, state } from 'lit/decorators.js';
import { repeat } from 'lit/directives/repeat.js';
import { inlineStyle } from '../directives/inline-style.js';
import type {
  ConditionalComparison,
  ConditionalDatePeriod,
  ConditionalFormatCondition,
  ConditionalFormatRule,
  ConditionalFormatRuleInput,
  ConditionalFormatStyle,
  ConditionalIconSetName,
  ConditionalOperand,
  ConditionalTextOperator,
  SelectionRange,
} from '../types.js';
import {
  DATE_PERIOD_TEXT,
  HIGHLIGHT_STYLES,
  ICON_SET_NAMES,
  datePeriodText,
  describeCondition,
  iconSetLabels,
  iconSetName,
  isGraphicCondition,
  localizeOperand,
  normalizeConditionalRule,
  parseA1Range,
  parseHexColor,
  rangeToA1,
} from '../utils/conditional-format.js';
import { parseInput, parseLocalInput } from '../utils/input-parse.js';
import { canonicalizeFormula, localizeFormula } from '../utils/formula-locale.js';
import { DEFAULT_LOCALIZATION, type Localization, type Message } from '../i18n/messages.js';
import type { ConditionalDialogStrings } from '../i18n/ns/conditionalDialog.js';
import { conditionalIcon, conditionalIconStyles } from './conditional-icons.js';
import { type Follows, type MoveText, followTyped } from './follow.js';
import { lostControl, showWhole } from './modal.js';

/** Detail for the dialog's `cf-save` event: a new rule (`id: null`) or a changed one. */
export interface ConditionalFormatSaveDetail {
  id: string | null;
  rule: ConditionalFormatRuleInput;
}

/** Detail for the dialog's `cf-move` event: the rule and its new position (0 = first). */
export interface ConditionalFormatMoveDetail {
  id: string;
  index: number;
}

type RuleKind = ConditionalFormatCondition['type'];
type StylePreset = keyof typeof HIGHLIGHT_STYLES | 'custom';

/** The edit form's fields. Everything is kept as typed until the rule is saved. */
interface Draft {
  /** Rule being edited; null for a new rule */
  id: string | null;
  range: string;
  kind: RuleKind;
  comparison: ConditionalComparison;
  value: string;
  value2: string;
  textOperator: ConditionalTextOperator;
  text: string;
  period: ConditionalDatePeriod;
  rank: string;
  percent: boolean;
  orEqual: boolean;
  formula: string;
  stylePreset: StylePreset;
  bold: boolean;
  italic: boolean;
  underline: boolean;
  strikethrough: boolean;
  useTextColor: boolean;
  textColor: string;
  useFill: boolean;
  fillColor: string;
  stopIfTrue: boolean;
  threeColors: boolean;
  minColor: string;
  midColor: string;
  maxColor: string;
  customBarColor: boolean;
  barColor: string;
  showValue: boolean;
  icons: ConditionalIconSetName;
  reverse: boolean;
  label: string;
}

type DialogMessage = keyof ConditionalDialogStrings;

const KIND_GROUPS: Array<[DialogMessage, Array<[RuleKind, DialogMessage]>]> = [
  [
    'groupHighlight',
    [
      ['cellValue', 'kindCellValue'],
      ['text', 'kindText'],
      ['date', 'kindDate'],
      ['blanks', 'kindBlanks'],
      ['notBlanks', 'kindNotBlanks'],
      ['errors', 'kindErrors'],
      ['notErrors', 'kindNotErrors'],
      ['duplicates', 'kindDuplicates'],
      ['unique', 'kindUnique'],
    ],
  ],
  [
    'groupTopBottom',
    [
      ['top', 'kindTop'],
      ['bottom', 'kindBottom'],
      ['aboveAverage', 'kindAboveAverage'],
      ['belowAverage', 'kindBelowAverage'],
    ],
  ],
  ['groupFormula', [['formula', 'kindFormula']]],
  [
    'groupGraphics',
    [
      ['colorScale', 'kindColorScale'],
      ['dataBar', 'kindDataBar'],
      ['iconSet', 'kindIconSet'],
    ],
  ],
];

const COMPARISONS: ConditionalComparison[] = [
  'greaterThan',
  'greaterThanOrEqual',
  'lessThan',
  'lessThanOrEqual',
  'equal',
  'notEqual',
  'between',
  'notBetween',
];

const TEXT_OPERATORS: ConditionalTextOperator[] = ['contains', 'notContains', 'beginsWith', 'endsWith'];

const STYLE_PRESETS: Array<[StylePreset, DialogMessage]> = [
  ['red', 'presetRed'],
  ['yellow', 'presetYellow'],
  ['green', 'presetGreen'],
  ['custom', 'presetCustom'],
];

const DEFAULT_BAR_COLOR = '#8fb8ea';

/** A color for `<input type="color">`, which only takes `#rrggbb`. */
function colorInputValue(color: string, fallback: string): string {
  const rgb = parseHexColor(color);
  return rgb ? `#${rgb.map((n) => n.toString(16).padStart(2, '0')).join('')}` : fallback;
}

/** Inline styles that show a rule's format, for previews. */
function styleCss(format: ConditionalFormatStyle | undefined): Record<string, string> {
  const css: Record<string, string> = {};
  if (!format) return css;
  if (format.bold) css['font-weight'] = 'bold';
  if (format.italic) css['font-style'] = 'italic';
  const lines = [format.underline ? 'underline' : '', format.strikethrough ? 'line-through' : ''].filter(Boolean);
  if (lines.length > 0) css['text-decoration'] = lines.join(' ');
  if (format.textColor) css.color = format.textColor;
  if (format.backgroundColor) css['background-color'] = format.backgroundColor;
  return css;
}

/** Text with its first letter in upper case, in the locale's casing when one was asked for (tr i -> İ). */
function capitalize(text: string, l10n: Localization): string {
  const first = l10n.explicit ? text.charAt(0).toLocaleUpperCase(l10n.tag) : text.charAt(0).toUpperCase();
  return first + text.slice(1);
}

function presetOf(format: ConditionalFormatStyle | undefined): StylePreset {
  for (const [name, style] of Object.entries(HIGHLIGHT_STYLES)) {
    if (
      format &&
      Object.keys(format).length === 2 &&
      format.backgroundColor === style.backgroundColor &&
      format.textColor === style.textColor
    ) {
      return name as StylePreset;
    }
  }
  return 'custom';
}

function draftFor(rule: ConditionalFormatRule | null, selection: SelectionRange, l10n: Localization): Draft {
  const draft: Draft = {
    id: rule?.id ?? null,
    range: rangeToA1(rule?.range ?? selection),
    kind: rule?.condition.type ?? 'cellValue',
    comparison: 'greaterThan',
    value: '',
    value2: '',
    textOperator: 'contains',
    text: '',
    period: 'today',
    rank: '10',
    percent: false,
    orEqual: false,
    formula: '',
    stylePreset: rule ? presetOf(rule.format) : 'red',
    bold: !!rule?.format?.bold,
    italic: !!rule?.format?.italic,
    underline: !!rule?.format?.underline,
    strikethrough: !!rule?.format?.strikethrough,
    useTextColor: !!rule?.format?.textColor,
    textColor: rule?.format?.textColor ?? HIGHLIGHT_STYLES.red.textColor,
    useFill: !!rule?.format?.backgroundColor,
    fillColor: rule?.format?.backgroundColor ?? HIGHLIGHT_STYLES.red.backgroundColor,
    stopIfTrue: !!rule?.stopIfTrue,
    threeColors: true,
    minColor: '#f8696b',
    midColor: '#ffeb84',
    maxColor: '#63be7b',
    customBarColor: false,
    barColor: DEFAULT_BAR_COLOR,
    showValue: true,
    icons: 'arrows3',
    reverse: false,
    label: rule?.label ?? '',
  };
  const c = rule?.condition;
  if (!c) return draft;
  switch (c.type) {
    case 'cellValue':
      draft.comparison = c.operator;
      // Shown as a reader of the locale writes them; stored canonical
      draft.value = localizeOperand(c.value, l10n);
      draft.value2 = c.value2 === undefined ? '' : localizeOperand(c.value2, l10n);
      break;
    case 'text':
      draft.textOperator = c.operator;
      draft.text = c.text;
      break;
    case 'date':
      draft.period = c.period;
      break;
    case 'top':
    case 'bottom':
      draft.rank = String(c.rank);
      draft.percent = !!c.percent;
      break;
    case 'aboveAverage':
    case 'belowAverage':
      draft.orEqual = !!c.orEqual;
      break;
    case 'formula':
      draft.formula = l10n.explicit ? localizeFormula(c.formula, l10n.locale) : c.formula;
      break;
    case 'colorScale':
      draft.threeColors = !!c.mid;
      draft.minColor = c.min.color;
      draft.midColor = c.mid?.color ?? draft.midColor;
      draft.maxColor = c.max.color;
      break;
    case 'dataBar':
      draft.customBarColor = c.color !== undefined;
      draft.barColor = c.color ?? DEFAULT_BAR_COLOR;
      draft.showValue = c.showValue !== false;
      break;
    case 'iconSet':
      draft.icons = c.icons;
      draft.reverse = !!c.reverse;
      draft.showValue = c.showValue !== false;
      break;
  }
  return draft;
}

/**
 * A formula typed in the locale's syntax, as the canonical formula to store.
 * Refused when it has the locale's decimal separator where no number is
 * (`=IF(A1>0,1,2)` in tr), which is an argument separator from another locale.
 */
function formulaFrom(text: string, l10n: Localization): string {
  if (!l10n.explicit) return text;
  const { text: canonical, problems } = canonicalizeFormula(text, l10n.locale);
  if (problems.some((p) => p.code === 'stray-decimal-separator')) {
    throw new TypeError(
      l10n.t(l10n.strings.conditionalDialog.errorArgumentSeparator, { separator: l10n.locale.formula.argSep })
    );
  }
  return canonical;
}

/**
 * What was typed for a `cellValue` rule: a formula, a number (`15%`, `$1,200`, a date) or text.
 * With an explicit locale, numbers and formulas are read the way its readers write them
 * (tr `1,5`, `%15`, `₺1.200`, `30.11.2026`, `=EĞER(A1>0;1;2)`).
 */
function operandFrom(text: string, missing: Message, l10n: Localization): ConditionalOperand {
  const trimmed = text.trim();
  if (trimmed === '') throw new TypeError(l10n.t(missing));
  if (trimmed.startsWith('=')) return formulaFrom(trimmed, l10n);
  if (l10n.explicit) {
    const parsed = parseLocalInput(trimmed, l10n.locale);
    // Text the locale reads as text but that would be read as a number (tr `1.5`) stays a text formula
    if (parsed) return parsed.value.startsWith('=') ? parsed.value : Number(parsed.value);
    const num = Number(trimmed);
    return Number.isFinite(num) ? num : trimmed;
  }
  const num = Number(trimmed);
  if (Number.isFinite(num)) return num;
  const parsed = parseInput(trimmed);
  return parsed ? Number(parsed.value) : trimmed;
}

function styleFrom(draft: Draft): ConditionalFormatStyle {
  if (draft.stylePreset !== 'custom') return { ...HIGHLIGHT_STYLES[draft.stylePreset] };
  const style: ConditionalFormatStyle = {};
  if (draft.bold) style.bold = true;
  if (draft.italic) style.italic = true;
  if (draft.underline) style.underline = true;
  if (draft.strikethrough) style.strikethrough = true;
  if (draft.useTextColor) style.textColor = draft.textColor;
  if (draft.useFill) style.backgroundColor = draft.fillColor;
  return style;
}

/**
 * The condition the form describes. Settings the form has no fields for
 * (custom thresholds, icon labels) are carried over from `original` when the
 * rule keeps its type.
 */
function conditionFrom(
  draft: Draft,
  original: ConditionalFormatCondition | undefined,
  l10n: Localization
): ConditionalFormatCondition {
  const m = l10n.strings.conditionalDialog;
  switch (draft.kind) {
    case 'cellValue': {
      const value = operandFrom(draft.value, m.errorValue, l10n);
      if (draft.comparison === 'between' || draft.comparison === 'notBetween') {
        return {
          type: 'cellValue',
          operator: draft.comparison,
          value,
          value2: operandFrom(draft.value2, m.errorValue2, l10n),
        };
      }
      return { type: 'cellValue', operator: draft.comparison, value };
    }
    case 'text':
      if (draft.text === '') throw new TypeError(l10n.t(m.errorText));
      return { type: 'text', operator: draft.textOperator, text: draft.text };
    case 'date':
      return { type: 'date', period: draft.period };
    case 'top':
    case 'bottom': {
      const rank = Number(draft.rank);
      if (!Number.isInteger(rank) || rank < 1 || (draft.percent && rank > 100)) {
        throw new TypeError(l10n.t(draft.percent ? m.errorPercent : m.errorRank));
      }
      return { type: draft.kind, rank, percent: draft.percent };
    }
    case 'aboveAverage':
    case 'belowAverage':
      return { type: draft.kind, orEqual: draft.orEqual };
    case 'formula':
      if (draft.formula.trim() === '' || draft.formula.trim() === '=') throw new TypeError(l10n.t(m.errorFormula));
      if (l10n.explicit) {
        const typed = draft.formula.trim();
        return { type: 'formula', formula: formulaFrom(typed.startsWith('=') ? typed : `=${typed}`, l10n) };
      }
      return { type: 'formula', formula: draft.formula };
    case 'colorScale': {
      const kept = original?.type === 'colorScale' ? original : undefined;
      const scale: ConditionalFormatCondition = {
        type: 'colorScale',
        min: { ...(kept?.min ?? { type: 'min' }), color: draft.minColor },
        max: { ...(kept?.max ?? { type: 'max' }), color: draft.maxColor },
      };
      if (draft.threeColors) {
        scale.mid = { ...(kept?.mid ?? { type: 'percentile', value: 50 }), color: draft.midColor };
      }
      return scale;
    }
    case 'dataBar': {
      const bar: ConditionalFormatCondition = { ...(original?.type === 'dataBar' ? original : {}), type: 'dataBar' };
      if (draft.customBarColor) bar.color = draft.barColor;
      else delete bar.color;
      bar.showValue = draft.showValue;
      return bar;
    }
    case 'iconSet': {
      // Thresholds and labels belong to one icon set: drop them when it changes
      const kept = original?.type === 'iconSet' && original.icons === draft.icons ? original : {};
      return { ...kept, type: 'iconSet', icons: draft.icons, reverse: draft.reverse, showValue: draft.showValue };
    }
    default:
      return { type: draft.kind };
  }
}

/**
 * `<y11n-conditional-format-dialog>` -- The rule manager of `<y11n-spreadsheet>`:
 * a modal dialog that lists the conditional-format rules in priority order
 * (edit, reorder, delete, stop-if-true) and has a form to add or change one.
 *
 * It holds no rules itself. The spreadsheet passes them in and applies the
 * changes it asks for:
 *
 * @fires cf-save - A rule was added (`id: null`) or changed
 * @fires cf-remove - Delete a rule (`detail.id`)
 * @fires cf-move - Move a rule to another position
 * @fires cf-close - The dialog was dismissed
 */
@customElement('y11n-conditional-format-dialog')
export class Y11nConditionalFormatDialog extends LitElement implements Follows {
  /** The rules in priority order */
  @property({ attribute: false }) rules: readonly ConditionalFormatRule[] = [];
  /** The grid's selection: the range a new rule starts with */
  @property({ attribute: false }) selection: SelectionRange = { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } };
  /** Grid size, to check ranges against */
  @property({ type: Number }) rows = 100;
  @property({ type: Number }) cols = 26;
  /** When true, rules can be looked at but not changed */
  @property({ type: Boolean, attribute: 'read-only', reflect: true }) readOnly = false;
  /** Outcome of the last change, announced from inside the dialog */
  @property({ type: String }) status = '';
  /** Messages, and the locale typed values and formulas are read and shown in */
  @property({ attribute: false }) l10n: Localization = DEFAULT_LOCALIZATION;

  @state() private _draft: Draft | null = null;
  @state() private _error = '';
  private _pendingFocus: { selector: string; fallback: string } | null = null;

  static styles = [
    conditionalIconStyles,
    css`
    :host {
      position: absolute;
      top: 8px;
      left: 50%;
      transform: translateX(-50%);
      z-index: 20;
      display: block;
      box-sizing: border-box;
      width: min(540px, calc(100% - 16px));
      max-height: calc(100% - 16px);
      overflow: auto;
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

    .dialog,
    form {
      display: flex;
      flex-direction: column;
      gap: 8px;
    }

    .dialog {
      padding: 10px;
    }

    h2 {
      margin: 0;
      font-size: 14px;
      font-weight: 600;
    }

    ol {
      display: flex;
      flex-direction: column;
      gap: 6px;
      margin: 0;
      padding: 0;
      list-style: none;
    }

    li {
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      gap: 6px 8px;
      padding: 6px;
      border: 1px solid var(--ls-border-color, #e0e0e0);
      border-radius: 3px;
    }

    .rule-main {
      display: flex;
      flex: 1 1 180px;
      align-items: center;
      gap: 8px;
      min-width: 0;
    }

    .rule-text {
      display: flex;
      flex-direction: column;
      min-width: 0;
    }

    .rule-desc {
      overflow-wrap: anywhere;
    }

    .rule-range,
    .hint,
    .empty {
      font-size: 12px;
      color: var(--ls-find-status-color, #555);
    }

    .rule-actions {
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      gap: 4px;
    }

    .swatch {
      position: relative;
      flex: 0 0 auto;
      display: inline-flex;
      align-items: center;
      justify-content: center;
      width: 44px;
      height: 22px;
      overflow: hidden;
      border: 1px solid var(--ls-border-color, #e0e0e0);
      border-radius: 2px;
    }

    .swatch-bar {
      position: absolute;
      inset: 3px 30% 3px 3px;
      background: var(--ls-data-bar-color, #8fb8ea);
    }

    .preview {
      align-self: flex-start;
      padding: 3px 12px;
      border: 1px solid var(--ls-border-color, #e0e0e0);
      border-radius: 2px;
    }

    .field {
      display: flex;
      flex-direction: column;
      gap: 2px;
    }

    .row {
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      gap: 6px 10px;
    }

    .check {
      display: inline-flex;
      align-items: center;
      gap: 5px;
      cursor: pointer;
    }

    fieldset {
      display: flex;
      flex-direction: column;
      gap: 6px;
      margin: 0;
      padding: 6px 8px;
      border: 1px solid var(--ls-border-color, #e0e0e0);
      border-radius: 3px;
    }

    input[type='text'],
    input[type='number'],
    select {
      min-height: 26px;
      padding: 2px 6px;
      font: inherit;
      color: inherit;
      background: var(--ls-editor-bg, #fff);
      border: 1px solid var(--ls-border-color, #e0e0e0);
      border-radius: 3px;
    }

    input[type='number'] {
      width: 6em;
    }

    input[type='color'] {
      width: 36px;
      height: 26px;
      padding: 1px;
      background: var(--ls-editor-bg, #fff);
      border: 1px solid var(--ls-border-color, #e0e0e0);
      border-radius: 3px;
    }

    button {
      min-height: 26px;
      padding: 2px 8px;
      font: inherit;
      color: inherit;
      background: transparent;
      border: 1px solid var(--ls-border-color, #e0e0e0);
      border-radius: 3px;
      cursor: pointer;
    }

    button:hover:not(:disabled):not([aria-disabled='true']) {
      background: var(--ls-header-bg, #f3f3f3);
    }

    button.primary {
      color: #fff;
      background: var(--ls-filter-active-color, #1a73e8);
      border-color: var(--ls-filter-active-color, #1a73e8);
    }

    button.primary:hover:not(:disabled) {
      background: var(--ls-filter-active-color, #1a73e8);
      filter: brightness(0.92);
    }

    button:disabled,
    button[aria-disabled='true'] {
      opacity: 0.5;
      cursor: default;
    }

    button:focus-visible,
    input:focus-visible,
    select:focus-visible {
      outline: var(--ls-focus-ring, 2px solid #1a73e8);
      outline-offset: 1px;
    }

    .buttons {
      display: flex;
      justify-content: flex-end;
      gap: 6px;
    }

    .status {
      min-height: 1.2em;
      font-size: 12px;
      color: var(--ls-find-status-color, #555);
    }

    .error {
      padding: 4px 8px;
      color: var(--ls-validation-color, #8a1c12);
      background: var(--ls-validation-bg, #fdecea);
      border: 1px solid var(--ls-validation-border, #d93025);
      border-radius: 3px;
    }

    .icons {
      display: inline-flex;
      align-items: center;
      gap: 4px;
    }

    @media (forced-colors: active) {
      .swatch-bar {
        forced-color-adjust: none;
        background: CanvasText;
      }
    }
  `,
  ];

  /** Move focus into the dialog: the first field of the form, or the list's New rule button. */
  focusInitial(): void {
    const root = this.renderRoot;
    const target = this._draft
      ? root.querySelector<HTMLElement>('#cf-range')
      : (root.querySelector<HTMLElement>('#cf-new:not(:disabled)') ?? root.querySelector<HTMLElement>('#cf-close'));
    target?.focus();
  }

  /** A message of the dialog as text. */
  private _t(key: DialogMessage, params?: Record<string, string | number>): string {
    return this.l10n.t(this.l10n.strings.conditionalDialog[key], params);
  }

  private _emit<T>(name: string, detail?: T): void {
    this.dispatchEvent(new CustomEvent<T>(name, { detail, bubbles: true, composed: true }));
  }

  /**
   * Focus an element once the dialog has re-rendered. A change is applied by
   * the spreadsheet, which then passes new rules in: only after that update
   * are the rows in their final place (a row that moves loses focus).
   */
  private _focusAfterUpdate(selector: string, fallback = '#cf-new'): void {
    this._pendingFocus = { selector, fallback };
    this.requestUpdate();
  }

  /** What has the focus while it is drawn again */
  private _focused: Element | null | undefined;

  protected update(changed: PropertyValues): void {
    this._focused = this.shadowRoot?.activeElement;
    super.update(changed);
  }

  protected updated(changed: PropertyValues): void {
    const pending = this._pendingFocus;
    if (!pending && changed.has('readOnly') && lostControl(this._focused)) this.focusInitial();
    if (!pending) return;
    this._pendingFocus = null;
    const root = this.renderRoot;
    (root.querySelector<HTMLElement>(pending.selector) ?? root.querySelector<HTMLElement>(pending.fallback))?.focus();
  }

  private _handleKeydown(e: KeyboardEvent): void {
    // Keys typed in the dialog are not grid shortcuts
    e.stopPropagation();
    if (e.key === 'Escape') {
      e.preventDefault();
      if (this._draft) this._closeForm();
      else this._emit('cf-close');
    } else if (e.key === 'Tab') {
      // Modal: keep focus inside
      const focusables = [
        ...this.renderRoot.querySelectorAll<HTMLElement>('button:not(:disabled), input:not(:disabled), select:not(:disabled)'),
      ];
      const first = focusables[0];
      const last = focusables[focusables.length - 1];
      const current = (this.renderRoot as ShadowRoot).activeElement;
      if (e.shiftKey && current === first) {
        e.preventDefault();
        last?.focus();
      } else if (!e.shiftKey && current === last) {
        e.preventDefault();
        first?.focus();
      }
    }
  }

  // ─── List ──────────────────────────────────────────────

  private _openForm(rule: ConditionalFormatRule | null): void {
    if (this.readOnly) return;
    this._draft = draftFor(rule, this.selection, this.l10n);
    this._error = '';
    this._focusAfterUpdate('#cf-range');
  }

  private _closeForm(): void {
    const id = this._draft?.id;
    this._draft = null;
    this._error = '';
    this._focusAfterUpdate(id ? `[data-rule="${id}"][data-action="edit"]` : '#cf-new');
  }

  private _move(rule: ConditionalFormatRule, index: number, delta: number): void {
    const target = index + delta;
    if (this.readOnly || target < 0 || target >= this.rules.length) return;
    this._emit<ConditionalFormatMoveDetail>('cf-move', { id: rule.id, index: target });
    // The button moved with its rule; at either end, the opposite button still works
    const action = target === 0 ? 'down' : target === this.rules.length - 1 ? 'up' : delta < 0 ? 'up' : 'down';
    this._focusAfterUpdate(`[data-rule="${rule.id}"][data-action="${action}"]`);
  }

  private _remove(rule: ConditionalFormatRule, index: number): void {
    if (this.readOnly) return;
    const neighbor = this.rules[index + 1] ?? this.rules[index - 1];
    this._emit('cf-remove', { id: rule.id });
    this._focusAfterUpdate(neighbor ? `[data-rule="${neighbor.id}"][data-action="edit"]` : '#cf-new');
  }

  private _toggleStop(rule: ConditionalFormatRule, stopIfTrue: boolean): void {
    if (this.readOnly) return;
    const { id, ...rest } = rule;
    this._emit<ConditionalFormatSaveDetail>('cf-save', { id, rule: { ...rest, stopIfTrue } });
  }

  private _renderSwatch(rule: ConditionalFormatRule) {
    const c = rule.condition;
    if (c.type === 'colorScale') {
      const colors = [c.min.color, ...(c.mid ? [c.mid.color] : []), c.max.color].join(', ');
      return html`<span class="swatch" aria-hidden="true" style=${inlineStyle({ background: `linear-gradient(90deg, ${colors})` })}></span>`;
    }
    if (c.type === 'dataBar') {
      return html`<span class="swatch" aria-hidden="true"
        ><span class="swatch-bar" style=${inlineStyle(c.color ? { background: c.color } : {})}></span
      ></span>`;
    }
    if (c.type === 'iconSet') {
      const top = iconSetLabels(c.icons).length - 1;
      return html`<span class="swatch" aria-hidden="true">${conditionalIcon(c.icons, c.reverse ? 0 : top)}</span>`;
    }
    return html`<span class="swatch" aria-hidden="true" style=${inlineStyle(styleCss(rule.format))}>Aa</span>`;
  }

  /** A rule as the list shows it: its description, and its label when it has one. */
  private _ruleDescription(rule: ConditionalFormatRule): string {
    const description = capitalize(describeCondition(rule.condition, this.l10n), this.l10n);
    return rule.label ? this._t('ruleWithLabel', { description, label: rule.label }) : description;
  }

  private _renderList() {
    const count = this.rules.length;
    return html`
      <h2 id="cf-title">${this._t('title')}</h2>
      ${count === 0
        ? html`<p class="empty">${this._t('noRules')}</p>`
        : html`<p class="hint" id="cf-order">${this._t('orderHint')}</p>
            <ol aria-label="${this._t('rulesList')}" aria-describedby="cf-order">
              ${repeat(
                this.rules,
                (rule) => rule.id,
                (rule, i) => {
                  const descId = `cf-desc-${i}`;
                  return html`
                    <li>
                      <div class="rule-main" id="${descId}">
                        ${this._renderSwatch(rule)}
                        <span class="rule-text">
                          <span class="rule-desc">${this._ruleDescription(rule)}</span>
                          <span class="rule-range">${rangeToA1(rule.range)}</span>
                        </span>
                      </div>
                      <div class="rule-actions">
                        ${isGraphicCondition(rule.condition)
                          ? nothing
                          : html`<label class="check">
                              <input
                                type="checkbox"
                                data-rule="${rule.id}"
                                data-action="stop"
                                aria-describedby="${descId}"
                                .checked=${!!rule.stopIfTrue}
                                ?disabled=${this.readOnly}
                                @change="${(e: Event) => this._toggleStop(rule, (e.target as HTMLInputElement).checked)}"
                              />
                              <span>${this._t('stopIfTrue')}</span>
                            </label>`}
                        <button
                          type="button"
                          data-rule="${rule.id}"
                          data-action="edit"
                          aria-describedby="${descId}"
                          ?disabled=${this.readOnly}
                          @click="${() => this._openForm(rule)}"
                        >${this._t('edit')}</button>
                        <button
                          type="button"
                          data-rule="${rule.id}"
                          data-action="up"
                          aria-label="${this._t('moveUp')}"
                          aria-describedby="${descId}"
                          title="${this._t('moveUp')}"
                          aria-disabled="${this.readOnly || i === 0}"
                          @click="${() => this._move(rule, i, -1)}"
                        ><span aria-hidden="true">&#x2191;</span></button>
                        <button
                          type="button"
                          data-rule="${rule.id}"
                          data-action="down"
                          aria-label="${this._t('moveDown')}"
                          aria-describedby="${descId}"
                          title="${this._t('moveDown')}"
                          aria-disabled="${this.readOnly || i === count - 1}"
                          @click="${() => this._move(rule, i, 1)}"
                        ><span aria-hidden="true">&#x2193;</span></button>
                        <button
                          type="button"
                          data-rule="${rule.id}"
                          data-action="delete"
                          aria-describedby="${descId}"
                          ?disabled=${this.readOnly}
                          @click="${() => this._remove(rule, i)}"
                        >${this._t('delete')}</button>
                      </div>
                    </li>
                  `;
                }
              )}
            </ol>`}
      <div class="status" role="status">${this.status}</div>
      <div class="buttons">
        <button
          id="cf-new"
          type="button"
          class="primary"
          ?disabled=${this.readOnly}
          @click="${() => this._openForm(null)}"
        >${this._t('newRule')}</button>
        <button id="cf-close" type="button" @click="${() => this._emit('cf-close')}">${this._t('close')}</button>
      </div>
    `;
  }

  // ─── Form ──────────────────────────────────────────────

  follow(move: MoveText): void {
    const { _draft: draft } = this;
    if (!draft) return;
    const { range, value, value2, formula } = draft;
    const of = { at: parseA1Range(range) };
    followTyped(this.shadowRoot!, () => this.updateComplete, () =>
      // What a cell is compared with is text (`Q4`) unless it starts with `=` (`operandFrom()`), like what it contains
      this._set({ range: move(range, 'cells'), value: move(value, 'text', of), value2: move(value2, 'text', of), formula: move(formula, 'formula', of) })
    );
  }

  private _set(changes: Partial<Draft>): void {
    if (this._draft) this._draft = { ...this._draft, ...changes };
  }

  private _text(key: keyof Draft) {
    return (e: Event) => this._set({ [key]: (e.target as HTMLInputElement).value } as Partial<Draft>);
  }

  private _checked(key: keyof Draft) {
    return (e: Event) => this._set({ [key]: (e.target as HTMLInputElement).checked } as Partial<Draft>);
  }

  private _handleSubmit(e: Event): void {
    e.preventDefault();
    const draft = this._draft;
    if (!draft || this.readOnly) return;
    try {
      const range = parseA1Range(draft.range);
      if (!range) throw new TypeError(this._t('errorRange'));
      if (range.end.row >= this.rows || range.end.col >= this.cols) {
        throw new TypeError(this._t('errorOutsideGrid'));
      }
      const original = this.rules.find((r) => r.id === draft.id);
      const condition = conditionFrom(draft, original?.condition, this.l10n);
      const rule: ConditionalFormatRuleInput = { range, condition };
      if (!isGraphicCondition(condition)) {
        rule.format = styleFrom(draft);
        rule.stopIfTrue = draft.stopIfTrue;
      }
      if (draft.label.trim() !== '') rule.label = draft.label;
      // Report anything else that is wrong with it here, not after the dialog closed
      normalizeConditionalRule(rule, draft.id ?? 'new');
      this._emit<ConditionalFormatSaveDetail>('cf-save', { id: draft.id, rule });
      this._closeForm();
    } catch (err) {
      this._error = (err as Error).message.replace(/^conditional format: /, '');
    }
  }

  private _renderCondition(draft: Draft) {
    switch (draft.kind) {
      case 'cellValue': {
        const two = draft.comparison === 'between' || draft.comparison === 'notBetween';
        return html`
          <div class="row">
            <label class="field">
              <span>${this._t('cellValueIs')}</span>
              <select id="cf-comparison" @change="${this._text('comparison')}">
                ${COMPARISONS.map(
                  (value) => html`<option value="${value}" ?selected=${draft.comparison === value}>${this._t(value)}</option>`
                )}
              </select>
            </label>
            <label class="field">
              <span>${this._t(two ? 'firstValue' : 'value')}</span>
              <input id="cf-value" type="text" autocomplete="off" .value="${draft.value}" @input="${this._text('value')}" />
            </label>
            ${two
              ? html`<label class="field">
                  <span>${this._t('secondValue')}</span>
                  <input id="cf-value2" type="text" autocomplete="off" .value="${draft.value2}" @input="${this._text('value2')}" />
                </label>`
              : nothing}
          </div>
          <span class="hint">${this._t('valueHint')}</span>
        `;
      }
      case 'text':
        return html`
          <div class="row">
            <label class="field">
              <span>${this._t('cellText')}</span>
              <select id="cf-text-operator" @change="${this._text('textOperator')}">
                ${TEXT_OPERATORS.map(
                  (value) => html`<option value="${value}" ?selected=${draft.textOperator === value}>${this._t(value)}</option>`
                )}
              </select>
            </label>
            <label class="field">
              <span>${this._t('text')}</span>
              <input id="cf-text" type="text" autocomplete="off" .value="${draft.text}" @input="${this._text('text')}" />
            </label>
          </div>
        `;
      case 'date':
        return html`
          <label class="field">
            <span>${this._t('dateIs')}</span>
            <select id="cf-period" @change="${this._text('period')}">
              ${(Object.keys(DATE_PERIOD_TEXT) as ConditionalDatePeriod[]).map(
                (value) =>
                  html`<option value="${value}" ?selected=${draft.period === value}>${datePeriodText(value, this.l10n)}</option>`
              )}
            </select>
          </label>
        `;
      case 'top':
      case 'bottom':
        return html`
          <div class="row">
            <label class="field">
              <span>${this._t(draft.kind === 'top' ? 'topCount' : 'bottomCount')}</span>
              <input id="cf-rank" type="number" min="1" step="1" .value="${draft.rank}" @input="${this._text('rank')}" />
            </label>
            <label class="check">
              <input id="cf-percent" type="checkbox" .checked=${draft.percent} @change="${this._checked('percent')}" />
              <span>${this._t('percentOfRange')}</span>
            </label>
          </div>
        `;
      case 'aboveAverage':
      case 'belowAverage':
        return html`
          <label class="check">
            <input id="cf-or-equal" type="checkbox" .checked=${draft.orEqual} @change="${this._checked('orEqual')}" />
            <span>${this._t('includeAverage')}</span>
          </label>
        `;
      case 'formula': {
        const first = parseA1Range(draft.range);
        return html`
          <label class="field">
            <span>${this._t('formulaField')}</span>
            <input
              id="cf-formula"
              type="text"
              autocomplete="off"
              spellcheck="false"
              aria-describedby="cf-formula-hint"
              .value="${draft.formula}"
              @input="${this._text('formula')}"
            />
          </label>
          <span class="hint" id="cf-formula-hint">${first
            ? this._t('formulaHintAt', { cell: rangeToA1({ start: first.start, end: first.start }) })
            : this._t('formulaHint')}</span>
        `;
      }
      case 'colorScale':
        return html`
          <label class="check">
            <input id="cf-three" type="checkbox" .checked=${draft.threeColors} @change="${this._checked('threeColors')}" />
            <span>${this._t('useMidpoint')}</span>
          </label>
          <div class="row">
            <label class="check">
              <input
                id="cf-min-color"
                type="color"
                .value="${colorInputValue(draft.minColor, '#f8696b')}"
                @input="${this._text('minColor')}"
              />
              <span>${this._t('lowest')}</span>
            </label>
            ${draft.threeColors
              ? html`<label class="check">
                  <input
                    id="cf-mid-color"
                    type="color"
                    .value="${colorInputValue(draft.midColor, '#ffeb84')}"
                    @input="${this._text('midColor')}"
                  />
                  <span>${this._t('midpoint')}</span>
                </label>`
              : nothing}
            <label class="check">
              <input
                id="cf-max-color"
                type="color"
                .value="${colorInputValue(draft.maxColor, '#63be7b')}"
                @input="${this._text('maxColor')}"
              />
              <span>${this._t('highest')}</span>
            </label>
          </div>
          <span class="hint">${this._t('scaleHint')}</span>
        `;
      case 'dataBar':
        return html`
          <div class="row">
            <label class="check">
              <input
                id="cf-bar-custom"
                type="checkbox"
                .checked=${draft.customBarColor}
                @change="${this._checked('customBarColor')}"
              />
              <span>${this._t('customBarColor')}</span>
            </label>
            ${draft.customBarColor
              ? html`<label class="check">
                  <input
                    id="cf-bar-color"
                    type="color"
                    .value="${colorInputValue(draft.barColor, DEFAULT_BAR_COLOR)}"
                    @input="${this._text('barColor')}"
                  />
                  <span>${this._t('barColor')}</span>
                </label>`
              : nothing}
          </div>
          <label class="check">
            <input id="cf-show-value" type="checkbox" .checked=${draft.showValue} @change="${this._checked('showValue')}" />
            <span>${this._t('showValueBar')}</span>
          </label>
        `;
      case 'iconSet': {
        const labels = iconSetLabels(draft.icons, this.l10n);
        const order = labels.map((_, i) => (draft.reverse ? labels.length - 1 - i : i));
        return html`
          <div class="row">
            <label class="field">
              <span>${this._t('icons')}</span>
              <select id="cf-icons" @change="${this._text('icons')}">
                ${(Object.keys(ICON_SET_NAMES) as ConditionalIconSetName[]).map(
                  (value) =>
                    html`<option value="${value}" ?selected=${draft.icons === value}>${iconSetName(value, this.l10n)}</option>`
                )}
              </select>
            </label>
            <span class="icons" role="img" aria-label="${this._t('iconOrder', { icons: order.map((i) => labels[i]).join(', ') })}">
              ${order.map((i) => conditionalIcon(draft.icons, i))}
            </span>
          </div>
          <label class="check">
            <input id="cf-reverse" type="checkbox" .checked=${draft.reverse} @change="${this._checked('reverse')}" />
            <span>${this._t('reverseIcons')}</span>
          </label>
          <label class="check">
            <input id="cf-show-value" type="checkbox" .checked=${draft.showValue} @change="${this._checked('showValue')}" />
            <span>${this._t('showValueIcon')}</span>
          </label>
        `;
      }
      default:
        return nothing;
    }
  }

  private _renderStyle(draft: Draft) {
    const custom = draft.stylePreset === 'custom';
    return html`
      <fieldset>
        <legend>${this._t('format')}</legend>
        <div class="row">
          <label class="field">
            <span>${this._t('style')}</span>
            <select id="cf-style" @change="${this._text('stylePreset')}">
              ${STYLE_PRESETS.map(
                ([value, key]) => html`<option value="${value}" ?selected=${draft.stylePreset === value}>${this._t(key)}</option>`
              )}
            </select>
          </label>
          <span class="preview" aria-hidden="true" style=${inlineStyle(styleCss(styleFrom(draft)))}>AaBbCc 123</span>
        </div>
        ${custom
          ? html`
              <div class="row">
                <label class="check">
                  <input id="cf-bold" type="checkbox" .checked=${draft.bold} @change="${this._checked('bold')}" />
                  <span>${this._t('bold')}</span>
                </label>
                <label class="check">
                  <input id="cf-italic" type="checkbox" .checked=${draft.italic} @change="${this._checked('italic')}" />
                  <span>${this._t('italic')}</span>
                </label>
                <label class="check">
                  <input id="cf-underline" type="checkbox" .checked=${draft.underline} @change="${this._checked('underline')}" />
                  <span>${this._t('underline')}</span>
                </label>
                <label class="check">
                  <input
                    id="cf-strikethrough"
                    type="checkbox"
                    .checked=${draft.strikethrough}
                    @change="${this._checked('strikethrough')}"
                  />
                  <span>${this._t('strikethrough')}</span>
                </label>
              </div>
              <div class="row">
                <label class="check">
                  <input
                    id="cf-use-text-color"
                    type="checkbox"
                    .checked=${draft.useTextColor}
                    @change="${this._checked('useTextColor')}"
                  />
                  <span>${this._t('textColor')}</span>
                </label>
                <input
                  id="cf-text-color"
                  type="color"
                  aria-label="${this._t('textColor')}"
                  ?disabled=${!draft.useTextColor}
                  .value="${colorInputValue(draft.textColor, '#9c0006')}"
                  @input="${this._text('textColor')}"
                />
                <label class="check">
                  <input id="cf-use-fill" type="checkbox" .checked=${draft.useFill} @change="${this._checked('useFill')}" />
                  <span>${this._t('fillColor')}</span>
                </label>
                <input
                  id="cf-fill-color"
                  type="color"
                  aria-label="${this._t('fillColor')}"
                  ?disabled=${!draft.useFill}
                  .value="${colorInputValue(draft.fillColor, '#ffc7ce')}"
                  @input="${this._text('fillColor')}"
                />
              </div>
            `
          : nothing}
        <label class="check">
          <input id="cf-stop" type="checkbox" .checked=${draft.stopIfTrue} @change="${this._checked('stopIfTrue')}" />
          <span>${this._t('stopIfTrueLong')}</span>
        </label>
      </fieldset>
    `;
  }

  /** What is read with a cell when the label field is left empty, as a sentence for the hint. */
  private _defaultLabelHint(draft: Draft): string {
    const l10n = this.l10n;
    const m = l10n.strings.conditional;
    try {
      const condition = conditionFrom(draft, undefined, l10n);
      if (condition.type === 'colorScale' || condition.type === 'dataBar') {
        const label = l10n.t(condition.type === 'colorScale' ? m.colorScale : m.dataBar);
        const example = l10n.t(m.position, { label, percent: 40 });
        return this._t(condition.type === 'colorScale' ? 'defaultLabelScale' : 'defaultLabelBar', { label, example });
      }
      if (condition.type === 'iconSet') {
        const labels = iconSetLabels(condition.icons, l10n);
        return this._t('defaultLabelIcon', { icon: labels[labels.length - 1] });
      }
      return this._t('defaultLabel', { description: describeCondition(condition, l10n) });
    } catch {
      // The form isn't filled in far enough to say
      return '';
    }
  }

  private _renderForm(draft: Draft) {
    const graphic = draft.kind === 'colorScale' || draft.kind === 'dataBar' || draft.kind === 'iconSet';
    const fallback = this._defaultLabelHint(draft);
    return html`
      <h2 id="cf-title">${this._t(draft.id ? 'editRuleTitle' : 'newRuleTitle')}</h2>
      <form novalidate @submit="${this._handleSubmit}">
        <label class="field">
          <span>${this._t('appliesTo')}</span>
          <input
            id="cf-range"
            type="text"
            autocomplete="off"
            spellcheck="false"
            .value="${draft.range}"
            @input="${this._text('range')}"
          />
        </label>
        <label class="field">
          <span>${this._t('ruleType')}</span>
          <select id="cf-kind" @change="${this._text('kind')}">
            ${KIND_GROUPS.map(
              ([group, kinds]) => html`<optgroup label="${this._t(group)}">
                ${kinds.map(([value, key]) => html`<option value="${value}" ?selected=${draft.kind === value}>${this._t(key)}</option>`)}
              </optgroup>`
            )}
          </select>
        </label>
        ${this._renderCondition(draft)}
        ${graphic ? nothing : this._renderStyle(draft)}
        <label class="field">
          <span>${this._t('labelField')}</span>
          <input
            id="cf-label"
            type="text"
            autocomplete="off"
            aria-describedby="cf-label-hint"
            .value="${draft.label}"
            @input="${this._text('label')}"
          />
        </label>
        <span class="hint" id="cf-label-hint">${this._t('labelHint')}${fallback ? ` ${fallback}` : ''}</span>
        ${this._error ? html`<div class="error" role="alert">${this._error}</div>` : nothing}
        <div class="buttons">
          <button id="cf-save" type="submit" class="primary">${this._t(draft.id ? 'save' : 'addRule')}</button>
          <button id="cf-cancel" type="button" @click="${this._closeForm}">${this._t('cancel')}</button>
        </div>
      </form>
    `;
  }

  protected render() {
    return html`
      <div
        class="dialog"
        role="dialog"
        aria-modal="true"
        aria-labelledby="cf-title"
        lang="${this.l10n.explicit ? this.l10n.tag : nothing}"
        @keydown="${this._handleKeydown}"
        @focusin="${showWhole}"
      >
        ${this._draft ? this._renderForm(this._draft) : this._renderList()}
      </div>
    `;
  }
}

declare global {
  interface HTMLElementTagNameMap {
    'y11n-conditional-format-dialog': Y11nConditionalFormatDialog;
  }
}
