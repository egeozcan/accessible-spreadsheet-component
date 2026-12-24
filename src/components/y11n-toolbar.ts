import { LitElement, html, css, nothing, svg, type TemplateResult } from 'lit';
import { customElement, property, state } from 'lit/decorators.js';
import { live } from 'lit/directives/live.js';
import { inlineStyle } from '../directives/inline-style.js';
import type { CellFormat, ConditionalFormatPreset, NumberFormatOptions, SelectionRange } from '../types.js';
import type { Y11nSpreadsheet } from '../y11n-spreadsheet.js';
import { DEFAULT_LOCALIZATION, resolveLocalization, type Localization, type Message } from '../i18n/messages.js';
import type { SpreadsheetStringsOverride } from '../i18n/strings.js';
import type { ToolbarStrings } from '../i18n/ns/toolbar.js';
import type { BorderPreset } from '../formats/borders.js';
import { BORDER_MENU, FONTS, borderIcon } from './format/pickers.js';
import type { FormatTab } from './y11n-format-dialog.js';

/**
 * What the Conditional formatting menu asks for: a one-step rule for the
 * selection, clearing the selection's rules, or opening the rule manager.
 */
export type ConditionalFormatMenuAction = ConditionalFormatPreset | 'clear' | 'manage';

/** Detail for the `conditional-format-action` event dispatched by the toolbar. */
export interface ConditionalFormatActionDetail {
  action: ConditionalFormatMenuAction;
}

/** Detail for the `format-action` custom event dispatched by the toolbar. */
export interface FormatActionDetail {
  /** The formatting action to perform */
  action:
    | 'bold'
    | 'italic'
    | 'underline'
    | 'strikethrough'
    | 'textColor'
    | 'backgroundColor'
    | 'textAlign'
    | 'verticalAlign'
    | 'wrap'
    | 'fontFamily'
    | 'fontSize'
    | 'borders'
    | 'numberFormat'
    | 'clearFormat';
  /**
   * The new value for the action: true/false for toggles, a color, an
   * alignment, a font (undefined for the grid's own), a font size, for
   * `borders` a preset (`'all'`, `'none'`, `'bottom'`, ...), or for
   * `numberFormat` the format (undefined for General). Except for the four
   * text-style toggles, `borders` and `clearFormat`, `{ [action]: value }` is
   * a `CellFormat`.
   */
  value?: string | number | boolean | NumberFormatOptions;
}

/**
 * What the toolbar's other controls ask for. Each one is something
 * `<y11n-spreadsheet>` has a method for (see `toolbar-action` in the README).
 */
export type ToolbarAction =
  | 'undo'
  | 'redo'
  | 'cut'
  | 'copy'
  | 'paste'
  | 'pasteSpecial'
  | 'formatCells'
  | 'decreaseDecimals'
  | 'increaseDecimals'
  | 'mergeCenter'
  | 'mergeCells'
  | 'mergeAcross'
  | 'unmerge'
  | 'insertRowAbove'
  | 'insertRowBelow'
  | 'insertColumnLeft'
  | 'insertColumnRight'
  | 'deleteRow'
  | 'deleteColumn'
  | 'autoFit'
  | 'sortAscending'
  | 'sortDescending'
  | 'filter'
  | 'reapplyFilter'
  | 'list'
  | 'autoSum'
  | 'validation'
  | 'comments'
  | 'whatIf'
  | 'table'
  | 'pivotTable'
  | 'chart'
  | 'sparklines'
  | 'slicer'
  | 'freeze'
  | 'freezeFirstRow'
  | 'freezeFirstColumn'
  | 'unfreeze'
  | 'find'
  | 'names';

/** Detail for the `toolbar-action` event dispatched by the toolbar. */
export interface ToolbarActionDetail {
  action: ToolbarAction;
  /** For `formatCells`: the tab of the dialog that is asked for */
  tab?: FormatTab;
}

/** A control of the toolbar: a button, a group of buttons, a select or a menu. */
export type ToolbarItem =
  | 'undo'
  | 'redo'
  | 'cut'
  | 'copy'
  | 'paste'
  | 'pasteSpecial'
  | 'bold'
  | 'italic'
  | 'underline'
  | 'strikethrough'
  | 'fontFamily'
  | 'fontSize'
  | 'textColor'
  | 'backgroundColor'
  | 'borders'
  | 'textAlign'
  | 'verticalAlign'
  | 'wrap'
  | 'merge'
  | 'numberFormat'
  | 'decreaseDecimals'
  | 'increaseDecimals'
  | 'conditionalFormat'
  | 'clearFormat'
  | 'insert'
  | 'delete'
  | 'autoFit'
  | 'sortAscending'
  | 'sortDescending'
  | 'filter'
  | 'reapplyFilter'
  | 'list'
  | 'autoSum'
  | 'validation'
  | 'comments'
  | 'whatIf'
  | 'table'
  | 'pivotTable'
  | 'chart'
  | 'sparklines'
  | 'slicer'
  | 'freeze'
  | 'find'
  | 'names';

/** A named set of toolbar items, usable wherever an item is. */
export type ToolbarGroup =
  | 'history'
  | 'clipboard'
  | 'font'
  | 'alignment'
  | 'number'
  | 'styles'
  | 'cells'
  | 'data'
  | 'objects'
  | 'view';

/** The toolbar's groups and their items, in the order the toolbar shows them by default. */
export const TOOLBAR_GROUPS: Readonly<Record<ToolbarGroup, readonly ToolbarItem[]>> = {
  history: ['undo', 'redo'],
  clipboard: ['cut', 'copy', 'paste', 'pasteSpecial'],
  font: ['bold', 'italic', 'underline', 'strikethrough', 'fontFamily', 'fontSize', 'textColor', 'backgroundColor', 'borders'],
  alignment: ['textAlign', 'verticalAlign', 'wrap', 'merge'],
  number: ['numberFormat', 'decreaseDecimals', 'increaseDecimals'],
  styles: ['conditionalFormat', 'clearFormat'],
  cells: ['insert', 'delete', 'autoFit'],
  data: ['sortAscending', 'sortDescending', 'filter', 'reapplyFilter', 'list', 'autoSum', 'validation', 'whatIf'],
  objects: ['table', 'pivotTable', 'chart', 'sparklines', 'slicer', 'comments'],
  view: ['freeze', 'find', 'names'],
};

/** Every toolbar item, in default order. */
export const TOOLBAR_ITEMS: readonly ToolbarItem[] = Object.values(TOOLBAR_GROUPS).flat();

/** What `items` accepts: items, group names, and `'|'` for a separator. */
export type ToolbarItemSpec = ToolbarItem | ToolbarGroup | '|';

/** The message naming each group (its key in `ToolbarStrings`). */
const GROUP_LABELS: Record<ToolbarGroup, keyof ToolbarStrings> = {
  history: 'groupHistory',
  clipboard: 'groupClipboard',
  font: 'groupFont',
  alignment: 'groupAlignment',
  number: 'groupNumber',
  styles: 'groupStyles',
  cells: 'groupCells',
  data: 'groupData',
  objects: 'groupObjects',
  view: 'groupView',
};

/** A menu item: its action and the message that labels it, or its text; null for a separator. */
type MenuEntry<T extends string> = { action: T; label: keyof ToolbarStrings | { text: string }; disabled?: boolean } | null;

const CONDITIONAL_MENU: Array<MenuEntry<ConditionalFormatMenuAction>> = [
  { action: 'duplicates', label: 'highlightDuplicates' },
  { action: 'unique', label: 'highlightUnique' },
  { action: 'aboveAverage', label: 'highlightAboveAverage' },
  { action: 'belowAverage', label: 'highlightBelowAverage' },
  { action: 'top10', label: 'highlightTop10' },
  { action: 'bottom10', label: 'highlightBottom10' },
  null,
  { action: 'colorScale', label: 'colorScale' },
  { action: 'dataBar', label: 'dataBars' },
  { action: 'iconSet', label: 'iconSet' },
  null,
  { action: 'clear', label: 'clearRules' },
  { action: 'manage', label: 'manageRules' },
];

const INSERT_MENU: Array<MenuEntry<ToolbarAction>> = [
  { action: 'insertRowAbove', label: 'insertRowAbove' },
  { action: 'insertRowBelow', label: 'insertRowBelow' },
  null,
  { action: 'insertColumnLeft', label: 'insertColumnLeft' },
  { action: 'insertColumnRight', label: 'insertColumnRight' },
];

const MERGE_MENU: Array<MenuEntry<ToolbarAction>> = [
  { action: 'mergeCenter', label: 'mergeCenter' },
  { action: 'mergeCells', label: 'mergeCells' },
  { action: 'mergeAcross', label: 'mergeAcross' },
  null,
  { action: 'unmerge', label: 'unmerge' },
];

const DELETE_MENU: Array<MenuEntry<ToolbarAction>> = [
  { action: 'deleteRow', label: 'deleteRow' },
  { action: 'deleteColumn', label: 'deleteColumn' },
];

/**
 * The Number format select: [value, label, format]. The formats are those of
 * Ctrl+Shift+1/3/4/5; with a locale asked for, Currency takes the locale's
 * symbol and Date its pattern (`₺`, `DD.MM.YYYY` in Turkish).
 */
function numberFormats(l10n: Localization): Array<[string, keyof ToolbarStrings, NumberFormatOptions | undefined]> {
  const currency: NumberFormatOptions = { type: 'currency', decimals: 2 };
  if (l10n.explicit) currency.currencySymbol = l10n.locale.currency.symbol;
  return [
    ['general', 'formatGeneral', undefined],
    ['number', 'formatNumber', { type: 'number', decimals: 2, thousandsSep: true }],
    ['currency', 'formatCurrency', currency],
    ['percent', 'formatPercent', { type: 'percent', decimals: 0 }],
    ['scientific', 'formatScientific', { type: 'scientific', decimals: 2 }],
    ['date', 'formatDate', { type: 'date', datePattern: l10n.explicit ? l10n.locale.date.pattern : 'YYYY-MM-DD' }],
  ];
}

/** The message naming each alignment button. */
const ALIGN_LABELS = {
  left: 'alignLeft',
  center: 'alignCenter',
  right: 'alignRight',
  top: 'alignTop',
  middle: 'alignMiddle',
  bottom: 'alignBottom',
} as const satisfies Record<string, keyof ToolbarStrings>;

const FONT_SIZES = [8, 9, 10, 11, 12, 13, 14, 16, 18, 20, 24, 28, 32, 36];

/** Events of the grid after which the toolbar's state may be out of date. */
const SYNC_EVENTS = [
  'selection-change',
  'format-change',
  'cell-change',
  'data-change',
  'history-change',
  'filter-change',
  'freeze-change',
  'structure-change',
  'sheet-change',
  'protection-change',
  'table-change',
  'pivot-change',
  'chart-change',
  'slicer-change',
  'merge-change',
  'workbook-load',
  'locale-change',
];

// Letters and digits in the icons are drawn as paths: text in a button would
// have to be part of its accessible name
const LETTER_A_TOP = 'M1.5 7L3.75 1.5 6 7M2.4 5h2.7';
const LETTER_A_BOTTOM = 'M1.5 14.5L3.75 9 6 14.5M2.4 12.5h2.7';
const LETTER_Z_TOP = 'M1.75 1.75h4l-4 5h4';
const LETTER_Z_BOTTOM = 'M1.75 9.5h4l-4 5h4';
const SORT_ARROW = 'M11.5 2.5v11M9 11l2.5 2.5L14 11';

const ICONS = {
  undo: svg`<path d="M5.5 3.5l-3 3 3 3"/><path d="M2.5 6.5h7a4 4 0 0 1 0 8H6"/>`,
  redo: svg`<path d="M10.5 3.5l3 3-3 3"/><path d="M13.5 6.5h-7a4 4 0 0 0 0 8H10"/>`,
  cut: svg`<circle cx="4.5" cy="12" r="2"/><circle cx="11.5" cy="12" r="2"/><path d="M5.7 10.4L11.5 2M10.3 10.4L4.5 2"/>`,
  copy: svg`<rect x="5.5" y="5.5" width="8" height="9" rx="1"/><path d="M3 11V3a1 1 0 0 1 1-1h6.5"/>`,
  paste: svg`<path d="M5.5 3H4a1 1 0 0 0-1 1v9.5a1 1 0 0 0 1 1h8a1 1 0 0 0 1-1V4a1 1 0 0 0-1-1h-1.5"/><rect x="5.5" y="1.5" width="5" height="3" rx="0.75"/>`,
  pasteSpecial: svg`<path d="M5.5 3H4a1 1 0 0 0-1 1v9.5a1 1 0 0 0 1 1h8a1 1 0 0 0 1-1V4a1 1 0 0 0-1-1h-1.5"/><rect x="5.5" y="1.5" width="5" height="3" rx="0.75"/><path d="M5.5 8h5M5.5 11h3"/>`,
  wrap: svg`<path d="M2 3.5h12M2 8h9.75a2.25 2.25 0 0 1 0 4.5H8.5M2 12.5h3.5"/><path d="M10 11l-1.5 1.5L10 14"/>`,
  left: svg`<path d="M2 4h12M2 8h8M2 12h10" stroke-width="1.75"/>`,
  center: svg`<path d="M2 4h12M4 8h8M3 12h10" stroke-width="1.75"/>`,
  right: svg`<path d="M2 4h12M6 8h8M4 12h10" stroke-width="1.75"/>`,
  top: svg`<path d="M2 2.5h12M8 13.5v-8M5.5 8L8 5.5 10.5 8"/>`,
  middle: svg`<path d="M2 8h12M8 1.5v4M6.5 4L8 5.5 9.5 4M8 14.5v-4M6.5 12L8 10.5 9.5 12"/>`,
  bottom: svg`<path d="M2 13.5h12M8 2.5v8M5.5 8L8 10.5 10.5 8"/>`,
  decreaseDecimals: svg`<path d="M4 7.25h.01" stroke-width="2"/><ellipse cx="8.25" cy="4.5" rx="1.75" ry="2.75" stroke-width="1.25"/><path d="M13 12.5H5.5M8 10l-2.5 2.5L8 15"/>`,
  increaseDecimals: svg`<path d="M2 7.25h.01" stroke-width="2"/><ellipse cx="6" cy="4.5" rx="1.75" ry="2.75" stroke-width="1.25"/><ellipse cx="11.25" cy="4.5" rx="1.75" ry="2.75" stroke-width="1.25"/><path d="M3 12.5h7.5M8 10l2.5 2.5L8 15"/>`,
  conditionalFormat: svg`<path d="M2 3h12v2.5H2zM2 6.75h8v2.5H2zM2 10.5h4.5V13H2z" fill="currentColor" stroke="none"/>`,
  clearFormat: svg`<path d="M3 3h8M7 3v9.5M10.5 10.5l3.5 3.5M14 10.5L10.5 14"/>`,
  merge: svg`<rect x="2" y="3" width="12" height="10" rx="1"/><path d="M4 8h2.75M5.25 6.25L7 8 5.25 9.75M12 8H9.25M10.75 6.25L9 8l1.75 1.75" stroke-width="1.25"/>`,
  insert: svg`<rect x="2" y="2" width="12" height="5" rx="1"/><path d="M8 9.5v5M5.5 12h5"/>`,
  delete: svg`<rect x="2" y="2" width="12" height="5" rx="1"/><path d="M5.75 9.75l4.5 4.5M10.25 9.75l-4.5 4.5"/>`,
  autoFit: svg`<path d="M2 2v12M14 2v12M4.5 8h7M6.5 6l-2 2 2 2M9.5 6l2 2-2 2"/>`,
  sortAscending: svg`<path d="${LETTER_A_TOP}${LETTER_Z_BOTTOM}" stroke-width="1.25"/><path d="${SORT_ARROW}"/>`,
  sortDescending: svg`<path d="${LETTER_Z_TOP}${LETTER_A_BOTTOM}" stroke-width="1.25"/><path d="${SORT_ARROW}"/>`,
  filter: svg`<path d="M2 3h12L9.5 8.5v4l-3 1.5V8.5z"/>`,
  reapplyFilter: svg`<path d="M13.5 8a5.5 5.5 0 1 1-1.6-3.9"/><path d="M13.5 2v3.5H10"/>`,
  list: svg`<path d="M6 4h8M6 8h8M6 12h8"/><path d="M2.5 4h.01M2.5 8h.01M2.5 12h.01" stroke-width="2.25"/>`,
  comments: svg`<path d="M2.5 3h11v8h-6l-3 2.5V11h-2z"/><path d="M5 6h6M5 8.5h4" stroke-width="1.25"/>`,
  validation: svg`<rect x="2" y="3.5" width="12" height="9" rx="1"/><path d="M5 8l2 2 4-4"/>`,
  whatIf: svg`<path d="M4.5 8h3L11 3.5M7.5 8H11M7.5 8l3.5 4.5"/><circle cx="3" cy="8" r="1.5"/><circle cx="12.25" cy="3" r="1.25"/><circle cx="12.25" cy="8" r="1.25"/><circle cx="12.25" cy="13" r="1.25"/>`,
  freeze: svg`<path d="M2.75 2.75h10.5v2.5H2.75zM2.75 6.75h2.5v6.5h-2.5z" fill="currentColor" stroke="none" opacity="0.45"/><rect x="2" y="2" width="12" height="12" rx="1"/><path d="M2 6h12M6 2v12"/>`,
  find: svg`<circle cx="7" cy="7" r="4.5"/><path d="M10.5 10.5L14 14"/>`,
  table: svg`<rect x="2" y="2.5" width="12" height="11" rx="1"/><path d="M2.5 3h11v3h-11z" fill="currentColor" stroke="none"/><path d="M2 9.75h12M6 6v7.5M10 6v7.5" stroke-width="1.25"/>`,
  pivotTable: svg`<rect x="2" y="2.5" width="12" height="11" rx="1"/><path d="M2.5 3h11v3h-7.5v7h-3.5z" fill="currentColor" stroke="none"/><path d="M8.5 11h3V8.25M10 9.5l1.5-1.5L13 9.5" stroke-width="1.25"/>`,
  slicer: svg`<rect x="2" y="2" width="12" height="12" rx="1"/><path d="M4.5 5h7M4.5 8h7M4.5 11h4"/>`,
  chart: svg`<path d="M2 2v12h12"/><path d="M4.5 9h2v5h-2zM8 5h2v9H8zM11.5 7h2v7h-2z" fill="currentColor" stroke="none"/>`,
  sparklines: svg`<rect x="1.5" y="4" width="13" height="8" rx="1"/><path d="M3.5 9.5L6 7l2 2 2.5-3 2 1.5" stroke-width="1.25"/>`,
  names: svg`<path d="M2.5 2.5h5l6 6-5 5-6-6z"/><circle cx="5.5" cy="5.5" r="0.75" fill="currentColor"/>`,
};

const icon = (name: keyof typeof ICONS) => drawing(ICONS[name]);

const drawing = (paths: TemplateResult) => html`<svg
  class="icon"
  viewBox="0 0 16 16"
  width="16"
  height="16"
  aria-hidden="true"
  focusable="false"
  fill="none"
  stroke="currentColor"
  stroke-width="1.5"
  stroke-linecap="round"
  stroke-linejoin="round"
>${paths}</svg>`;

const caret = html`<svg class="caret" viewBox="0 0 10 10" width="8" height="8" aria-hidden="true" focusable="false">
  <path d="M1.5 3.5 5 7l3.5-3.5" fill="none" stroke="currentColor" stroke-width="1.5" />
</svg>`;

/** `<input type="color">` only takes `#rrggbb`. */
const colorInputValue = (color: string, fallback: string) => (/^#[0-9a-f]{6}$/i.test(color) ? color : fallback);

/**
 * `<y11n-toolbar>` -- A toolbar for `<y11n-spreadsheet>`: undo and
 * redo, clipboard, cell formats, number formats, conditional formatting,
 * rows and columns, sorting, filtering, frozen panes, find and names.
 *
 * Point it at a grid and it wires itself: its controls show the state of
 * the selection and act on it.
 *
 * ```html
 * <y11n-toolbar for="sheet"></y11n-toolbar>
 * <y11n-spreadsheet id="sheet"></y11n-spreadsheet>
 * ```
 *
 * (From script: `toolbar.target = sheet`.) `items` chooses the controls and
 * their order: items, group names and `|` for a separator.
 *
 * ```html
 * <y11n-toolbar for="sheet" items="history | bold italic | sortAscending filter"></y11n-toolbar>
 * ```
 *
 * Every control fires an event before it acts: `format-action`,
 * `conditional-format-action` or `toolbar-action`. Call `preventDefault()`
 * to do something else instead. Without a target the toolbar only fires
 * the events and shows what its properties say, so it can be wired by hand.
 *
 * Its labels are in the language of its `locale` (or, without one, of its
 * target grid's `locale`), with `strings` replacing any of them.
 *
 * @fires format-action - A formatting control was used: `{ action, value }`
 * @fires conditional-format-action - An item of the Conditional formatting menu was picked: `{ action }`
 * @fires toolbar-action - Any other control was used: `{ action }`
 */
@customElement('y11n-toolbar')
export class Y11nToolbar extends LitElement {
  // ─── Configuration ─────────────────────────────────────

  /**
   * The controls to show, in order: item names, group names (see
   * `TOOLBAR_GROUPS`) and `'|'` for a separator, as an array or as text with
   * spaces or commas between them (`'history | bold italic'`), which is also
   * how the attribute is written. Not set (or null): everything.
   */
  @property({ type: String }) items: readonly ToolbarItemSpec[] | string | null = null;

  /** The grid to act on and to follow. Takes precedence over `for`. */
  @property({ attribute: false }) target: Y11nSpreadsheet | null = null;

  /** The id of the grid to act on and to follow, looked up next to the toolbar. */
  @property({ type: String, attribute: 'for' }) htmlFor = '';

  /**
   * The toolbar's accessible name. Give each toolbar its own when a page has
   * several. Not set (or null): "Spreadsheet toolbar", in the toolbar's language.
   */
  @property({ type: String }) label: string | null = null;

  /**
   * The language of the toolbar's labels (BCP-47: `'tr'`, `'en-US'`), and the
   * locale its Currency and Date formats take their symbol and pattern from.
   * Not set: the target grid's `locale`; with neither, English and today's formats.
   */
  @property({ type: String }) locale: string | undefined = undefined;

  /** Messages to use instead of the built-in ones (`{ toolbar: { undo: '…' } }`). Not set: the target grid's `strings`. */
  @property({ attribute: false }) strings: SpreadsheetStringsOverride | undefined = undefined;

  // ─── State shown by the controls (set from the target, if there is one) ───

  @property({ type: Boolean }) bold = false;
  @property({ type: Boolean }) italic = false;
  @property({ type: Boolean }) underline = false;
  @property({ type: Boolean }) strikethrough = false;
  /** The selection's text color; empty for none (the swatch then shows the theme's text color) */
  @property({ type: String }) textColor = '#000000';
  /** The selection's fill color; empty for none */
  @property({ type: String }) backgroundColor = '#ffffff';
  @property({ type: String }) textAlign: 'left' | 'center' | 'right' = 'left';
  @property({ type: String }) verticalAlign: 'top' | 'middle' | 'bottom' = 'middle';
  @property({ type: Boolean }) wrap = false;
  /** The selection's font; empty for the grid's own */
  @property({ type: String, attribute: 'font-family' }) fontFamily = '';
  @property({ type: Number }) fontSize = 13;
  /** The selection's number format; undefined for General */
  @property({ attribute: false }) numberFormat: NumberFormatOptions | undefined = undefined;
  /** Disables the controls that change the grid; those that only change the view stay available */
  @property({ type: Boolean, attribute: 'read-only', reflect: true }) readOnly = false;
  /** Whether Undo is available */
  @property({ attribute: false }) canUndo = true;
  /** Whether Redo is available */
  @property({ attribute: false }) canRedo = true;
  /** Whether the sheet has a filter: shown by the Filter button, and needed by Reapply filter */
  @property({ type: Boolean }) filtered = false;
  /** Whether the sheet has frozen rows or columns: needed by Unfreeze panes */
  @property({ type: Boolean }) frozen = false;

  /** Items the target grid does not allow now (`isCommandAllowed()`), such as writing to locked cells */
  @state() private _disallowed: ReadonlySet<string> = new Set();
  /** The borders used last, which the Borders button draws */
  @state() private _borders: BorderPreset = 'bottom';
  /** The menu that is open */
  @state() private _menu: string | null = null;
  /** Whether the open menu is aligned to the right edge of its button (no room on the right) */
  @state() private _menuAtEnd = false;
  /** Whether the open menu is above its button (no room below, as for a toolbar under the grid) */
  @state() private _menuAbove = false;
  /** The target grid's `locale` and `strings`, used where the toolbar has none of its own */
  @state() private _targetLocale: string | undefined = undefined;
  @state() private _targetStrings: SpreadsheetStringsOverride | undefined = undefined;
  /** What the toolbar shows its text in (resolved in `willUpdate`) */
  private _l10n: Localization = DEFAULT_LOCALIZATION;
  private _menuCleanup: (() => void) | null = null;

  /** The control that Tab enters the toolbar on */
  private _tabStop = '';
  /**
   * Whether the control in use was reached with a pointer. A pointer user's
   * keyboard focus belongs in the grid (click Bold, go on typing), so buttons
   * do not take it and a select hands it back; a keyboard or screen reader
   * user's focus stays on the control.
   */
  private _pointer = false;
  private _focusedItem: string | null = null;
  /** Watches for the grid named by `for` while it is not in the document yet */
  private _targetWatch: MutationObserver | null = null;
  private _connected: Y11nSpreadsheet | null = null;
  private _disconnectTarget: (() => void) | null = null;
  private _syncQueued = false;
  private _warned = new Set<string>();

  connectedCallback(): void {
    super.connectedCallback();
    this._attach();
  }

  disconnectedCallback(): void {
    super.disconnectedCallback();
    this._closeMenu(false);
    this._attach();
  }

  protected willUpdate(changed: Map<string, unknown>): void {
    if (changed.has('target') || changed.has('htmlFor')) this._attach();
    if (
      changed.has('locale') ||
      changed.has('strings') ||
      changed.has('_targetLocale') ||
      changed.has('_targetStrings')
    ) {
      this._l10n = resolveLocalization(this.locale || this._targetLocale, this.strings ?? this._targetStrings);
    }
    // The control that has the focus, in case this update disables it
    const focused = (this.renderRoot as ShadowRoot).activeElement as HTMLElement | null;
    // For an item of an open menu: the menu's button
    const control = focused?.closest('.menu')?.parentElement?.querySelector<HTMLElement>('[data-item]') ?? focused;
    this._focusedItem = control?.dataset?.item ?? null;
  }

  protected updated(): void {
    const all = [...this.renderRoot.querySelectorAll<HTMLElement>('[data-item]')];
    const enabled = (el: HTMLElement) => !el.matches(':disabled');

    // A control that was disabled while it had the focus (Undo after the last
    // step, anything when the grid turns read-only) hands the focus to its
    // nearest neighbor, so the keyboard user is not dropped out of the toolbar
    const lost = all.findIndex((el) => el.dataset.item === this._focusedItem && !enabled(el));
    if (lost !== -1) {
      const after = all.slice(lost + 1).filter(enabled);
      const before = all.slice(0, lost).reverse().filter(enabled);
      // In its own group if possible (Redo's heir is Undo, not Cut)
      const group = all[lost].closest('.group');
      const near = (el: HTMLElement) => el.closest('.group') === group;
      const heir = after.find(near) ?? before.find(near) ?? after[0] ?? before[0];
      if (heir) {
        this._tabStop = heir.dataset.item!;
        heir.focus();
      }
    }
    this._focusedItem = null;

    // One control is in the Tab order (the last one used, or the first);
    // the arrow keys move between them
    const controls = all.filter(enabled);
    const stop = controls.find((el) => el.dataset.item === this._tabStop) ?? controls[0];
    for (const el of all) el.tabIndex = el === stop ? 0 : -1;

    // A menu whose button was disabled or removed is closed, not waiting to
    // reopen (after this update: closing it starts another one)
    if (this._menu !== null && !this.renderRoot.querySelector('.menu')) {
      queueMicrotask(() => {
        if (this._menu !== null && !this.renderRoot.querySelector('.menu')) this._closeMenu(false);
      });
    }
  }

  // ─── Styles ────────────────────────────────────────────

  static styles = css`
    :host {
      display: block;
      font-family: var(--ls-font-family, system-ui, -apple-system, sans-serif);
      font-size: var(--ls-font-size, 13px);
      color: var(--ls-text-color, #333);
    }

    .toolbar {
      display: flex;
      align-items: center;
      gap: 2px;
      padding: 4px 8px;
      border-bottom: 1px solid var(--ls-border-color, #e0e0e0);
      background: var(--ls-toolbar-bg, #f8fafc);
      flex-wrap: wrap;
    }

    .group {
      display: inline-flex;
      align-items: center;
      gap: 2px;
    }

    .separator {
      width: 1px;
      height: 20px;
      background: var(--ls-border-color, #e0e0e0);
      margin: 0 4px;
    }

    button {
      display: inline-flex;
      align-items: center;
      justify-content: center;
      min-width: 28px;
      height: 28px;
      padding: 0 4px;
      border: 1px solid transparent;
      border-radius: 4px;
      background: transparent;
      cursor: pointer;
      font: inherit;
      font-size: 13px;
      color: inherit;
    }

    button:hover:not(:disabled) {
      background: var(--ls-toolbar-hover-bg, #e8eaed);
    }

    button[aria-pressed='true'] {
      background: var(--ls-toolbar-active-bg, #d3e3fd);
      border-color: var(--ls-toolbar-active-border, #a8c7fa);
    }

    button:disabled {
      opacity: 0.4;
    }

    /* The press goes to the toolbar, which keeps it from moving the focus */
    button:disabled,
    select:disabled,
    input:disabled {
      pointer-events: none;
    }

    /* Around each control: has the tooltip while the control is disabled */
    .tip {
      display: inline-flex;
    }

    .tip[title] {
      cursor: not-allowed;
    }

    button.bold-btn {
      font-weight: bold;
    }

    button.italic-btn {
      font-style: italic;
    }

    button.underline-btn {
      text-decoration: underline;
    }

    button.strikethrough-btn {
      text-decoration: line-through;
    }

    button.sum-btn {
      font-size: 15px;
    }

    .icon {
      display: block;
    }

    .color-wrapper {
      position: relative;
      display: inline-flex;
      align-items: center;
      border-radius: 4px;
    }

    .color-wrapper:hover:not(.disabled) {
      background: var(--ls-toolbar-hover-bg, #e8eaed);
    }

    .color-wrapper.disabled {
      opacity: 0.4;
    }

    .color-wrapper:focus-within {
      outline: var(--ls-focus-ring, 2px solid #1a73e8);
      outline-offset: 1px;
    }

    .color-wrapper input[type='color'] {
      position: absolute;
      inset: 0;
      opacity: 0;
      width: 100%;
      height: 100%;
      cursor: pointer;
      border: none;
    }

    .color-swatch {
      display: inline-flex;
      flex-direction: column;
      align-items: center;
      justify-content: center;
      min-width: 28px;
      height: 28px;
      padding: 0 4px;
      box-sizing: border-box;
      border: 1px solid transparent;
      border-radius: 4px;
      background: transparent;
      font-size: 13px;
      line-height: 1;
      pointer-events: none;
    }

    .color-swatch .indicator {
      display: block;
      width: 14px;
      height: 3px;
      margin-top: 1px;
      border-radius: 1px;
    }

    .color-swatch .indicator.fill {
      width: 16px;
      height: 16px;
      margin: 0;
      border: 1px solid var(--ls-border-color, #ccc);
      border-radius: 2px;
      box-sizing: border-box;
    }

    .button-group {
      display: inline-flex;
      gap: 0;
    }

    select {
      height: 28px;
      padding: 0 4px;
      border: 1px solid var(--ls-border-color, #e0e0e0);
      border-radius: 4px;
      background: var(--ls-toolbar-input-bg, #fff);
      font: inherit;
      font-size: 12px;
      color: inherit;
      cursor: pointer;
    }

    .font-size-select {
      width: 52px;
    }

    .font-family-select {
      width: 104px;
    }

    .number-format-select {
      width: 96px;
    }

    select:disabled {
      opacity: 0.4;
    }

    .menu-wrapper {
      position: relative;
      display: inline-flex;
    }

    .menu-button {
      gap: 3px;
    }

    .split .menu-button {
      min-width: 24px;
      padding: 0 4px;
    }

    .menu {
      position: absolute;
      top: 100%;
      left: 0;
      z-index: 30;
      display: flex;
      flex-direction: column;
      min-width: 200px;
      margin-top: 2px;
      padding: 4px;
      background: var(--ls-filter-menu-bg, #fff);
      border: 1px solid var(--ls-border-color, #e0e0e0);
      border-radius: 4px;
      box-shadow: var(--ls-editor-shadow, 0 2px 6px rgba(0, 0, 0, 0.2));
    }

    .menu.at-end {
      left: auto;
      right: 0;
    }

    .menu.above {
      top: auto;
      bottom: 100%;
      margin: 0 0 2px;
    }

    .menu button {
      justify-content: flex-start;
      width: 100%;
      padding: 0 8px;
      white-space: nowrap;
    }

    .menu [role='separator'] {
      height: 1px;
      margin: 4px 0;
      background: var(--ls-border-color, #e0e0e0);
    }

    button:focus-visible,
    select:focus-visible {
      outline: var(--ls-focus-ring, 2px solid #1a73e8);
      outline-offset: 1px;
    }

    @media (forced-colors: active) {
      button[aria-pressed='true'],
      button[aria-pressed='true']:hover:not(:disabled) {
        forced-color-adjust: none;
        background: Highlight;
        border-color: Highlight;
        color: HighlightText;
      }

      /* The swatches show a color the user chose: keep it, with an outline that is always visible */
      .color-swatch .indicator {
        forced-color-adjust: none;
        outline: 1px solid ButtonText;
      }

      button:disabled,
      select:disabled {
        opacity: 1;
        color: GrayText;
      }

      .separator,
      .menu [role='separator'] {
        background: CanvasText;
      }
    }
  `;

  // ─── The Target Grid ───────────────────────────────────

  private _findTarget(): Y11nSpreadsheet | null {
    if (this.target) return this.target;
    if (!this.htmlFor) return null;
    const root = this.getRootNode() as Document | ShadowRoot;
    return (root.getElementById?.(this.htmlFor) as Y11nSpreadsheet | null) ?? null;
  }

  /**
   * While the grid is named by `for`, watch the toolbar's document or shadow
   * root: the grid may be added after the toolbar, or replaced by another
   * element with the same id (as a framework's re-render does).
   */
  private _watchForTarget(byId: boolean): void {
    if (!byId) {
      this._targetWatch?.disconnect();
      this._targetWatch = null;
      return;
    }
    if (this._targetWatch || typeof MutationObserver === 'undefined') return;
    this._targetWatch = new MutationObserver(() => this._attach());
    this._targetWatch.observe(this.getRootNode(), { childList: true, subtree: true });
  }

  /** Follow the target grid (or stop, when there is none or the toolbar left the document). */
  private _attach(): Y11nSpreadsheet | null {
    const next = this.isConnected ? this._findTarget() : null;
    this._watchForTarget(this.isConnected && !this.target && this.htmlFor !== '');
    if (next === this._connected) return next;
    this._disconnectTarget?.();
    this._disconnectTarget = null;
    this._connected = next;
    if (!next) {
      this._targetLocale = undefined;
      this._targetStrings = undefined;
      return null;
    }

    const sync = () => this._queueSync();
    for (const type of SYNC_EVENTS) next.addEventListener(type, sync);
    // Properties that are set without an event; all three are reflected as attributes
    const observer =
      typeof MutationObserver === 'undefined' ? null : new MutationObserver(sync);
    observer?.observe(next, {
      attributes: true,
      attributeFilter: ['read-only', 'frozen-rows', 'frozen-cols', 'locale'],
    });
    this._disconnectTarget = () => {
      for (const type of SYNC_EVENTS) next.removeEventListener(type, sync);
      observer?.disconnect();
    };
    this._queueSync();
    return next;
  }

  private _queueSync(): void {
    if (this._syncQueued) return;
    this._syncQueued = true;
    queueMicrotask(() => {
      this._syncQueued = false;
      this._sync();
    });
  }

  /** Show the state of the target grid. */
  private _sync(): void {
    const grid = this._connected;
    if (!grid) return;
    // Read defensively: older grids (and look-alikes) have no locale or strings
    const { locale, strings } = grid as { locale?: unknown; strings?: unknown };
    this._targetLocale = typeof locale === 'string' && locale !== '' ? locale : undefined;
    this._targetStrings = strings && typeof strings === 'object' ? (strings as SpreadsheetStringsOverride) : undefined;
    if (typeof grid.getSelectionFormat !== 'function') {
      // Named by `for` before <y11n-spreadsheet> was defined (or not a grid at all)
      if (grid.localName.includes('-')) {
        void customElements.whenDefined(grid.localName).then(() => this._queueSync(), () => {});
      }
      return;
    }
    const format = grid.getSelectionFormat();
    this.bold = format.bold ?? false;
    this.italic = format.italic ?? false;
    this.underline = format.underline ?? false;
    this.strikethrough = format.strikethrough ?? false;
    // No color of their own: the swatches show the theme's text color and no fill
    this.textColor = format.textColor ?? '';
    this.backgroundColor = format.backgroundColor ?? '';
    this.textAlign = format.textAlign ?? 'left';
    this.verticalAlign = format.verticalAlign ?? 'middle';
    this.wrap = format.wrap ?? false;
    this.fontFamily = format.fontFamily ?? '';
    this.fontSize = format.fontSize ?? 13;
    this.numberFormat = format.numberFormat;
    this.readOnly = grid.readOnly;
    // Older grids (and look-alikes) have no isCommandAllowed: everything is allowed
    const disallowed =
      typeof grid.isCommandAllowed === 'function' ? TOOLBAR_ITEMS.filter((item) => !grid.isCommandAllowed(item)) : [];
    if (disallowed.join() !== [...this._disallowed].join()) this._disallowed = new Set(disallowed);
    this.canUndo = grid.canUndo;
    this.canRedo = grid.canRedo;
    this.filtered = grid.getFilter() !== null;
    this.frozen = grid.frozenRows > 0 || grid.frozenCols > 0;
  }

  // ─── Actions ───────────────────────────────────────────

  /** A toolbar message as text, in the toolbar's language. */
  private _t(key: keyof ToolbarStrings, params?: Record<string, string | number>): string {
    const message: Message = this._l10n.strings.toolbar[key];
    return this._l10n.t(message, params);
  }


  /** Fire a cancelable event; true unless a listener called preventDefault(). */
  private _fire<T>(type: string, detail: T): boolean {
    return this.dispatchEvent(new CustomEvent<T>(type, { detail, bubbles: true, composed: true, cancelable: true }));
  }

  /**
   * The grid to act on, after an event that was not cancelled. For a pointer
   * user whose focus is in the toolbar (a select that was just used), the
   * focus goes back to the grid first, so the action is done from there.
   */
  private _gridFor(proceed: boolean): Y11nSpreadsheet | null {
    const grid = proceed ? this._attach() : null;
    // `for` may name something that is not a grid (or not one yet)
    if (!grid || typeof grid.getSelectionFormat !== 'function') return null;
    if (this._pointer && (this.renderRoot as ShadowRoot).activeElement) grid.focus();
    return grid;
  }

  private _format(action: FormatActionDetail['action'], value?: FormatActionDetail['value']): void {
    const proceed = this._fire<FormatActionDetail>('format-action', { action, value });
    // The selects show the selection's format again if nothing came of the choice
    this.requestUpdate();
    const grid = this._gridFor(proceed);
    if (!grid) return;
    if (action === 'bold' || action === 'italic' || action === 'underline' || action === 'strikethrough') {
      grid.toggleFormat(action);
    } else if (action === 'clearFormat') {
      grid.clearSelectionFormat();
    } else if (action === 'borders') {
      grid.setSelectionBorders(value as BorderPreset);
    } else {
      grid.formatSelection({ [action]: value });
    }
    this._queueSync();
  }

  /** Whether the Number format select was changed by stepping through it: "More formats…" then waits for Enter. */
  private _steppedOnto = false;

  private _moreFormats(): void {
    // A command, not a format: the select goes back to what the selection has
    this.requestUpdate();
    this._act('formatCells', 'number');
  }

  private _conditional(action: ConditionalFormatMenuAction): void {
    const proceed = this._fire<ConditionalFormatActionDetail>('conditional-format-action', { action });
    const grid = this._gridFor(proceed);
    if (!grid) return;
    if (action === 'manage') void grid.openConditionalFormatManager();
    else if (action === 'clear') grid.clearSelectionConditionalFormats();
    else grid.applyConditionalFormatPreset(action);
  }

  private _act(action: ToolbarAction, tab?: FormatTab): void {
    const proceed = this._fire<ToolbarActionDetail>('toolbar-action', tab ? { action, tab } : { action });
    const grid = this._gridFor(proceed);
    if (!grid) return;
    switch (action) {
      case 'undo':
        grid.undo();
        break;
      case 'redo':
        grid.redo();
        break;
      case 'cut':
        void grid.cut();
        break;
      case 'copy':
        void grid.copy();
        break;
      case 'paste':
        void grid.paste();
        break;
      case 'pasteSpecial':
        void grid.openPasteSpecial();
        break;
      case 'formatCells':
        void grid.openFormatDialog(tab);
        break;
      case 'decreaseDecimals':
        grid.changeDecimals(-1);
        break;
      case 'increaseDecimals':
        grid.changeDecimals(1);
        break;
      case 'mergeCenter':
        void grid.mergeSelection('center');
        break;
      case 'mergeCells':
        void grid.mergeSelection('cells');
        break;
      case 'mergeAcross':
        void grid.mergeSelection('across');
        break;
      case 'unmerge':
        grid.unmergeSelection();
        break;
      case 'insertRowAbove':
        grid.insertRowsAtSelection('above');
        break;
      case 'insertRowBelow':
        grid.insertRowsAtSelection('below');
        break;
      case 'insertColumnLeft':
        grid.insertColumnsAtSelection('left');
        break;
      case 'insertColumnRight':
        grid.insertColumnsAtSelection('right');
        break;
      case 'deleteRow':
        grid.deleteSelectedRows();
        break;
      case 'deleteColumn':
        grid.deleteSelectedColumns();
        break;
      case 'autoFit':
        grid.autoFitSelectedColumns();
        break;
      case 'sortAscending':
        grid.sortSelection('ascending');
        break;
      case 'sortDescending':
        grid.sortSelection('descending');
        break;
      case 'filter':
        grid.toggleFilter();
        break;
      case 'reapplyFilter':
        grid.reapplyFilterAsUser();
        break;
      case 'list':
        grid.toggleLists();
        break;
      case 'autoSum':
        grid.autoSum();
        break;
      // The grid checks that the frozen area leaves room to scroll, and announces the outcome
      case 'freeze':
        grid.freezePanesAsUser();
        break;
      case 'freezeFirstRow':
        grid.freezePanesAsUser(1, 0);
        break;
      case 'freezeFirstColumn':
        grid.freezePanesAsUser(0, 1);
        break;
      case 'unfreeze':
        grid.freezePanesAsUser(0, 0);
        break;
      case 'find':
        void grid.openFind();
        break;
      case 'table':
        void grid.openTableDialog();
        break;
      case 'comments':
        void grid.openAllComments();
        break;
      case 'validation':
        void grid.openValidationDialog();
        break;
      case 'whatIf':
        grid.openDataMenu('whatIf');
        break;
      case 'pivotTable':
        void grid.openPivotDialog();
        break;
      case 'chart':
        void grid.openChartDialog();
        break;
      case 'sparklines':
        void grid.openSparklineDialog();
        break;
      case 'slicer':
        void grid.openSlicerDialog();
        break;
      case 'names':
        void grid.openNameManager();
        break;
    }
    this._queueSync();
  }

  // ─── Keyboard Navigation ───────────────────────────────

  /** The controls the arrow keys move between: enabled, and not inside a menu. */
  private _controls(): HTMLElement[] {
    return [...this.renderRoot.querySelectorAll<HTMLElement>('[data-item]:not(:disabled)')];
  }

  private _handleToolbarFocusin(e: FocusEvent): void {
    const item = (e.target as HTMLElement).dataset?.item;
    if (!item || item === this._tabStop) return;
    this._tabStop = item;
    this.requestUpdate();
  }

  /**
   * A press on the toolbar does not take the focus: it stays in the grid (and
   * in its editor, so an edit is not ended behind the user's back). That goes
   * for buttons, disabled controls (which let the press through to what is
   * around them) and the space between the controls. Selects and color inputs
   * need the focus to open.
   */
  private _handleToolbarMousedown(e: MouseEvent): void {
    this._pointer = true;
    if (!(e.target as HTMLElement).closest?.('select, input')) e.preventDefault();
  }

  private _handleToolbarKeydown(e: KeyboardEvent): void {
    this._pointer = false;
    const controls = this._controls();
    const current = controls.indexOf(e.target as HTMLElement);
    if (current === -1) return;

    let next = -1;
    if (e.key === 'ArrowRight') {
      next = (current + 1) % controls.length;
    } else if (e.key === 'ArrowLeft') {
      next = (current - 1 + controls.length) % controls.length;
    } else if (e.key === 'Home') {
      next = 0;
    } else if (e.key === 'End') {
      next = controls.length - 1;
    }

    if (next >= 0) {
      e.preventDefault();
      controls[next].focus();
    }
  }

  // ─── Menus ─────────────────────────────────────────────

  private _menuItems(): HTMLElement[] {
    return [...this.renderRoot.querySelectorAll<HTMLElement>('.menu [role="menuitem"]:not(:disabled)')];
  }

  /**
   * @param takeFocus - Move the focus to an item. Not for a menu opened with
   *   the pointer: the focus stays where it is until a key is pressed.
   */
  private async _openMenu(id: string, focus: 'first' | 'last' = 'first', takeFocus = true): Promise<void> {
    this._menu = id;
    this._menuAtEnd = false;
    this._menuAbove = false;
    if (!this._menuCleanup) {
      // Clicking anywhere else closes the menu, like a native dropdown
      const onPointerDown = (e: PointerEvent) => {
        const wrapper = this.renderRoot.querySelector('.menu-wrapper.open');
        if (wrapper && e.composedPath().includes(wrapper)) return;
        this._closeMenu(false);
      };
      // A menu opened with the pointer has the focus elsewhere (in the grid):
      // Escape still closes it, and Down / Up go into it
      const onKeydown = (e: KeyboardEvent) => {
        const items = this._menuItems();
        if (items.includes((this.renderRoot as ShadowRoot).activeElement as HTMLElement)) return;
        const up = e.key === 'ArrowUp';
        if (e.key !== 'Escape' && e.key !== 'ArrowDown' && !up) {
          // The user went on working elsewhere: the key is theirs, the menu goes
          if (!['Shift', 'Control', 'Alt', 'Meta'].includes(e.key)) this._closeMenu(false);
          return;
        }
        e.preventDefault();
        e.stopPropagation();
        this._pointer = false;
        if (e.key === 'Escape') this._closeMenu(false);
        else items[up ? items.length - 1 : 0]?.focus();
      };
      document.addEventListener('pointerdown', onPointerDown);
      document.addEventListener('keydown', onKeydown, true);
      this._menuCleanup = () => {
        document.removeEventListener('pointerdown', onPointerDown);
        document.removeEventListener('keydown', onKeydown, true);
      };
    }
    await this.updateComplete;
    const menu = this.renderRoot.querySelector<HTMLElement>('.menu');
    if (menu) {
      const rect = menu.getBoundingClientRect();
      const { clientWidth, clientHeight } = document.documentElement;
      this._menuAtEnd = rect.right > clientWidth;
      // Above the button when it does not fit below and does fit above
      const buttonTop = menu.parentElement!.getBoundingClientRect().top;
      this._menuAbove = rect.bottom > clientHeight && rect.height + 4 <= buttonTop;
      await this.updateComplete;
    }
    if (!takeFocus) return;
    const items = this._menuItems();
    (focus === 'first' ? items[0] : items[items.length - 1])?.focus();
  }

  private _closeMenu(focusButton: boolean): void {
    this._menuCleanup?.();
    this._menuCleanup = null;
    if (this._menu === null) return;
    const button = this.renderRoot.querySelector<HTMLElement>('.menu-wrapper.open .menu-button');
    this._menu = null;
    if (focusButton) button?.focus();
  }

  private _handleMenuButtonKeydown(e: KeyboardEvent, id: string): void {
    if (e.key === 'ArrowDown' || e.key === 'ArrowUp') {
      e.preventDefault();
      e.stopPropagation();
      void this._openMenu(id, e.key === 'ArrowDown' ? 'first' : 'last');
    }
  }

  /**
   * The focus went somewhere outside the menu and its button: close it. A
   * press on something that takes no focus has no `relatedTarget`; the
   * pointerdown listener deals with those.
   */
  private _handleMenuFocusout(e: FocusEvent): void {
    const next = e.relatedTarget as Node | null;
    if (this._menu === null || !next || (e.currentTarget as HTMLElement).contains(next)) return;
    this._closeMenu(false);
  }

  private _handleMenuKeydown(e: KeyboardEvent): void {
    // Arrow keys move inside the menu here, not along the toolbar
    e.stopPropagation();
    const items = this._menuItems();
    const current = items.indexOf((this.renderRoot as ShadowRoot).activeElement as HTMLElement);
    let next = -1;
    if (e.key === 'ArrowDown') next = (current + 1) % items.length;
    else if (e.key === 'ArrowUp') next = (current - 1 + items.length) % items.length;
    else if (e.key === 'Home') next = 0;
    else if (e.key === 'End') next = items.length - 1;
    else if (e.key === 'Escape') {
      e.preventDefault();
      this._closeMenu(true);
    } else if (e.key === 'Tab') {
      this._closeMenu(false);
    }
    if (next >= 0) {
      e.preventDefault();
      items[next]?.focus();
    }
  }

  private _renderMenu<T extends string>(
    item: ToolbarItem,
    labelKey: keyof ToolbarStrings,
    iconName: keyof typeof ICONS | null,
    entries: Array<MenuEntry<T>>,
    choose: (action: T) => void,
    disabled: boolean,
    /** What a button in front of the menu's does, which repeats the last choice */
    face?: { label: string; content: TemplateResult; press: () => void }
  ) {
    const open = this._menu === item && !disabled;
    const label = this._t(labelKey);
    return html`
      <div
        class="tip menu-wrapper ${face ? 'split' : ''} ${open ? 'open' : ''}"
        title="${disabled ? label : nothing}"
        @focusout=${this._handleMenuFocusout}
      >
        ${face
          ? this._tip(
              face.label,
              disabled,
              html`<button type="button" data-item="${item}" aria-label="${face.label}" title="${face.label}" ?disabled=${disabled} @click=${face.press}>${face.content}</button>`
            )
          : nothing}
        <button
          class="menu-button"
          type="button"
          data-item="${face ? `${item}-menu` : item}"
          aria-label="${label}"
          aria-haspopup="menu"
          aria-expanded="${open}"
          title="${label}"
          ?disabled=${disabled}
          @click=${() => (this._menu === item ? this._closeMenu(false) : void this._openMenu(item, 'first', !this._pointer))}
          @keydown=${(e: KeyboardEvent) => this._handleMenuButtonKeydown(e, item)}
        >${face ? nothing : icon(iconName!)}${caret}</button>
        ${open
          ? html`<div
              class="menu ${this._menuAtEnd ? 'at-end' : ''} ${this._menuAbove ? 'above' : ''}"
              role="menu"
              aria-label="${label}"
              @keydown=${this._handleMenuKeydown}
            >
              ${entries.map((entry) =>
                entry === null
                  ? html`<div role="separator"></div>`
                  : html`<button
                      type="button"
                      role="menuitem"
                      tabindex="-1"
                      data-action="${entry.action}"
                      ?disabled=${entry.disabled ?? false}
                      @click=${() => {
                        // Back to the button if the focus was in the menu; a
                        // pointer user's focus then goes on to the grid
                        this._closeMenu((this.renderRoot as ShadowRoot).activeElement !== null);
                        choose(entry.action);
                      }}
                    >${typeof entry.label === 'string' ? this._t(entry.label) : entry.label.text}</button>`
              )}
            </div>`
          : nothing}
      </div>
    `;
  }

  // ─── Render ────────────────────────────────────────────

  /**
   * The items to show, as groups with a separator between them. A group
   * name is a group of its own; items between two `|` are one.
   */
  private _layout(): Array<{ label?: string; items: ToolbarItem[] }> {
    const specs: readonly string[] =
      typeof this.items === 'string'
        ? this.items.split(/[\s,]+/).filter(Boolean)
        : this.items ?? (Object.keys(TOOLBAR_GROUPS) as ToolbarGroup[]);
    const groups: Array<{ label?: string; items: ToolbarItem[] }> = [];
    const seen = new Set<string>();
    let open: ToolbarItem[] | null = null;
    const take = (item: ToolbarItem) => {
      if (seen.has(item)) return false;
      seen.add(item);
      return true;
    };
    for (const spec of specs) {
      if (spec === '|') {
        open = null;
      } else if (Object.prototype.hasOwnProperty.call(TOOLBAR_GROUPS, spec)) {
        const items = TOOLBAR_GROUPS[spec as ToolbarGroup].filter(take);
        if (items.length > 0) groups.push({ label: this._t(GROUP_LABELS[spec as ToolbarGroup]), items });
        open = null;
      } else if ((TOOLBAR_ITEMS as readonly string[]).includes(spec)) {
        if (!take(spec as ToolbarItem)) continue;
        if (!open) groups.push({ items: (open = []) });
        open.push(spec as ToolbarItem);
      } else if (!this._warned.has(spec)) {
        this._warned.add(spec);
        console.warn(`<y11n-toolbar>: "${spec}" is not a toolbar item or group`);
      }
    }
    return groups;
  }

  private _button(
    item: ToolbarItem,
    labelKey: keyof ToolbarStrings,
    content: unknown,
    onClick: () => void,
    options: { disabled?: boolean; pressed?: boolean; shortcut?: string; className?: string; popup?: 'menu' } = {}
  ) {
    const label = this._t(labelKey);
    const title = options.shortcut ? this._t('withShortcut', { label, shortcut: options.shortcut }) : label;
    const disabled = options.disabled ?? false;
    return this._tip(
      title,
      disabled,
      html`<button
        class="${options.className ?? ''}"
        type="button"
        data-item="${item}"
        aria-pressed="${options.pressed ?? nothing}"
        aria-haspopup="${options.popup ?? nothing}"
        aria-label="${label}"
        title="${title}"
        ?disabled=${disabled}
        @click=${onClick}
      >${content}</button>`
    );
  }

  /**
   * A disabled control lets the pointer through, so that a press on it cannot
   * move the focus. Its own tooltip goes with that: the element around it
   * shows the tooltip for as long as the control is disabled.
   */
  private _tip(title: string, disabled: boolean, control: unknown): TemplateResult {
    return html`<span class="tip" title="${disabled ? title : nothing}">${control}</span>`;
  }

  private _renderItem(item: ToolbarItem): TemplateResult {
    const d = this.readOnly || this._disallowed.has(item);
    switch (item) {
      case 'undo':
        return this._button(item, 'undo', icon('undo'), () => this._act('undo'), {
          disabled: d || !this.canUndo,
          shortcut: 'Ctrl+Z',
        });
      case 'redo':
        return this._button(item, 'redo', icon('redo'), () => this._act('redo'), {
          disabled: d || !this.canRedo,
          shortcut: 'Ctrl+Y',
        });
      case 'cut':
        return this._button(item, 'cut', icon('cut'), () => this._act('cut'), { disabled: d, shortcut: 'Ctrl+X' });
      case 'copy':
        return this._button(item, 'copy', icon('copy'), () => this._act('copy'), { shortcut: 'Ctrl+C' });
      case 'paste':
        return this._button(item, 'paste', icon('paste'), () => this._act('paste'), { disabled: d, shortcut: 'Ctrl+V' });
      case 'pasteSpecial':
        return this._button(item, 'pasteSpecial', icon('pasteSpecial'), () => this._act('pasteSpecial'), {
          disabled: d,
          shortcut: 'Ctrl+Alt+V',
        });

      case 'bold':
        return this._button(item, 'bold', this._t('boldGlyph'), () => this._format('bold', !this.bold), {
          disabled: d,
          pressed: this.bold,
          shortcut: 'Ctrl+B',
          className: 'bold-btn',
        });
      case 'italic':
        return this._button(item, 'italic', this._t('italicGlyph'), () => this._format('italic', !this.italic), {
          disabled: d,
          pressed: this.italic,
          shortcut: 'Ctrl+I',
          className: 'italic-btn',
        });
      case 'underline':
        return this._button(item, 'underline', this._t('underlineGlyph'), () => this._format('underline', !this.underline), {
          disabled: d,
          pressed: this.underline,
          shortcut: 'Ctrl+U',
          className: 'underline-btn',
        });
      case 'strikethrough':
        return this._button(item, 'strikethrough', this._t('strikethroughGlyph'), () => this._format('strikethrough', !this.strikethrough), {
          disabled: d,
          pressed: this.strikethrough,
          className: 'strikethrough-btn',
        });
      case 'fontFamily': {
        const { fontFamily } = this;
        const fonts = fontFamily === '' || FONTS.includes(fontFamily) ? FONTS : [fontFamily, ...FONTS];
        return this._tip(this._t('fontFamily'), d, html`<select
          class="font-family-select"
          data-item="${item}"
          .value=${live(fontFamily)}
          ?disabled=${d}
          aria-label="${this._t('fontFamily')}"
          title="${this._t('fontFamily')}"
          @change=${(e: Event) => this._format('fontFamily', (e.target as HTMLSelectElement).value || undefined)}
        >
          <option value="" ?selected=${fontFamily === ''}>${this._t('defaultFont')}</option>
          ${fonts.map((name) => html`<option value=${name} ?selected=${fontFamily === name}>${name}</option>`)}
        </select>`);
      }
      case 'fontSize':
        return this._tip(this._t('fontSize'), d, html`<select
          class="font-size-select"
          data-item="${item}"
          .value=${live(String(this.fontSize))}
          ?disabled=${d}
          aria-label="${this._t('fontSize')}"
          title="${this._t('fontSize')}"
          @change=${(e: Event) => this._format('fontSize', Number((e.target as HTMLSelectElement).value))}
        >
          ${FONT_SIZES.map(
            (size) => html`<option value=${size} ?selected=${this.fontSize === size}>${size}</option>`
          )}
        </select>`);
      case 'textColor':
        return html`<div class="tip color-wrapper ${d ? 'disabled' : ''}" title="${d ? this._t('textColor') : nothing}">
          <div class="color-swatch" aria-hidden="true">
            ${this._t('textColorGlyph')}<span class="indicator" style=${inlineStyle({ 'background-color': this.textColor || 'currentColor' })}></span>
          </div>
          <input
            type="color"
            data-item="${item}"
            .value=${live(colorInputValue(this.textColor, '#000000'))}
            ?disabled=${d}
            aria-label="${this._t('textColor')}"
            title="${this._t('textColor')}"
            @change=${(e: Event) => this._format('textColor', (e.target as HTMLInputElement).value)}
          />
        </div>`;
      case 'backgroundColor':
        return html`<div class="tip color-wrapper ${d ? 'disabled' : ''}" title="${d ? this._t('backgroundColor') : nothing}">
          <div class="color-swatch" aria-hidden="true">
            <span class="indicator fill" style=${inlineStyle({ 'background-color': this.backgroundColor || 'transparent' })}></span>
          </div>
          <input
            type="color"
            data-item="${item}"
            .value=${live(colorInputValue(this.backgroundColor, '#ffffff'))}
            ?disabled=${d}
            aria-label="${this._t('backgroundColor')}"
            title="${this._t('backgroundColor')}"
            @change=${(e: Event) => this._format('backgroundColor', (e.target as HTMLInputElement).value)}
          />
        </div>`;

      case 'borders': {
        const nameOf = (preset: BorderPreset) => this._l10n.t(this._l10n.strings.format.presetNames[preset]);
        const draw = (preset: BorderPreset) => {
          this._borders = preset;
          this._format('borders', preset);
        };
        return this._renderMenu<BorderPreset | 'more'>(
          item,
          'borders',
          null,
          [...BORDER_MENU.map((preset) => preset && { action: preset, label: { text: nameOf(preset) } }), null, { action: 'more', label: 'moreBorders' }],
          (choice) => (choice === 'more' ? this._act('formatCells', 'border') : draw(choice)),
          d,
          { label: this._t('applyBorders', { borders: nameOf(this._borders) }), content: drawing(borderIcon(this._borders)), press: () => draw(this._borders) }
        );
      }

      case 'textAlign':
        return html`<div class="button-group" role="group" aria-label="${this._t('textAlignment')}">
          ${(['left', 'center', 'right'] as const).map(
            (align) =>
              this._tip(
                this._t(ALIGN_LABELS[align]),
                d,
                html`<button
                  type="button"
                  data-item="${item}-${align}"
                  aria-pressed="${this.textAlign === align}"
                  aria-label="${this._t(ALIGN_LABELS[align])}"
                  title="${this._t(ALIGN_LABELS[align])}"
                  ?disabled=${d}
                  @click=${() => this._format('textAlign', align)}
                >${icon(align)}</button>`
              )
          )}
        </div>`;
      case 'verticalAlign':
        return html`<div class="button-group" role="group" aria-label="${this._t('verticalAlignment')}">
          ${(['top', 'middle', 'bottom'] as const).map(
            (align) =>
              this._tip(
                this._t(ALIGN_LABELS[align]),
                d,
                html`<button
                  type="button"
                  data-item="${item}-${align}"
                  aria-pressed="${this.verticalAlign === align}"
                  aria-label="${this._t(ALIGN_LABELS[align])}"
                  title="${this._t(ALIGN_LABELS[align])}"
                  ?disabled=${d}
                  @click=${() => this._format('verticalAlign', align)}
                >${icon(align)}</button>`
              )
          )}
        </div>`;
      case 'wrap':
        return this._button(item, 'wrapText', icon('wrap'), () => this._format('wrap', !this.wrap), {
          disabled: d,
          pressed: this.wrap,
        });

      case 'numberFormat': {
        const formats = numberFormats(this._l10n);
        return this._tip(this._t('numberFormat'), d, html`<select
          class="number-format-select"
          data-item="${item}"
          .value=${live(this.numberFormat?.type ?? 'general')}
          ?disabled=${d}
          aria-label="${this._t('numberFormat')}"
          title="${this._t('numberFormat')}"
          @change=${(e: Event) => {
            const { value } = e.target as HTMLSelectElement;
            const chosen = formats.find(([type]) => type === value);
            if (chosen) this._format('numberFormat', chosen[2]);
            else if (value === 'more' && !this._steppedOnto) this._moreFormats();
          }}
          @keydown=${(e: KeyboardEvent) => {
            // Arrows and letters step through a closed select (on a Mac they open it)
            this._steppedOnto = !['Enter', ' '].includes(e.key) && !/mac/i.test(navigator.platform);
            if (e.key !== 'Enter' || (e.target as HTMLSelectElement).value !== 'more') return;
            e.preventDefault();
            this._moreFormats();
          }}
          @pointerdown=${() => (this._steppedOnto = false)}
          @blur=${() => this.requestUpdate()}
        >
          ${formats.map(
            ([value, label]) =>
              html`<option value=${value} ?selected=${(this.numberFormat?.type ?? 'general') === value}>${this._t(label)}</option>`
          )}
          ${this.numberFormat?.type === 'custom' ? html`<option value="custom" selected>${this._t('formatCustom')}</option>` : nothing}
          <option value="more">${this._t('moreFormats')}</option>
        </select>`);
      }
      case 'decreaseDecimals':
        return this._button(item, 'decreaseDecimals', icon('decreaseDecimals'), () => this._act('decreaseDecimals'), {
          disabled: d,
        });
      case 'increaseDecimals':
        return this._button(item, 'increaseDecimals', icon('increaseDecimals'), () => this._act('increaseDecimals'), {
          disabled: d,
        });

      case 'conditionalFormat':
        // One-step rules, clear, and the rule manager
        return this._renderMenu(
          item,
          'conditionalFormatting',
          'conditionalFormat',
          CONDITIONAL_MENU,
          (action) => this._conditional(action),
          d
        );
      case 'clearFormat':
        return this._button(item, 'clearFormatting', icon('clearFormat'), () => this._format('clearFormat'), {
          disabled: d,
        });

      case 'merge':
        return this._renderMenu(item, 'merge', 'merge', MERGE_MENU, (action) => this._act(action), d);
      case 'insert':
        return this._renderMenu(item, 'insertMenu', 'insert', INSERT_MENU, (action) => this._act(action), d);
      case 'delete':
        return this._renderMenu(item, 'deleteMenu', 'delete', DELETE_MENU, (action) => this._act(action), d);
      case 'autoFit':
        return this._button(item, 'autoFit', icon('autoFit'), () => this._act('autoFit'), {
          shortcut: 'Alt+Shift+0',
        });

      case 'sortAscending':
        return this._button(item, 'sortAscending', icon('sortAscending'), () => this._act('sortAscending'), {
          disabled: d,
          shortcut: 'Alt+Shift+Up',
        });
      case 'sortDescending':
        return this._button(item, 'sortDescending', icon('sortDescending'), () => this._act('sortDescending'), {
          disabled: d,
          shortcut: 'Alt+Shift+Down',
        });
      case 'filter':
        return this._button(item, 'filter', icon('filter'), () => this._act('filter'), {
          disabled: this._disallowed.has(item),
          pressed: this.filtered,
          shortcut: 'Ctrl+Shift+L',
        });
      case 'reapplyFilter':
        return this._button(item, 'reapplyFilter', icon('reapplyFilter'), () => this._act('reapplyFilter'), {
          disabled: !this.filtered || this._disallowed.has(item),
          shortcut: 'Ctrl+Alt+L',
        });
      case 'list':
        return this._button(item, 'listInCell', icon('list'), () => this._act('list'), {
          disabled: d,
          shortcut: 'Ctrl+J',
        });
      case 'autoSum':
        return this._button(item, 'autoSum', 'Σ', () => this._act('autoSum'), {
          disabled: d,
          shortcut: 'Alt+=',
          className: 'sum-btn',
        });
      case 'comments':
        return this._button(item, 'comments', icon('comments'), () => this._act('comments'));
      case 'validation':
        return this._button(item, 'validation', icon('validation'), () => this._act('validation'), { disabled: d });
      case 'whatIf':
        return this._button(item, 'whatIf', icon('whatIf'), () => this._act('whatIf'), {
          shortcut: this._findTarget()?.disabledShortcuts?.includes('dataMenu') ? undefined : 'Alt+Shift+D',
          popup: 'menu',
        });

      case 'freeze':
        return this._renderMenu<ToolbarAction>(
          item,
          'freezePanes',
          'freeze',
          [
            { action: 'freeze', label: 'freezeAtActiveCell' },
            { action: 'freezeFirstRow', label: 'freezeFirstRow' },
            { action: 'freezeFirstColumn', label: 'freezeFirstColumn' },
            null,
            { action: 'unfreeze', label: 'unfreezePanes', disabled: !this.frozen },
          ],
          (action) => this._act(action),
          false
        );
      case 'find':
        return this._button(item, 'find', icon('find'), () => this._act('find'), { shortcut: 'Ctrl+F' });
      case 'table':
        return this._button(item, 'table', icon('table'), () => this._act('table'), { disabled: d });
      case 'pivotTable':
        return this._button(item, 'pivotTable', icon('pivotTable'), () => this._act('pivotTable'), { disabled: d });
      case 'chart':
        return this._button(item, 'chart', icon('chart'), () => this._act('chart'), { disabled: d });
      case 'sparklines':
        return this._button(item, 'sparklines', icon('sparklines'), () => this._act('sparklines'), { disabled: d });
      case 'slicer':
        return this._button(item, 'slicer', icon('slicer'), () => this._act('slicer'), { disabled: d });
      case 'names':
        return this._button(item, 'nameManager', icon('names'), () => this._act('names'), { shortcut: 'Ctrl+F3' });
    }
  }

  render() {
    const groups = this._layout();
    return html`
      <div
        class="toolbar"
        role="toolbar"
        aria-label="${this.label ?? this._t('toolbarLabel')}"
        lang="${this._l10n.explicit ? this._l10n.tag : nothing}"
        @keydown=${this._handleToolbarKeydown}
        @focusin=${this._handleToolbarFocusin}
        @mousedown=${this._handleToolbarMousedown}
        @pointerdown=${() => (this._pointer = true)}
        @click=${{ handleEvent: (e: MouseEvent) => (this._pointer = e.detail > 0), capture: true }}
      >
        ${groups.map(
          (group, i) => html`
            ${i > 0 ? html`<div class="separator" role="separator" aria-orientation="vertical"></div>` : nothing}
            <div class="group" role="${group.label ? 'group' : nothing}" aria-label="${group.label ?? nothing}">
              ${group.items.map((item) => this._renderItem(item))}
            </div>
          `
        )}
      </div>
    `;
  }
}

/**
 * Compute the consensus format from all cells in a selection range.
 * For each property, returns the common value if all cells agree, or undefined if mixed.
 *
 * With a grid at hand, `sheet.getSelectionFormat()` does this for its
 * selection (and a toolbar with a `target` needs neither).
 *
 * @param getData - Callback to retrieve cell data by key
 * @param range - The selection range to inspect
 * @returns A CellFormat with only the unanimously shared properties set
 */
export function computeSelectionFormat(
  getData: (cellId: string) => { format?: CellFormat } | undefined,
  range: SelectionRange
): CellFormat {
  const props = [
    'bold',
    'italic',
    'underline',
    'strikethrough',
    'textColor',
    'backgroundColor',
    'textAlign',
    'verticalAlign',
    'wrap',
    'fontFamily',
    'fontSize',
    'indent',
    'borders',
    'numberFormat',
  ] as const;
  const same = (a: unknown, b: unknown) => a === b || JSON.stringify(a) === JSON.stringify(b);
  // A toggle that is off is the same as one that is not set
  const valueOf = (format: CellFormat | undefined, prop: (typeof props)[number]) => format?.[prop] || undefined;

  const shared: Record<string, unknown> = {};
  let first = true;
  for (let r = range.start.row; r <= range.end.row; r++) {
    for (let c = range.start.col; c <= range.end.col; c++) {
      const format = getData(`${r}:${c}`)?.format;
      for (const prop of props) {
        const value = valueOf(format, prop);
        if (first) shared[prop] = value;
        else if (!same(shared[prop], value)) shared[prop] = undefined;
      }
      first = false;
    }
  }

  const result: Record<string, unknown> = {};
  for (const prop of props) {
    if (shared[prop] !== undefined) result[prop] = shared[prop];
  }
  return result as CellFormat;
}

declare global {
  interface HTMLElementTagNameMap {
    'y11n-toolbar': Y11nToolbar;
  }
}
