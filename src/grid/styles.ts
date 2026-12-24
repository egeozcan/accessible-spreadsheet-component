/** The styles of `<y11n-spreadsheet>` itself. What a feature draws brings its own (`grid/extensions/`). */
import { css } from 'lit';

export const gridStyles = css`
  :host {
    display: block;
    height: 100%;
    position: relative;
    font-family: var(--ls-font-family, system-ui, -apple-system, sans-serif);
    font-size: var(--ls-font-size, 13px);
    color: var(--ls-text-color, #333);
    --_cell-width: var(--ls-cell-width, 100px);
    --_cell-height: var(--ls-cell-height, 28px);
    /* A sheet can have another default height; the headers above it keep this one */
    --_header-height: var(--ls-cell-height, 28px);
    --_header-bg: var(--ls-header-bg, #f3f3f3);
    --_border-color: var(--ls-border-color, #e0e0e0);
    --_selection-border: var(--ls-selection-border, 2px solid #1a73e8);
    --_selection-bg: var(--ls-selection-bg, rgba(26, 115, 232, 0.2));
    --_focus-ring: var(--ls-focus-ring, 2px solid #1a73e8);
    --_editor-bg: var(--ls-editor-bg, #fff);
    /* Background of frozen cells, which must be opaque over scrolled cells */
    --_cell-bg: var(--ls-cell-bg, #fff);
    --_frozen-line: var(--ls-frozen-line-color, #9aa0a6);
    --_editor-shadow: var(--ls-editor-shadow, 0 2px 6px rgba(0,0,0,0.2));
    --_row-header-width: 50px;
  }

  *,
  *::before,
  *::after {
    box-sizing: border-box;
  }

  .ls-wrapper {
    position: relative;
    display: flex;
    flex-direction: column;
    width: 100%;
    height: 100%;
    overflow: hidden;
  }

  .ls-status {
    flex: 0 0 auto;
    display: flex;
    justify-content: flex-end;
    gap: 16px;
    min-height: 22px;
    padding: 2px 12px;
    font-size: 12px;
    color: var(--ls-status-color, #555);
    background: var(--ls-status-bg, #f8fafc);
    border-top: 1px solid var(--_border-color);
    white-space: nowrap;
    overflow: hidden;
  }

  .ls-status-note {
    margin-right: auto;
  }

  .ls-validation-hint {
    margin-right: auto;
    overflow: hidden;
    text-overflow: ellipsis;
  }

  .ls-grid-shell {
    position: relative;
    flex: 1 1 auto;
    min-height: 0;
    overflow: hidden;
  }

  /* Sized like a cell so the component can read the resolved px size */
  .ls-size-probe {
    position: absolute;
    top: 0;
    left: 0;
    width: var(--_cell-width);
    height: var(--_cell-height);
    visibility: hidden;
    pointer-events: none;
  }

  /*
   * Where text widths and cell colors are read (CellProbe). Its colors change
   * with the theme's, which the end of their transition reports.
   */
  .ls-cell-probe {
    position: absolute;
    top: 0;
    left: 0;
    width: max-content;
    visibility: hidden;
    pointer-events: none;
    white-space: pre;
    background-color: var(--_cell-bg);
    border: 0 solid var(--ls-table-band-bg, transparent);
    transition: background-color 1ms, border-color 1ms, color 1ms;
  }

  /* Its width tells when the font changes; no text of the document */
  .ls-cell-sample {
    display: inline-block;
  }

  .ls-cell-sample::before {
    content: '0123456789.,-+()%E#:/';
  }

  .ls-grid {
    display: grid;
    grid-template-columns: var(--_row-header-width) repeat(var(--cols), var(--_cell-width));
    align-content: start;
    overflow: auto;
    position: relative;
    width: 100%;
    height: calc(round(down, 100% - var(--_header-height), var(--_cell-height)) + var(--_header-height));
    scroll-snap-type: y mandatory;
    /* The grid itself keeps what is in view in place when rows above it change */
    overflow-anchor: none;
    outline: none;
  }

  /* With rows of different heights no stop suits all: one can be taller than the view */
  .ls-grid.free-scroll {
    height: 100%;
    scroll-snap-type: none;
  }

  .ls-header-row {
    display: contents;
  }

  .ls-row {
    display: contents;
  }

  /*
   * Stacking, bottom to top: cells (focused/active: 1), frozen cells (2),
   * cells frozen on both axes (3), row headers (4), frozen row headers (5),
   * column headers (6), frozen column headers (7), the corner (8).
   */
  .ls-corner-header,
  .ls-col-header {
    position: sticky;
    top: 0;
    z-index: 6;
    display: flex;
    align-items: center;
    justify-content: center;
    height: var(--_header-height);
    background: var(--_header-bg);
    border-right: 1px solid var(--_border-color);
    border-bottom: 2px solid var(--_border-color);
    font-weight: 600;
    user-select: none;
  }

  .ls-corner-header {
    position: sticky;
    left: 0;
    z-index: 8;
    scroll-snap-align: start;
  }

  .ls-col-header,
  .ls-row-header {
    cursor: pointer;
  }

  /* Drag handle on a column header's right border */
  .ls-col-resizer {
    position: absolute;
    top: 0;
    right: -1px;
    width: 7px;
    height: 100%;
    cursor: col-resize;
    touch-action: none;
    z-index: 1;
  }

  .ls-col-resizer:hover {
    background: linear-gradient(to right, transparent 2px, var(--ls-resizer-color, #1a73e8) 2px, var(--ls-resizer-color, #1a73e8) 4px, transparent 4px);
  }

  /* On a row header's lower edge */
  .ls-row-resizer {
    position: absolute;
    left: 0;
    bottom: -1px;
    width: 100%;
    height: 7px;
    cursor: row-resize;
    touch-action: none;
    z-index: 1;
  }

  .ls-row-resizer:hover {
    background: linear-gradient(to bottom, transparent 2px, var(--ls-resizer-color, #1a73e8) 2px, var(--ls-resizer-color, #1a73e8) 4px, transparent 4px);
  }

  /* Large enough for a finger, and half of the header left to select the row with */
  @media (pointer: coarse) {
    .ls-row-resizer {
      left: 50%;
      width: 50%;
      height: 24px;
      max-height: 100%;
    }

    .ls-row-resizer:hover {
      background: none;
    }
  }

  /* Rows or columns are hidden beside this one: a double line, which forced colors keep */
  .ls-row-header.gap-before::before,
  .ls-row-header.gap-after::after,
  .ls-col-header.gap-before::before,
  .ls-col-header.gap-after::after {
    content: '';
    position: absolute;
    pointer-events: none;
    border: 0 double var(--ls-hidden-line-color, #5f6368);
  }

  .ls-row-header.gap-before::before { inset: 0 0 auto; border-top-width: 3px; }
  .ls-row-header.gap-after::after { inset: auto 0 0; border-bottom-width: 3px; }
  .ls-col-header.gap-before::before { inset-block: 0; inset-inline-start: 0; border-inline-start-width: 3px; }
  .ls-col-header.gap-after::after { inset-block: 0; inset-inline-end: 0; border-inline-end-width: 3px; }

  /* Shows them again. In one header, so that it leaves the edge of the other to resize it */
  .ls-gap {
    position: absolute;
    width: 24px;
    height: 24px;
    cursor: pointer;
    z-index: 2;
  }

  .ls-gap.before { top: 0; inset-inline-start: 0; }
  .ls-gap.after { bottom: 0; inset-inline-end: 0; }
  .ls-row-header .ls-gap.after { inset-inline: 0 auto; }

  .ls-gap:hover {
    background: var(--ls-header-selected-bg, #dbe7fb);
    border: 1px solid var(--ls-hidden-line-color, #5f6368);
    border-radius: 3px;
    opacity: 0.6;
  }

  .ls-col-header.in-selection,
  .ls-row-header.in-selection {
    background: var(--ls-header-selected-bg, #dbe7fb);
  }

  .ls-row-header {
    position: sticky;
    left: 0;
    z-index: 4;
    display: flex;
    align-items: center;
    justify-content: center;
    height: var(--_cell-height);
    background: var(--_header-bg);
    border-right: 2px solid var(--_border-color);
    border-bottom: 1px solid var(--_border-color);
    font-weight: 600;
    user-select: none;
    scroll-snap-align: start;
  }

  .ls-cell {
    display: flex;
    align-items: center;
    padding: 0 4px;
    height: var(--_cell-height);
    border-right: 1px solid var(--_border-color);
    border-bottom: 1px solid var(--_border-color);
    overflow: hidden;
    white-space: nowrap;
    text-overflow: ellipsis;
    cursor: cell;
    outline: none;
    user-select: none;
    position: relative;
    /* Contain the fill handle's z-index, so it can't rise above frozen cells */
    isolation: isolate;
  }

  .ls-cell.read-only-cell:not([aria-selected='true']) {
    background: var(--ls-readonly-cell-bg, transparent);
  }

  /* On a protected sheet: the cells the user can change */
  .ls-cell.unlocked-cell:not([aria-selected='true']) {
    background: var(--ls-unlocked-cell-bg, transparent);
  }

  .ls-cell.fill-preview {
    background: var(--ls-fill-preview-bg, rgba(26, 115, 232, 0.08));
    outline: 1px dashed var(--ls-fill-preview-border, #1a73e8);
    outline-offset: -1px;
  }

  .ls-fill-handle {
    position: absolute;
    right: 0;
    bottom: 0;
    width: 7px;
    height: 7px;
    background: var(--ls-fill-handle-color, #1a73e8);
    border: 1px solid #fff;
    cursor: crosshair;
    touch-action: none;
    z-index: 2;
  }

  .ls-cell:focus {
    outline: var(--_focus-ring);
    outline-offset: -2px;
    z-index: 1;
  }

  .ls-cell[aria-selected="true"] {
    background: var(--_selection-bg);
  }

  /*
   * A cell with a fill of its own (a format or a conditional format) sets
   * its background inline, which hides the selection tint: lay it over the fill
   */
  .ls-cell.has-fill[aria-selected='true'] {
    box-shadow: inset 0 0 0 100vmax var(--_selection-bg);
  }

  /* The range a formula's result spills over, outlined while the active cell is in it */
  .ls-cell.in-spill::after {
    content: '';
    position: absolute;
    inset: 0;
    pointer-events: none;
    border: 0 solid var(--ls-spill-border, #1a73e8);
  }
  .ls-cell.spill-top::after { border-top-width: 1px; }
  .ls-cell.spill-bottom::after { border-bottom-width: 1px; }
  .ls-cell.spill-left::after { border-left-width: 1px; }
  .ls-cell.spill-right::after { border-right-width: 1px; }

  /* A cell that holds several values: an icon that opens them */
  .ls-array-button {
    flex: none;
    display: inline-flex;
    align-items: center;
    justify-content: center;
    width: 16px;
    height: 16px;
    margin-right: 4px;
    border-radius: 3px;
    color: var(--ls-array-icon-color, #5f6368);
    cursor: pointer;
  }
  .ls-array-button:hover {
    background: var(--ls-array-icon-hover-bg, rgba(0, 0, 0, 0.08));
  }

  .ls-array-card {
    position: absolute;
    z-index: 20;
    display: flex;
    flex-direction: column;
    background: var(--ls-filter-menu-bg, #fff);
    border: 1px solid var(--_border-color);
    border-radius: 4px;
    box-shadow: var(--_editor-shadow);
    font-size: 13px;
    overflow: hidden;
  }
  .ls-array-card-head {
    display: flex;
    align-items: center;
    gap: 6px;
    padding: 6px 8px;
    border-bottom: 1px solid var(--_border-color);
  }
  .ls-array-card-title {
    flex: 1;
    min-width: 0;
    font-weight: 600;
    overflow: hidden;
    text-overflow: ellipsis;
    white-space: nowrap;
  }
  .ls-array-back,
  .ls-array-close,
  .ls-array-nested {
    font: inherit;
    color: inherit;
    background: none;
    border: 1px solid var(--_border-color);
    border-radius: 3px;
    padding: 1px 6px;
    cursor: pointer;
  }
  .ls-array-close {
    border-color: transparent;
    font-size: 16px;
    line-height: 1;
  }
  .ls-array-nested {
    max-width: 100%;
    overflow: hidden;
    text-overflow: ellipsis;
    white-space: nowrap;
    text-align: left;
  }
  .ls-array-back:focus-visible,
  .ls-array-close:focus-visible,
  .ls-array-nested:focus-visible,
  .ls-array-card-body:focus-visible {
    outline: var(--_focus-ring);
    outline-offset: -2px;
  }
  .ls-array-card-body {
    overflow: auto;
    padding: 6px 8px;
    min-height: 0;
  }
  .ls-array-list {
    margin: 0;
    padding-left: 2.2em;
  }
  .ls-array-list li {
    padding: 1px 0;
  }
  .ls-array-table {
    border-collapse: collapse;
  }
  .ls-array-table th,
  .ls-array-table td {
    border: 1px solid var(--_border-color);
    padding: 2px 6px;
    text-align: left;
    white-space: nowrap;
  }
  .ls-array-table th {
    background: var(--_header-bg);
    font-weight: 600;
  }
  .ls-array-blank,
  .ls-array-more {
    color: var(--ls-array-icon-color, #5f6368);
    font-style: italic;
  }
  .ls-array-more {
    margin: 6px 0 0;
  }

  .ls-cell.active-cell {
    outline: var(--_selection-border);
    outline-offset: -2px;
    z-index: 1;
  }

  .ls-cell.ref-highlight {
    outline: 2px dashed var(--ls-ref-highlight-border, #1a73e8);
    outline-offset: -2px;
    background: var(--ls-ref-highlight-bg, rgba(26, 115, 232, 0.15));
    z-index: 1;
  }

  .ls-cell .cell-text {
    overflow: hidden;
    text-overflow: ellipsis;
  }

  /* Spaces of a number format line numbers up */
  .ls-cell .cell-text.spaced {
    white-space: pre;
  }

  /* A character fills what is left: the text goes to both ends */
  .ls-cell .cell-text.filled {
    display: flex;
    flex: 1;
  }
  .cell-filler {
    flex: 1;
    overflow: hidden;
    text-align: right;
  }

  /* Frozen panes: sticky (top/left set inline), opaque, above scrolled cells */
  .ls-cell.frozen-row,
  .ls-cell.frozen-col {
    position: sticky;
    z-index: 2;
    background-color: var(--_cell-bg);
  }

  .ls-cell.frozen-row.frozen-col {
    z-index: 3;
  }

  /* Translucent states are layered over the opaque background */
  .ls-cell.frozen-row[aria-selected='true'],
  .ls-cell.frozen-col[aria-selected='true'] {
    background: linear-gradient(var(--_selection-bg), var(--_selection-bg)), var(--_cell-bg);
  }

  .ls-cell.frozen-row.read-only-cell:not([aria-selected='true']),
  .ls-cell.frozen-col.read-only-cell:not([aria-selected='true']) {
    background: linear-gradient(var(--ls-readonly-cell-bg, transparent), var(--ls-readonly-cell-bg, transparent)), var(--_cell-bg);
  }

  .ls-cell.frozen-row.unlocked-cell:not([aria-selected='true']),
  .ls-cell.frozen-col.unlocked-cell:not([aria-selected='true']) {
    background: linear-gradient(var(--ls-unlocked-cell-bg, transparent), var(--ls-unlocked-cell-bg, transparent)), var(--_cell-bg);
  }

  .ls-cell.frozen-row.fill-preview,
  .ls-cell.frozen-col.fill-preview {
    background: linear-gradient(var(--ls-fill-preview-bg, rgba(26, 115, 232, 0.08)), var(--ls-fill-preview-bg, rgba(26, 115, 232, 0.08))), var(--_cell-bg);
  }

  .ls-cell.frozen-row.ref-highlight,
  .ls-cell.frozen-col.ref-highlight {
    background: linear-gradient(var(--ls-ref-highlight-bg, rgba(26, 115, 232, 0.15)), var(--ls-ref-highlight-bg, rgba(26, 115, 232, 0.15))), var(--_cell-bg);
  }

  .ls-row-header.frozen-row {
    z-index: 5;
    /* Sticky snap areas would fight the scrolling rows' snap points */
    scroll-snap-align: none;
  }

  .ls-col-header.frozen-col {
    z-index: 7;
  }

  /* The freeze lines */
  .frozen-row-edge {
    border-bottom: 2px solid var(--_frozen-line);
  }

  .ls-cell.frozen-col-edge,
  .ls-col-header.frozen-col-edge {
    border-right: 2px solid var(--_frozen-line);
  }

  #editor {
    position: absolute;
    box-sizing: border-box;
    padding: 0 4px;
    border: var(--_selection-border);
    background: var(--_editor-bg);
    box-shadow: var(--_editor-shadow);
    font-family: inherit;
    font-size: inherit;
    color: inherit;
    outline: none;
    resize: none;
    scrollbar-width: thin;
    z-index: 10;
  }

  .ls-validation-message {
    position: absolute;
    z-index: 11;
    max-width: 280px;
    padding: 4px 8px;
    background: var(--ls-validation-bg, #fdecea);
    color: var(--ls-validation-color, #8a1c12);
    border: 1px solid var(--ls-validation-border, #d93025);
    font-size: 12px;
    white-space: normal;
    pointer-events: none;
  }

  /* Why what is typed goes nowhere, as long as it does */
  .ls-lost-note {
    position: absolute;
    left: 4px;
    z-index: 12;
    box-sizing: border-box;
    width: fit-content;
    max-width: min(480px, calc(100% - 8px));
    padding: 4px 8px;
    background: var(--ls-input-message-bg, #fffbe6);
    color: var(--ls-input-message-color, #333);
    border: 1px solid var(--ls-input-message-border, #8a6d00);
    box-shadow: var(--_editor-shadow);
    font-size: 12px;
    overflow-wrap: anywhere;
    /* The cells under it can be clicked, which ends it */
    pointer-events: none;
  }

  /* The input message of a cell and what is wrong with a value that was kept */
  .ls-input-message {
    position: absolute;
    z-index: 11;
    display: flex;
    flex-direction: column;
    box-sizing: border-box;
    overflow: auto;
    background: var(--ls-input-message-bg, #fffbe6);
    color: var(--ls-input-message-color, #333);
    border: 1px solid var(--ls-input-message-border, #8a6d00);
    box-shadow: var(--_editor-shadow);
    font-size: 12px;
    white-space: normal;
    overflow-wrap: anywhere;
    /* The cells under it can be clicked */
    pointer-events: none;
  }

  .ls-input-message > div {
    display: flex;
    flex-direction: column;
    padding: 4px 8px;
  }

  .ls-input-message span {
    white-space: pre-line;
  }

  .ls-input-note {
    background: var(--ls-validation-bg, #fdecea);
    color: var(--ls-validation-color, #8a1c12);
    border-left: 3px solid var(--ls-validation-border, #d93025);
  }

  /* An invalid cell: a cross in the corner, a shape no other mark has */
  .ls-invalid-mark {
    position: absolute;
    left: 0;
    bottom: 0;
    width: 7px;
    height: 7px;
    pointer-events: none;
    background: var(--ls-validation-border, #d93025);
    clip-path: polygon(20% 0, 50% 30%, 80% 0, 100% 20%, 70% 50%, 100% 80%, 80% 100%, 50% 70%, 20% 100%, 0 80%, 30% 50%, 0 20%);
  }

  /* Comments: a corner that is filled for an open thread, only an outline for a resolved one */
  .ls-comment-mark {
    position: absolute;
    top: 0;
    right: 0;
    z-index: 1;
    width: 13px;
    height: 13px;
    cursor: pointer;
  }

  .ls-comment-mark svg {
    position: absolute;
    top: 1px;
    right: 1px;
    width: 9px;
    height: 9px;
    fill: var(--ls-comment-mark, #b3480f);
    stroke: var(--ls-comment-mark, #b3480f);
    stroke-width: 1.25;
  }

  .ls-comment-mark.resolved svg {
    fill: none;
  }

  .ls-comment-preview {
    position: absolute;
    z-index: 12;
    display: flex;
    flex-direction: column;
    gap: 8px;
    box-sizing: border-box;
    overflow: auto;
    padding: 8px 10px;
    background: var(--ls-filter-menu-bg, #fff);
    color: var(--ls-text-color, #333);
    border: 1px solid var(--ls-comment-mark, #b3480f);
    border-radius: 4px;
    box-shadow: var(--_editor-shadow);
    font-size: 12px;
    white-space: normal;
    overflow-wrap: anywhere;
  }

  .ls-comment-text {
    white-space: pre-wrap;
  }

  .ls-find {
    position: absolute;
    top: 4px;
    right: 20px;
    z-index: 20;
    display: flex;
    box-sizing: border-box;
    max-width: calc(100% - 24px);
    align-items: center;
    gap: 4px;
    padding: 4px 6px;
    background: var(--ls-find-bg, #fff);
    border: 1px solid var(--_border-color);
    border-radius: 4px;
    box-shadow: var(--_editor-shadow);
  }

  .ls-find-input {
    width: 160px;
    min-width: 40px;
    padding: 2px 4px;
    font: inherit;
    border: 1px solid var(--_border-color);
    border-radius: 2px;
  }

  .ls-find-input:focus-visible,
  .ls-find-button:focus-visible {
    outline: var(--_focus-ring);
    outline-offset: 1px;
  }

  .ls-find-status {
    min-width: 5em;
    font-size: 12px;
    color: var(--ls-find-status-color, #555);
    text-align: center;
  }

  .ls-find-button {
    min-width: 24px;
    height: 24px;
    padding: 0 4px;
    font: inherit;
    color: inherit;
    background: transparent;
    border: 1px solid transparent;
    border-radius: 2px;
    cursor: pointer;
  }

  .ls-find-button:hover {
    background: var(--_header-bg);
    border-color: var(--_border-color);
  }

  /* A validation dropdown and a filter button can share a cell. */
  .ls-cell.filter-header,
  .ls-cell.choice-cell {
    padding-right: 26px;
  }

  .ls-cell.filter-header.choice-cell {
    padding-right: 48px;
  }

  .ls-cell.filter-header .ls-choice-button {
    right: 29px;
  }

  .ls-choice-button,
  .ls-filter-button {
    position: absolute;
    top: 50%;
    /* Clear of the fill handle in the corner */
    right: 7px;
    transform: translateY(-50%);
    display: flex;
    align-items: center;
    justify-content: center;
    width: 16px;
    height: 16px;
    color: var(--ls-filter-button-color, #555);
    background: var(--ls-filter-button-bg, #fff);
    border: 1px solid var(--_border-color);
    border-radius: 3px;
    cursor: pointer;
  }

  .ls-choice-button:hover,
  .ls-filter-button:hover {
    border-color: var(--ls-filter-active-color, #1a73e8);
  }

  .ls-filter-button.filtered {
    color: #fff;
    background: var(--ls-filter-active-color, #1a73e8);
    border-color: var(--ls-filter-active-color, #1a73e8);
  }

  /* Row numbers of a filtered table, which skip the hidden rows */
  .ls-row-header.filtered-row {
    color: var(--ls-filtered-row-header-color, #1a73e8);
  }

  .ls-choice-picker,
  .ls-filter-menu {
    position: absolute;
    z-index: 20;
    display: flex;
    flex-direction: column;
    gap: 6px;
    padding: 8px;
    overflow: auto;
    background: var(--ls-filter-menu-bg, #fff);
    border: 1px solid var(--_border-color);
    border-radius: 4px;
    box-shadow: var(--_editor-shadow);
    font-size: 13px;
  }

  .ls-choice-picker select {
    flex: 0 0 auto;
    font: inherit;
  }

  .ls-choice-picker option {
    white-space: pre-wrap;
    overflow-wrap: anywhere;
    padding: 4px;
  }

  .ls-paste-special {
    position: absolute;
    top: 8px;
    left: 50%;
    transform: translateX(-50%);
    z-index: 20;
    display: flex;
    flex-direction: column;
    gap: 6px;
    width: 220px;
    /* A short or narrow grid: it scrolls rather than being cut off */
    max-width: calc(100% - 16px);
    max-height: calc(100% - 16px);
    overflow: auto;
    padding: 10px;
    background: var(--ls-filter-menu-bg, #fff);
    border: 1px solid var(--_border-color);
    border-radius: 4px;
    box-shadow: var(--_editor-shadow);
    font-size: 13px;
  }

  .ls-paste-special-title {
    font-weight: 600;
  }

  .ls-paste-special-group {
    margin: 0;
    padding: 4px 8px;
    border: 1px solid var(--_border-color);
    border-radius: 3px;
  }

  .ls-filter-row {
    display: flex;
    gap: 6px;
  }

  .ls-filter-row > button {
    flex: 1 1 0;
  }

  .ls-filter-buttons {
    justify-content: flex-end;
  }

  .ls-filter-action,
  .ls-filter-ok {
    min-height: 26px;
    padding: 2px 8px;
    font: inherit;
    color: inherit;
    text-align: left;
    background: transparent;
    border: 1px solid var(--_border-color);
    border-radius: 3px;
    cursor: pointer;
  }

  .ls-filter-row > button,
  .ls-filter-ok {
    text-align: center;
  }

  .ls-filter-action:hover:not(:disabled) {
    background: var(--_header-bg);
  }

  .ls-filter-ok {
    color: #fff;
    background: var(--ls-filter-active-color, #1a73e8);
    border-color: var(--ls-filter-active-color, #1a73e8);
  }

  .ls-filter-action:disabled,
  .ls-filter-ok:disabled {
    opacity: 0.5;
    cursor: default;
  }

  .ls-filter-search {
    padding: 3px 6px;
    font: inherit;
    border: 1px solid var(--_border-color);
    border-radius: 3px;
  }

  .ls-filter-list {
    display: flex;
    flex-direction: column;
    min-height: 60px;
    max-height: 220px;
    overflow: auto;
    padding: 2px 0;
    border: 1px solid var(--_border-color);
    border-radius: 3px;
  }

  .ls-filter-option {
    display: flex;
    align-items: center;
    gap: 6px;
    padding: 2px 6px;
    cursor: pointer;
    white-space: nowrap;
  }

  .ls-filter-option > span {
    overflow: hidden;
    text-overflow: ellipsis;
  }

  .ls-filter-note {
    font-size: 12px;
    color: var(--ls-find-status-color, #555);
  }

  .ls-choice-picker :focus-visible,
  .ls-filter-menu button:focus-visible,
  .ls-filter-menu input:focus-visible {
    outline: var(--_focus-ring);
    outline-offset: 1px;
  }

  /*
   * Conditional formats. Bars and icons are decorative (the cell's hidden
   * label says what they mean); forced-colors mode drops fills, so there
   * highlighted cells get an edge marker and scales and bars a meter line.
   */
  .ls-cf-bar {
    position: absolute;
    top: 3px;
    bottom: 3px;
    z-index: -1;
    border-radius: 1px;
    background-color: var(--ls-data-bar-color, #8fb8ea);
    pointer-events: none;
  }

  .ls-cf-bar.negative {
    background-color: var(--ls-data-bar-negative-color, #f0a1a1);
  }

  .ls-cf-icon {
    display: inline-flex;
    flex: 0 0 auto;
    margin-right: 4px;
  }

  .ls-cf-meter {
    display: none;
  }

  @media (forced-colors: active) {
    /* Borders are drawn in the text's color there, and stand out from the grid's lines */
    .ls-cell {
      border-color: GrayText;
    }

    .ls-cell.cf-highlight::before {
      content: '';
      position: absolute;
      top: 0;
      bottom: 0;
      left: 0;
      width: 3px;
      background: Highlight;
      forced-color-adjust: none;
    }

    .ls-cf-bar,
    .ls-cf-meter {
      display: block;
      position: absolute;
      top: auto;
      bottom: 1px;
      height: 3px;
      z-index: 0;
      border-radius: 0;
      background: CanvasText;
      forced-color-adjust: none;
      pointer-events: none;
    }

    .ls-cf-meter {
      left: 0;
    }

    /* Negative bars are dashed, so the sign survives without color */
    .ls-cf-bar.negative {
      background: repeating-linear-gradient(90deg, CanvasText 0 2px, transparent 2px 4px);
    }
  }

  /*
   * Co-editors (\`collaborators\`): an outline in their colour and a name tag
   * inside the cell, so neither is clipped by headers or frozen panes. The
   * tag carries who it is (never the colour alone); the cell's hidden
   * label says it to screen readers.
   */
  .ls-presence {
    position: absolute;
    inset: 0;
    z-index: 2;
    border: 2px solid var(--_presence-color);
    pointer-events: none;
  }

  .ls-presence-tag {
    position: absolute;
    top: 0;
    right: 0;
    max-width: 100%;
    padding: 0 3px;
    font-size: 10px;
    line-height: 12px;
    font-weight: 600;
    overflow: hidden;
    text-overflow: ellipsis;
    white-space: nowrap;
    color: #fff;
    background-color: var(--_presence-color);
  }

  @media (forced-colors: active) {
    .ls-comment-mark svg {
      fill: CanvasText;
      stroke: CanvasText;
    }

    .ls-comment-mark.resolved svg {
      fill: none;
    }

    /* Backgrounds are taken away there */
    .ls-invalid-mark {
      forced-color-adjust: none;
      background: CanvasText;
    }

    .ls-presence {
      border-style: dashed;
      border-color: CanvasText;
    }

    .ls-presence-tag {
      border: 1px solid CanvasText;
    }
  }

  /* Visually hidden live region for screen reader announcements */
  /* Co-editors' changes (applyRemote()): a live region of its own, apart from the grid's two */
  .sr-only,
  .ls-remote-live {
    position: absolute;
    width: 1px;
    height: 1px;
    padding: 0;
    margin: -1px;
    overflow: hidden;
    clip: rect(0, 0, 0, 0);
    border: 0;
  }
`;
