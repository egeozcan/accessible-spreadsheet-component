/** What a cell looks like: its format as inline styles, and what conditional formats draw in it. */
import { html, nothing } from 'lit';
import { conditionalIcon } from '../components/conditional-icons.js';
import { inlineStyle } from '../directives/inline-style.js';
import { fontFamilyCss } from '../controllers/cell-probe.js';
import type { CellBorders, CellFormat, ConditionalFormatResult, ConditionalFormatStyle } from '../types.js';
import { CELL_PADDING, borderStyles } from './cell-borders.js';

const JUSTIFY = { left: 'flex-start', center: 'center', right: 'flex-end' };
const ALIGN = { top: 'flex-start', middle: 'center', bottom: 'flex-end' };

/** One step of an indent, in px. */
const INDENT = 9;

/** What a cell has beside its text, in px: its padding and indent, and the buttons in it. */
export interface CellRoom {
  left: number;
  right: number;
}

/** @param buttons - Px taken by buttons at the right end, padding included */
export function cellRoom(format: CellFormat | undefined, buttons = 0): CellRoom {
  const indent = (format?.indent ?? 0) * INDENT;
  const align = format?.textAlign ?? 'left';
  return {
    left: CELL_PADDING + (align === 'left' ? indent : 0),
    right: (buttons || CELL_PADDING) + (align === 'right' ? indent : 0),
  };
}

/** What a cell shows apart from its format. */
export interface CellLook {
  /** The color of its number format's code: over the cell's own, under a conditional format's */
  color?: string;
  room: CellRoom;
  edges: CellBorders | null;
}

/**
 * A format as inline styles. `conditional` is the style of the
 * conditional-format rules that apply to the cell, merged over its own format
 * for display only.
 */
export function cellStyles(format: CellFormat | undefined, conditional?: ConditionalFormatStyle, look?: CellLook): Record<string, string> {
  const styles: Record<string, string> = look?.edges ? borderStyles(look.edges, look.room) : {};
  if (!format && !conditional) return styles;
  const fmt: CellFormat = { ...format, ...conditional };
  if (look?.color && !conditional?.textColor) fmt.textColor = look.color;

  if (fmt.bold) styles['font-weight'] = 'bold';
  if (fmt.italic) styles['font-style'] = 'italic';
  const decorations: string[] = [];
  if (fmt.underline) decorations.push('underline');
  if (fmt.strikethrough) decorations.push('line-through');
  if (decorations.length > 0) styles['text-decoration'] = decorations.join(' ');

  if (fmt.textColor) styles.color = fmt.textColor;
  if (fmt.backgroundColor) styles['background-color'] = fmt.backgroundColor;
  if (fmt.fontSize) styles['font-size'] = `${fmt.fontSize}px`;
  if (fmt.fontFamily) styles['font-family'] = fontFamilyCss(fmt.fontFamily);
  if (look && fmt.indent) {
    const side = fmt.textAlign === 'right' ? 'right' : 'left';
    if (fmt.textAlign !== 'center') styles[`padding-${side}`] ??= `${look.room[side]}px`;
  }

  if (fmt.textAlign) {
    styles['text-align'] = fmt.textAlign;
    styles['justify-content'] = JUSTIFY[fmt.textAlign];
  }
  if (fmt.verticalAlign) styles['align-items'] = ALIGN[fmt.verticalAlign];
  if (fmt.wrap) {
    // Its line breaks count too
    styles['white-space'] = 'pre-line';
    styles['overflow-wrap'] = 'anywhere';
  }
  return styles;
}

/** Classes for a cell that conditional formats apply to. */
export function conditionalClasses(cf: ConditionalFormatResult): string {
  const graphics = (cf.dataBar ? 1 : 0) + (cf.icon ? 1 : 0) + (cf.scale !== undefined ? 1 : 0);
  // A highlight rule matched: forced-colors mode marks the cell, since it drops the fill
  return cf.ruleIds.length > graphics ? 'cf-match cf-highlight' : 'cf-match';
}

/** Whether a data bar or icon replaces the value on screen (it stays in the accessible name). */
export function conditionalHidesValue(cf: ConditionalFormatResult): boolean {
  return cf.dataBar?.showValue === false || cf.icon?.showValue === false;
}

/** The data bar, icon and forced-colors scale meter of a cell. All decorative: the label carries the meaning. */
export function conditionalGraphics(cf: ConditionalFormatResult): unknown {
  const bar = cf.dataBar;
  const percent = (n: number) => `${Math.round(n * 1000) / 10}%`;
  return html`
    ${bar
      ? html`<span
          class="ls-cf-bar ${bar.negative ? 'negative' : ''}"
          aria-hidden="true"
          style=${inlineStyle({
            left: percent(bar.start),
            width: percent(bar.size),
            ...(bar.color ? { 'background-color': bar.color } : {}),
          })}
        ></span>`
      : nothing}
    ${cf.scale !== undefined
      ? html`<span class="ls-cf-meter" aria-hidden="true" style=${inlineStyle({ width: percent(cf.scale) })}></span>`
      : nothing}
    ${cf.icon
      ? html`<span class="ls-cf-icon" aria-hidden="true">${conditionalIcon(cf.icon.set, cf.icon.index)}</span>`
      : nothing}
  `;
}
