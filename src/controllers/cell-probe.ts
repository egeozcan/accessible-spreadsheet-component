/**
 * Asks the browser what text and colors in a cell come to: how wide a text
 * is in the cell's font, with the letter spacing the reader has set, and
 * which color a fill, a CSS variable or a style sheet gives a cell. Both are
 * read once and kept until the theme or the font changes.
 */
import type { CellFormat } from '../types.js';

/** The part of a format that decides how wide text is. */
export type FontFormat = Pick<CellFormat, 'bold' | 'italic' | 'fontSize' | 'fontFamily'>;

/** How often a character is repeated to measure it, since elements have whole px widths. */
const REPEAT = 20;
/** Measured together, in one layout, when a font is first seen: what numbers are written with. */
const COMMON = '0123456789.,-+()%$€E#:/ ';

interface FontWidths {
  widths: Map<string, number>;
  /** Of the common characters */
  widest: number;
}

/** A font family with the grid's own behind it, for readers who don't have it. */
export const fontFamilyCss = (family: string): string => `${family}, var(--ls-font-family, system-ui, sans-serif)`;

export class CellProbe {
  private readonly _fonts = new Map<string, FontWidths>();
  private readonly _colors = new Map<string, string>();
  private _observer: ResizeObserver | null = null;
  private _observed: HTMLElement | null = null;
  private _size = '';
  /** Something was asked before there was an element to measure in */
  private _unmet = false;

  /**
   * @param _root - An empty, hidden element inside the grid that has its font and colors
   * @param _changed - The theme, font or line height changed: what was drawn by the old one is out of date
   */
  constructor(
    private readonly _root: () => HTMLElement | null,
    private readonly _changed: () => void
  ) {}

  /** Follow changes of the font. The colors' are reported by the element itself (`themeChanged()`), through a transition. */
  connect(): void {
    const root = this._root();
    if (!root || this._observed === root) return;
    this.disconnect();
    this._observed = root;
    if (this._unmet) this._reset();
    document.fonts?.addEventListener?.('loadingdone', this._fontsLoaded);
    if (typeof ResizeObserver === 'undefined') return;
    const sample = document.createElement('span');
    sample.className = 'ls-cell-sample';
    root.append(sample);
    const size = () => `${sample.offsetWidth}x${sample.offsetHeight}`;
    this._size = size();
    this._observer = new ResizeObserver(() => {
      if (size() === this._size) return;
      this._size = size();
      this._reset();
    });
    this._observer.observe(sample);
  }

  disconnect(): void {
    document.fonts?.removeEventListener?.('loadingdone', this._fontsLoaded);
    this._observer?.disconnect();
    this._observer = null;
    this._observed?.replaceChildren();
    this._observed = null;
    this._fonts.clear();
    this._colors.clear();
  }

  private readonly _fontsLoaded = (): void => this._reset();

  readonly themeChanged = (): void => this._reset();

  private _reset(): void {
    this._unmet = false;
    this._fonts.clear();
    this._colors.clear();
    this._changed();
  }

  /** The width of a text in px; 0 when nothing can be measured (no layout yet). */
  width(text: string, font: FontFormat = {}): number {
    const known = this._font(font);
    if (!known) return 0;
    let width = 0;
    let missing: Set<string> | null = null;
    for (const char of text) {
      const w = known.widths.get(char);
      if (w === undefined) (missing ??= new Set()).add(char);
      else width += w;
    }
    if (!missing) return width;
    this._measure(known, font, [...missing]);
    return this.width(text, font);
  }

  /** Whether a text surely fits, found without adding it up; false when it has to be measured. */
  surelyFits(text: string, width: number, font: FontFormat = {}): boolean {
    const known = this._font(font);
    return !known || (text.length * known.widest <= width && /^[ -~]*$/.test(text));
  }

  private _font(font: FontFormat): FontWidths | null {
    const key = `${font.bold ? 'b' : ''}${font.italic ? 'i' : ''}${font.fontSize ?? ''}|${font.fontFamily ?? ''}`;
    let known = this._fonts.get(key);
    if (!known) {
      known = { widths: new Map(), widest: 0 };
      this._measure(known, font, [...COMMON]);
      known.widest = Math.max(...known.widths.values());
      if (!(known.widest > 0)) {
        this._unmet = true;
        return null;
      }
      this._fonts.set(key, known);
    }
    return known;
  }

  private _measure(known: FontWidths, font: FontFormat, chars: string[]): void {
    const root = this._root();
    const line = document.createElement('div');
    if (font.bold) line.style.fontWeight = 'bold';
    if (font.italic) line.style.fontStyle = 'italic';
    if (font.fontSize) line.style.fontSize = `${font.fontSize}px`;
    if (font.fontFamily) line.style.fontFamily = fontFamilyCss(font.fontFamily);
    const spans = chars.map((char) => {
      const span = document.createElement('span');
      span.textContent = char.repeat(REPEAT);
      line.append(span);
      return span;
    });
    root?.append(line);
    // `offsetWidth` knows nothing of a zoomed or scaled page around the grid, as the column widths don't
    spans.forEach((span, i) => known.widths.set(chars[i], root ? span.offsetWidth / REPEAT : 0));
    line.remove();
  }

  /**
   * The background a cell has, as `rgb()` where the browser says so.
   *
   * @param classes - Classes the background may come from
   * @param fill - The cell's own fill, which wins; any CSS color
   */
  background(classes: string, fill?: string): string {
    const key = `${classes}|${fill ?? ''}`;
    let color = this._colors.get(key);
    if (color === undefined) {
      const root = this._root();
      if (!root) {
        this._unmet = true;
        return fill ?? '#ffffff';
      }
      const cell = document.createElement('div');
      cell.className = `ls-cell ${classes}`;
      if (fill) cell.style.backgroundColor = fill;
      root.append(cell);
      const own = getComputedStyle(cell).backgroundColor;
      // See-through: what is behind the cells
      color = isClear(own) ? getComputedStyle(root).backgroundColor : own;
      cell.remove();
      if (!color || isClear(color)) color = '#ffffff';
      if (this._colors.size > 500) this._colors.clear();
      this._colors.set(key, color);
    }
    return color;
  }
}

const isClear = (color: string): boolean => color === '' || color === 'transparent' || /^rgba\(.*,\s*0\)$|\/\s*0\)$/.test(color);
