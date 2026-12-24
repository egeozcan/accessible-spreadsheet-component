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
  /** Something was asked before there was an element to measure in, and what is drawn depends on it */
  private _unmet = false;
  /** Texts asked about then, which count as fitting: by font the most room a character of them can take */
  private readonly _asked = new Map<string, { font: FontFormat; room: number }>();

  /**
   * @param _root - An empty, hidden element inside the grid that has its font and colors
   * @param _changed - The theme, font or line height changed: what was drawn by the old one is out of date
   */
  constructor(
    private readonly _root: () => HTMLElement | null,
    private readonly _changed: () => void
  ) {}

  /**
   * Follow changes of the font. The colors' are reported by the element itself (`themeChanged()`), through a transition.
   *
   * @param also - What else is to be read from the layout in which this is measured
   */
  connect(also?: () => void): void {
    const root = this._root();
    if (!root || this._observed === root) return;
    this.disconnect();
    this._observed = root;
    const sample = document.createElement('span');
    sample.className = 'ls-cell-sample';
    root.append(sample);
    const size = () => `${sample.offsetWidth}x${sample.offsetHeight}`;
    // Read together, in the layout the grid needs anyway
    const asked = [...this._asked.values()];
    const known = this._learn(asked.map(({ font }) => font), () => {
      this._size = size();
      also?.();
    });
    this._asked.clear();
    if (this._unmet || known.some(({ widest }, i) => widest > asked[i].room)) {
      this._unmet = false;
      this._changed();
    }
    document.fonts?.addEventListener?.('loadingdone', this._fontsLoaded);
    if (typeof ResizeObserver === 'undefined') return;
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

  /** Where things are measured; null before the first drawing */
  private get _element(): HTMLElement | null {
    return this._observed ?? this._root();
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
    this._measure([{ known, font, chars: [...missing] }]);
    return this.width(text, font);
  }

  /** Whether a text surely fits, found without adding it up; false when it has to be measured. */
  surelyFits(text: string, width: number, font: FontFormat = {}): boolean {
    if (!this._element && isPlain(text)) {
      // Found out once there is something to measure in, for all texts of the first drawing together
      const key = keyOf(font);
      const asked = this._asked.get(key);
      const room = width / Math.max(1, text.length);
      if (!asked) this._asked.set(key, { font, room });
      else if (room < asked.room) asked.room = room;
      return true;
    }
    const known = this._font(font);
    return !known || (text.length * known.widest <= width && isPlain(text));
  }

  /** @returns null when nothing can be measured: not drawn yet, or hidden */
  private _font(font: FontFormat): FontWidths | null {
    if (!this._element) {
      this._unmet = true;
      return null;
    }
    const known = this._fonts.get(keyOf(font)) ?? this._learn([font])[0];
    if (known.widest > 0) return known;
    // Hidden: measured again when the size of the sample says that it no longer is
    this._unmet = true;
    return null;
  }

  /** Measure the common characters of fonts seen for the first time. */
  private _learn(fonts: readonly FontFormat[], also?: () => void): FontWidths[] {
    const learned = fonts.map((font) => ({ font, chars: [...COMMON], known: { widths: new Map<string, number>(), widest: 0 } }));
    this._measure(learned, also);
    for (const { font, known } of learned) {
      known.widest = Math.max(...known.widths.values());
      this._fonts.set(keyOf(font), known);
    }
    return learned.map(({ known }) => known);
  }

  /** @param also - What else is to be read from the same layout */
  private _measure(wanted: ReadonlyArray<{ known: FontWidths; font: FontFormat; chars: string[] }>, also?: () => void): void {
    const lines = wanted.map(({ font, chars }) => {
      const line = document.createElement('div');
      if (font.bold) line.style.fontWeight = 'bold';
      if (font.italic) line.style.fontStyle = 'italic';
      if (font.fontSize) line.style.fontSize = `${font.fontSize}px`;
      if (font.fontFamily) line.style.fontFamily = fontFamilyCss(font.fontFamily);
      const spans = chars.map((char) => {
        const span = document.createElement('span');
        span.textContent = char.repeat(REPEAT);
        return span;
      });
      line.append(...spans);
      return { line, spans };
    });
    this._element!.append(...lines.map(({ line }) => line));
    // `offsetWidth` knows nothing of a zoomed or scaled page around the grid, as the column widths don't
    lines.forEach(({ spans }, i) => spans.forEach((span, j) => wanted[i].known.widths.set(wanted[i].chars[j], span.offsetWidth / REPEAT)));
    also?.();
    for (const { line } of lines) line.remove();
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
      const root = this._element;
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

const keyOf = ({ bold, italic, fontSize, fontFamily }: FontFormat): string =>
  `${bold ? 'b' : ''}${italic ? 'i' : ''}${fontSize ?? ''}|${fontFamily ?? ''}`;

/** ASCII only: of what it is written with, `%` is about as wide as anything */
const isPlain = (text: string): boolean => /^[ -~]*$/.test(text);

const isClear = (color: string): boolean => color === '' || color === 'transparent' || /^rgba\(.*,\s*0\)$|\/\s*0\)$/.test(color);
