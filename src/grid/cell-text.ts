/**
 * The text of a cell: what is drawn in its column's width, and what is said
 * where that is not the same. A number is never cut off, since a part of it
 * reads as another number; one that is negative by color or brackets only is
 * said with a minus.
 */
import { html } from 'lit';
import type { CellProbe, FontFormat } from '../controllers/cell-probe.js';
import { displayCell, displayText, hasTextFormat, numberFormatOf, plainNumber } from '../engine/display.js';
import type { FormulaEngine } from '../engine/formula-engine.js';
import { readableColor } from '../formats/contrast.js';
import { fitNumber } from '../formats/fit.js';
import { formatGeneral } from '../formats/number.js';
import type { RenderedFormat } from '../formats/render.js';
import type { Localization } from '../i18n/messages.js';
import type { LocaleDefinition } from '../locale/locale.js';
import type { CellData, OverflowNumbers } from '../types.js';
import { saidLines } from '../utils/line-breaks.js';

export interface TextHost {
  readonly engine: FormulaEngine;
  readonly l10n: Localization;
  /** The reader's; null when none is set */
  readonly locale: LocaleDefinition | null;
  readonly overflowNumbers: OverflowNumbers;
  readonly probe: CellProbe;
}

export interface CellText {
  /** What is said, and copied, found and filtered */
  said: string;
  /** What is drawn */
  shown: string;
  /** The whole text, where it is not all drawn */
  title?: string;
  /** `*x`: what goes between the text before and after index `at` */
  fill?: { at: number; text: string };
  /** The format code's color, as written */
  color?: string;
  /** Its spaces are part of the format */
  spaced?: boolean;
}

const NOTHING: CellText = Object.freeze({ said: '', shown: '' });
/** Columns are whole px wide, texts are not. */
const TOLERANCE = 0.5;
const MOST_FILLERS = 1000;

export class CellTexts {
  private readonly _readable = new Map<string, string>();

  constructor(private readonly _host: TextHost) {}

  /** The text of a cell as its reader sees it, not cut to its column. */
  shown(key: string, cell: CellData | undefined, sheet?: string): string {
    if (!cell) return '';
    const { engine, locale } = this._host;
    if (cell.displayValue === '' || (!locale && !hasTextFormat(cell))) return cell.displayValue;
    return displayText(engine, key, cell, sheet, { locale: locale ?? undefined });
  }

  /** The text of a cell for those who hear it. */
  said(key: string, cell: CellData | undefined): string {
    return saidLines(this.view(key, cell, null).said);
  }

  /** @param space - The px the text has, in the cell's font; null when nothing is drawn */
  view(key: string, cell: CellData | undefined, space: { width: number; font: FontFormat } | null): CellText {
    if (!cell) return NOTHING;
    const { engine, locale, probe, overflowNumbers } = this._host;
    const isNumber = cell.type === 'number';
    const format = isNumber || cell.format?.numberFormat ? numberFormatOf(engine, key, cell) : undefined;
    const custom = format?.type === 'custom';
    const rendered: RenderedFormat = custom ? displayCell(engine, key, cell, undefined, { locale: locale ?? undefined }) : { text: this.shown(key, cell) };
    const { text, fill } = rendered;
    if (!isNumber && !custom) return { said: text, shown: text };

    const value = isNumber ? plainNumber(engine, key, cell) : 0;
    const said = isNumber ? this._saidNumber(rendered, value, custom) : text;
    const view: CellText = { said, shown: text };
    if (rendered.color) view.color = rendered.color;
    if (custom && isNumber) view.spaced = true;

    const measured = space !== null && !(space.width > 0 && probe.surelyFits(text, space.width, space.font));
    const measure = (t: string) => probe.width(t, space!.font);
    if (rendered.unshowable) {
      const mark = measured ? measure('#') : 0;
      if (mark > 0) view.shown = '#'.repeat(Math.max(1, Math.floor(space!.width / mark)));
      view.title = said;
    } else if (isNumber && measured && overflowNumbers === 'fit' && measure(text) > space!.width + TOLERANCE) {
      const width = Math.max(0, space!.width + TOLERANCE);
      view.shown = fitNumber(value, format, width, measure, locale ?? undefined);
      view.title = tidy(text);
    } else if (fill) {
      const one = space && fill.char !== ' ' ? measure(fill.char) : 0;
      const count = one > 0 ? Math.floor((space!.width - measure(text)) / one) : 0;
      view.fill = { at: fill.at, text: fill.char.repeat(Math.max(0, Math.min(MOST_FILLERS, count))) };
    }
    return view;
  }

  private _saidNumber(rendered: RenderedFormat, value: number, custom: boolean): string {
    const { l10n } = this._host;
    const { format: strings } = l10n.strings;
    if (rendered.unshowable) return value < 0 ? l10n.t(strings.negativeDate) : l10n.t(strings.notShowable, { value: formatGeneral(value, l10n.locale) });
    if (rendered.negative) return l10n.t(strings.negativeNumber, { value: tidy(rendered.text.replace(/[()]/g, '')) });
    return custom ? tidy(rendered.text) : rendered.text;
  }

  /**
   * A format code's color where it can be read on the cell's background,
   * else the nearest one that can.
   *
   * @param classes - The classes the cell's background may come from
   * @param fill - The fill it has itself
   */
  colorOn(color: string, classes: string, fill: string | undefined): string {
    const background = this._host.probe.background(classes, fill);
    const key = `${color}|${background}`;
    let readable = this._readable.get(key);
    if (readable === undefined) {
      readable = readableColor(color, background);
      if (this._readable.size > 500) this._readable.clear();
      this._readable.set(key, readable);
    }
    return readable;
  }
}

/** Spaces that line numbers up say nothing. */
const tidy = (text: string): string => text.replace(/\s+/g, ' ').trim();

/** Whether what is said needs text of its own beside what is drawn. */
export const saidApart = ({ said, shown, fill }: CellText): boolean => said !== shown || fill !== undefined;

export const textClasses = ({ spaced, fill }: CellText): string => `${spaced ? 'spaced' : ''} ${fill ? 'filled' : ''}`;

/** What is drawn: the text, with a filling character on both sides of what is left. */
export function drawnText({ shown, fill }: CellText): unknown {
  if (!fill) return shown;
  return html`<span>${shown.slice(0, fill.at)}</span><span class="cell-filler">${fill.text}</span><span>${shown.slice(fill.at)}</span>`;
}
