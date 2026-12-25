/**
 * Cell formats on the clipboard: as inline styles that other programs read
 * (with Excel's `mso-number-format`), back from the styles that Excel and
 * Google Sheets write, and checked when they come as JSON from another grid.
 */
import { isFontFamily } from '../engine/workbook.js';
import { BORDER_SIDES, BORDER_STYLES, edgeCss } from '../formats/borders.js';
import { storableColor } from '../formats/color.js';
import { parseColor } from '../formats/contrast.js';
import { isFontSize } from '../formats/font-size.js';
import { formatCodeOf, isStorableCode, optionsForCode } from '../formats/options.js';
import type { BorderEdge, BorderStyle, CellBorders, CellFormat, NumberFormatOptions } from '../types.js';

const MAX_INDENT = 15;
/** Px of one step of an indent, for programs that don't know `mso-char-indent-count` */
const INDENT = 9;

/** A color as it can be stored; undefined for one that can't be. */
const readColor = (value: unknown): string | undefined => (typeof value === 'string' && storableColor(value)) || undefined;

// ─── Writing ───

/** Everything that is not a letter or digit with a backslash, a quote by its number: what Excel writes and reads. */
const msoEscape = (code: string): string => code.replace(/[^\p{L}\p{N}]/gu, (char) => (char === '"' ? '\\0022' : `\\${char}`));

/** A format as the text of a `style` attribute. */
export function formatToStyle(format: CellFormat): string {
  const parts: string[] = [];
  if (format.bold) parts.push('font-weight: bold');
  if (format.italic) parts.push('font-style: italic');
  const decorations: string[] = [];
  if (format.underline) decorations.push('underline');
  if (format.strikethrough) decorations.push('line-through');
  if (decorations.length > 0) parts.push(`text-decoration: ${decorations.join(' ')}`);
  if (format.textColor) parts.push(`color: ${format.textColor}`);
  if (format.backgroundColor) parts.push(`background-color: ${format.backgroundColor}`);
  if (format.textAlign) parts.push(`text-align: ${format.textAlign}`);
  if (format.verticalAlign) parts.push(`vertical-align: ${format.verticalAlign}`);
  if (format.wrap) parts.push('white-space: normal');
  if (format.fontFamily) parts.push(`font-family: ${format.fontFamily}`);
  if (format.fontSize) parts.push(`font-size: ${format.fontSize}px`);
  if (format.indent) {
    const side = format.textAlign === 'right' ? 'right' : 'left';
    parts.push(`padding-${side}: ${format.indent * INDENT}px`, `mso-char-indent-count: ${format.indent}`);
  }
  for (const side of BORDER_SIDES) {
    const edge = format.borders?.[side];
    // Its own color, not one of this page's variables
    if (edge) parts.push(`border-${side}: ${edgeCss({ ...edge, color: edge.color ?? 'windowtext' })}`);
  }
  if (format.numberFormat) parts.push(`mso-number-format: "${msoEscape(formatCodeOf(format.numberFormat))}"`);
  return parts.join('; ');
}

// ─── Reading ───

/** A style in pieces: quoted text and what is behind a backslash stay whole, so that no `;` or `}` in them counts. */
const pieces = (css: string): string[] => css.match(/"(?:\\[^]|[^"\\])*"?|'(?:\\[^]|[^'\\])*'?|\\[^]?|[;{}]|[^;{}"'\\]+/g) ?? [];

/** A longer style is not read: Excel's have a few hundred characters. */
const MAX_STYLE = 4000;

/** The declarations of a style, by lower-case property. */
function declarations(style: string): Map<string, string> {
  const out = new Map<string, string>();
  if (style.length > MAX_STYLE) return out;
  let text = '';
  for (const piece of [...pieces(style), ';']) {
    if (piece !== ';') {
      text += piece;
      continue;
    }
    const colon = text.indexOf(':');
    const value = text.slice(colon + 1).trim();
    if (colon > 0 && value !== '') out.set(text.slice(0, colon).trim().toLowerCase(), value);
    text = '';
  }
  return out;
}

/**
 * HTML without its style elements, and what is in them. The browser would
 * read them as style sheets while it parses the HTML, though nothing is shown,
 * and rules nested thousands deep in one take the page down with them.
 */
export function takeStyles(html: string): { rest: string; css: string } {
  const start = /<style(?=[\s/>])/gi;
  const end = /<\/style(?=[\s/>])/gi;
  const css: string[] = [];
  let rest = '';
  let last = 0;
  for (let found = start.exec(html); found; found = start.exec(html)) {
    // A space, so that what was around it can't become a tag
    rest += `${html.slice(last, found.index)} `;
    const open = html.indexOf('>', start.lastIndex);
    end.lastIndex = open;
    const close = open < 0 ? null : end.exec(html);
    if (!close) {
      // Not closed: the rest is read as if its tags were not there
      return { rest: rest + html.slice(start.lastIndex).replace(start, ' '), css: css.join('\n') };
    }
    css.push(html.slice(open + 1, close.index));
    last = html.indexOf('>', close.index) + 1;
    if (last === 0) return { rest, css: css.join('\n') };
    start.lastIndex = last;
  }
  return { rest: rest + html.slice(last), css: css.join('\n') };
}

/** More rules than Excel has formats for a sheet are not read. */
const MAX_RULES = 5000;

/**
 * The class rules of a style sheet (`.xl65 { … }`): Excel's formats, each
 * what differs from its standard cell. Rules for elements (`td { … }`) are
 * that standard, and would put a format on every cell.
 */
export function classRules(css: string): Map<string, string> {
  const rules = new Map<string, string>();
  let selector = '';
  let text = '';
  for (const piece of pieces(css)) {
    if (piece === '{') selector = text;
    else if (piece === '}') {
      for (const [name] of selector.matchAll(/(?<=\.)[\w-]+(?=\s*(?:,|$))/g)) {
        const rule = `${rules.get(name) ?? ''}${text};`;
        if (rules.size < MAX_RULES && rule.length <= MAX_STYLE) rules.set(name, rule);
      }
      selector = '';
      if (rules.size >= MAX_RULES) break;
    } else {
      text += piece;
      continue;
    }
    text = '';
  }
  return rules;
}

/** Excel's names for formats in `mso-number-format`; dates and times in the order of its en-US version. */
const NAMED_CODES: Record<string, string> = {
  general: 'General', fixed: '0.00', standard: '#,##0.00', percent: '0.00%', scientific: '0.00E+00', currency: '$#,##0.00',
  'short date': 'm/d/yyyy', 'medium date': 'd-mmm-yy', 'long date': 'dddd, mmmm d, yyyy', 'general date': 'm/d/yyyy h:mm',
  'short time': 'h:mm', 'medium time': 'h:mm AM/PM', 'long time': 'h:mm:ss AM/PM',
};

/** @returns undefined for no number format, or one that can't be read */
function readNumberFormat(value: string): NumberFormatOptions | undefined {
  const inner = /^(["'])([^]*)\1$/.exec(value)?.[2] ?? value;
  const text = inner.replace(/\\(?:([0-9a-f]{4})|([^]))/gi, (_, hex: string | undefined, char: string) => (hex ? String.fromCharCode(parseInt(hex, 16)) : char));
  const code = NAMED_CODES[text.toLowerCase()] ?? text;
  return isStorableCode(code) ? (optionsForCode(code) ?? undefined) : undefined;
}

/** A CSS length in px; NaN for one in another unit than px and pt, or with more digits than any program writes. */
function pixels(text: string): number {
  const [, number, unit] = /^(\d{1,6}(?:\.\d{1,20})?|\.\d{1,20})\s*(px|pt)?$/i.exec(text) ?? [];
  return number === undefined ? NaN : Number(number) * (unit?.toLowerCase() === 'pt' ? 4 / 3 : 1);
}

const LINE_WIDTHS: Record<string, number> = { thin: 1, medium: 2, thick: 3 };

function lineStyle(kind: string, width: number): BorderStyle | null {
  switch (kind) {
    case 'double':
    case 'dotted':
      return kind;
    case 'hairline':
      return 'hair';
    case 'dashed':
    case 'dot-dash':
    case 'dot-dot-dash':
    case 'dot-dash-slanted':
      return 'dashed';
    case 'solid':
      // Excel's lines are 0.5, 1 and 1.5pt wide, those of a page 1, 2 and 3px
      return width === 0 ? null : width < 1.1 ? 'thin' : width <= 2 ? 'medium' : 'thick';
    default:
      return null;
  }
}

/** `border: .5pt solid windowtext`; null for none. */
function readEdge(value: string): BorderEdge | null {
  let width = LINE_WIDTHS.medium;
  let style = '';
  const rest: string[] = [];
  for (const word of value.match(/[^\s(]+(?:\([^()]{0,100}\))?/g) ?? []) {
    const px = LINE_WIDTHS[word.toLowerCase()] ?? pixels(word);
    if (!Number.isNaN(px)) width = /pt$/i.test(word) && parseFloat(word) >= 1.5 ? LINE_WIDTHS.thick : px;
    else if (style === '' && /^(none|hidden|solid|double|dotted|dashed|hairline|dot-)/i.test(word)) style = word.toLowerCase();
    else rest.push(word);
  }
  const line = lineStyle(style, width);
  const color = ownColor(rest.join(' '));
  return line && { style: line, ...(color ? { color } : {}) };
}

/** A color of the format, not that of the program or of the text around it. */
const ownColor = (value: string | undefined): string | undefined =>
  value && /^(windowtext|window|currentcolor|inherit|initial|unset|auto|automatic|none|transparent)$/i.test(value) ? undefined : readColor(value);

/**
 * The format a style stands for, as far as it says one.
 *
 * `vertical-align` and `white-space` are deliberately not read: Google
 * Sheets and Excel write them on every cell as their defaults, which would
 * put a format on every pasted cell. They round-trip via `data-format`.
 */
export function styleToFormat(style: string): CellFormat | undefined {
  const css = declarations(style);
  const get = (name: string) => css.get(name)?.toLowerCase();
  const format: CellFormat = {};

  const weight = get('font-weight');
  if (weight === 'bold' || parseInt(weight ?? '', 10) >= 600) format.bold = true;
  if (get('font-style') === 'italic') format.italic = true;
  const decoration = `${get('text-decoration') ?? ''} ${get('text-decoration-line') ?? ''}`;
  if (decoration.includes('underline')) format.underline = true;
  if (decoration.includes('line-through')) format.strikethrough = true;

  const color = ownColor(css.get('color'));
  if (color) format.textColor = color;
  const fill = ownColor(css.get('background-color') ?? css.get('background'));
  // `background` may hold a picture and more; it counts as a color only when it is one
  if (fill && (css.has('background-color') || parseColor(fill))) format.backgroundColor = fill;

  const align = get('text-align');
  if (align === 'left' || align === 'center' || align === 'right') format.textAlign = align;
  const indent = Number(get('mso-char-indent-count') ?? 0);
  if (Number.isInteger(indent) && indent > 0 && indent <= MAX_INDENT) format.indent = indent;

  // The first of the names: the others are for where it is missing
  const family = /^\s*("[^"]*"|'[^']*'|[^,"']+)/.exec(css.get('font-family') ?? '')?.[1].replace(/["']/g, '').trim();
  if (isFontFamily(family) && !/^(inherit|initial|unset)$/i.test(family)) format.fontFamily = family;
  const size = Math.round(pixels(get('font-size') ?? ''));
  if (isFontSize(size)) format.fontSize = size;

  const borders: CellBorders = {};
  for (const side of BORDER_SIDES) {
    const line = css.get(`border-${side}`) ?? css.get('border');
    const edge = line ? readEdge(line) : null;
    if (edge) borders[side] = edge;
  }
  if (Object.keys(borders).length > 0) format.borders = borders;

  const numberFormat = css.get('mso-number-format');
  if (numberFormat) {
    const options = readNumberFormat(numberFormat);
    if (options) format.numberFormat = options;
  }
  return Object.keys(format).length > 0 ? format : undefined;
}

/**
 * Reads the formats of cells with the class rules of their style sheet. What
 * is the same in many cells is read once: a clipboard can have few different
 * styles and many cells, or be made to take long.
 *
 * @param css - The text of the style sheets
 */
export function styleReader(css: string): (classes: Iterable<string>, own: string) => CellFormat | undefined {
  const rules = classRules(css);
  const known = new Map<string, CellFormat | undefined>();
  return (classes, own) => {
    let style = '';
    for (const name of classes) {
      style += `${rules.get(name) ?? ''};`;
      if (style.length > MAX_STYLE) return undefined;
    }
    style += own;
    if (!known.has(style)) known.set(style, styleToFormat(style));
    const format = known.get(style);
    return format && { ...format };
  };
}

// ─── Checking ───

type Json = Record<string, unknown>;

const isObject = (raw: unknown): raw is Json => !!raw && typeof raw === 'object' && !Array.isArray(raw);

/** What of a parsed `data-format` attribute is a format: the clipboard can hold anything. */
export function sanitizeFormat(raw: unknown): CellFormat | undefined {
  if (!isObject(raw)) return undefined;
  const format: CellFormat = {};
  for (const key of ['bold', 'italic', 'underline', 'strikethrough', 'wrap'] as const) {
    const value = raw[key];
    if (typeof value === 'boolean') format[key] = value;
  }
  for (const key of ['textColor', 'backgroundColor'] as const) {
    const color = readColor(raw[key]);
    if (color) format[key] = color;
  }
  if (raw.textAlign === 'left' || raw.textAlign === 'center' || raw.textAlign === 'right') format.textAlign = raw.textAlign;
  if (raw.verticalAlign === 'top' || raw.verticalAlign === 'middle' || raw.verticalAlign === 'bottom') format.verticalAlign = raw.verticalAlign;
  if (isFontSize(raw.fontSize)) format.fontSize = raw.fontSize;
  if (isFontFamily(raw.fontFamily)) format.fontFamily = raw.fontFamily;
  if (Number.isInteger(raw.indent) && (raw.indent as number) > 0 && (raw.indent as number) <= MAX_INDENT) format.indent = raw.indent as number;
  const borders = sanitizeBorders(raw.borders);
  if (borders) format.borders = borders;
  const numberFormat = sanitizeNumberFormat(raw.numberFormat);
  if (numberFormat) format.numberFormat = numberFormat;
  return Object.keys(format).length > 0 ? format : undefined;
}

function sanitizeBorders(raw: unknown): CellBorders | undefined {
  if (!isObject(raw)) return undefined;
  const borders: CellBorders = {};
  for (const side of BORDER_SIDES) {
    const edge = raw[side];
    if (!isObject(edge)) continue;
    const style = BORDER_STYLES.find((known) => known === edge.style);
    const color = readColor(edge.color);
    if (style) borders[side] = { style, ...(color ? { color } : {}) };
  }
  return Object.keys(borders).length > 0 ? borders : undefined;
}

function sanitizeNumberFormat(raw: unknown): NumberFormatOptions | undefined {
  if (!isObject(raw)) return undefined;
  const { type, code, decimals, currencySymbol, thousandsSep, datePattern } = raw;
  if (type === 'custom') return isStorableCode(code) ? { type, code } : undefined;
  if (type !== 'number' && type !== 'currency' && type !== 'percent' && type !== 'scientific' && type !== 'date') return undefined;
  const format: NumberFormatOptions = { type };
  // toFixed/toExponential throw outside 0..20 (0..100 in newer engines)
  if (Number.isInteger(decimals) && (decimals as number) >= 0 && (decimals as number) <= 20) format.decimals = decimals as number;
  if (typeof currencySymbol === 'string' && currencySymbol.length <= 8) format.currencySymbol = currencySymbol;
  if (typeof thousandsSep === 'boolean') format.thousandsSep = thousandsSep;
  if (typeof datePattern === 'string' && datePattern.length <= 64) format.datePattern = datePattern;
  return format;
}
