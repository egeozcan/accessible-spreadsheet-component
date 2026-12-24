/**
 * Reads how cells look, `xl/styles.xml`: each side of a format (number
 * format, font, fill, border, alignment, protection) has a function.
 */
import type { BorderEdge, BorderSide, BorderStyle, CellFormat } from '../../types.js';
import { MAX_INDENT, isFontFamily } from '../../engine/workbook.js';
import { hasOwn } from '../../utils/json.js';
import { BORDER_STYLES } from '../../formats/borders.js';
import { MAX_FONT_SIZE, MIN_FONT_SIZE } from '../../formats/font-size.js';
import { type Issue, FONT_KINDS } from '../styles.js';
import { type FormatMemo, type ShowsDay, codeOfId, daysOf, readCode } from '../number-formats.js';
import { pointsToPixels } from '../units.js';
import { blend } from '../colors.js';
import { type XmlNode, boolAttr, child, children, indexAttr, numberAttr } from './xml.js';
import type { Pace } from '../pace.js';
import { COST } from '../budget.js';
import type { Palette } from './colors.js';

/** A part of a format, read. */
interface Read {
  format: CellFormat;
  issues: Issue[];
}

export interface CellStyle {
  /** Undefined when there is nothing to it */
  format?: CellFormat;
  unlocked: boolean;
  /** The formula isn't to be seen while the sheet is protected */
  hidden: boolean;
  /** Which numbers are shown as days */
  days: ShowsDay | null;
  issues: Issue[];
}

function readNumberFormat(code: string, stored?: unknown, known = true): Read & Pick<CellStyle, 'days'> {
  const { options, exact } = readCode(code, stored);
  return { format: options ? { numberFormat: options } : {}, issues: exact && known ? [] : [{ code: 'number-formats', name: code }], days: options ? daysOf(options) : null };
}

/** A font of a file as CSS has it: with its kind after it, for readers who don't have the font. */
function fontFamilyOf(name: string, kind: number): string | null {
  const generic = FONT_KINDS[kind]?.[0];
  const family = (/^[A-Za-z][A-Za-z0-9-]*$/.test(name) ? name : `"${name}"`) + (generic ? `, ${generic}` : '');
  return isFontFamily(family) ? family : null;
}

/** @param normal - The font of cells that have none, which is the grid's own font here */
function readFont(font: XmlNode | undefined, normal: XmlNode | undefined, palette: Palette): Read {
  const format: CellFormat = {};
  const issues: Issue[] = [];
  const on = (name: string) => {
    const node = child(font, name);
    return !!node && boolAttr(node.attrs.val, true);
  };
  if (on('b')) format.bold = true;
  if (on('i')) format.italic = true;
  if (on('strike')) format.strikethrough = true;
  const underline = child(font, 'u');
  const kind = underline ? (underline.attrs.val ?? 'single') : 'none';
  if (kind !== 'none') format.underline = true;
  const raised = child(font, 'vertAlign')?.attrs.val ?? 'baseline';
  if ((kind !== 'none' && kind !== 'single') || raised !== 'baseline' || on('outline') || on('shadow')) issues.push({ code: 'font-effects' });
  // The colour text has anyway, said in the same way, is that of the grid; black that was picked is black
  const picked = child(font, 'color');
  const usual = child(normal, 'color')?.attrs ?? { theme: '1' };
  const color = normal && (['rgb', 'theme', 'indexed', 'tint'] as const).every((key) => picked?.attrs[key] === usual[key]) ? null : palette.color(picked);
  if (color) format.textColor = `#${color}`;
  const size = numberAttr(child(font, 'sz')?.attrs.val);
  if (size !== undefined && size !== numberAttr(child(normal, 'sz')?.attrs.val)) {
    const px = pointsToPixels(size);
    format.fontSize = Math.min(MAX_FONT_SIZE, Math.max(MIN_FONT_SIZE, px));
    if (format.fontSize !== px) issues.push({ code: 'font-size' });
  }
  const name = child(font, 'name')?.attrs.val ?? child(font, 'rFont')?.attrs.val;
  if (name && normal && name !== child(normal, 'name')?.attrs.val) {
    const family = fontFamilyOf(name, indexAttr(child(font, 'family')?.attrs.val) ?? 0);
    if (family) format.fontFamily = family;
    else issues.push({ code: 'font-family', name });
  }
  return { format, issues };
}

/** How much of a pattern is in its foreground colour. */
const PATTERN_SHARE: Readonly<Record<string, number>> = { gray0625: 0.0625, gray125: 0.125, lightGray: 0.25, mediumGray: 0.5, darkGray: 0.75 };

function readFill(fill: XmlNode | undefined, palette: Palette, differential = false): Read {
  const pattern = child(fill, 'patternFill');
  const gradient = child(fill, 'gradientFill');
  if (gradient) {
    const stops = children(gradient, 'stop').map((s) => palette.color(child(s, 'color')) ?? 'ffffff');
    return { format: stops.length > 0 ? { backgroundColor: `#${blend(stops[0], stops[stops.length - 1], 0.5)}` } : {}, issues: [{ code: 'fills' }] };
  }
  const kind = pattern?.attrs.patternType ?? (differential && pattern ? 'solid' : 'none');
  if (kind === 'none') return { format: {}, issues: [] };
  const [fg, bg] = [palette.color(child(pattern, 'fgColor')), palette.color(child(pattern, 'bgColor'))];
  if (kind === 'solid') {
    // In the formats of rules, what a solid fill is filled with is its background
    const color = differential ? (bg ?? fg) : fg;
    return { format: color ? { backgroundColor: `#${color}` } : {}, issues: [] };
  }
  const share = PATTERN_SHARE[kind] ?? (kind.startsWith('dark') ? 0.5 : 0.25);
  return { format: { backgroundColor: `#${blend(bg ?? 'ffffff', fg ?? '000000', share)}` }, issues: [{ code: 'fills' }] };
}

/** Lines of files that we have no style for, with the nearest one. */
const NEAR_LINES: Readonly<Record<string, BorderStyle>> = {
  mediumDashed: 'dashed', dashDot: 'dashed', mediumDashDot: 'dashed', slantDashDot: 'dashed', dashDotDot: 'dotted', mediumDashDotDot: 'dotted',
};
/** `start` and `end` are what the strict form of the format calls the left and the right one. */
const SIDES: ReadonlyArray<readonly [name: string, side: BorderSide]> = [['left', 'left'], ['start', 'left'], ['right', 'right'], ['end', 'right'], ['top', 'top'], ['bottom', 'bottom']];

function readBorder(border: XmlNode | undefined, palette: Palette): Read {
  const drawn = (node: XmlNode | undefined) => (node?.attrs.style === 'none' ? undefined : node?.attrs.style);
  const borders: Partial<Record<BorderSide, BorderEdge>> = {};
  let exact = !drawn(child(border, 'diagonal'));
  // Bound: the sides
  for (const [name, side] of SIDES) {
    const node = child(border, name);
    const line = drawn(node);
    if (line === undefined) continue;
    const near = hasOwn(NEAR_LINES, line) ? NEAR_LINES[line] : undefined;
    const known = BORDER_STYLES.find((style) => style === line);
    if (!known) exact = false;
    const color = palette.color(child(node, 'color'));
    borders[side] = { style: known ?? near ?? 'thin', ...(color ? { color: `#${color}` } : {}) };
  }
  return { format: isEmpty(borders) ? {} : { borders }, issues: exact ? [] : [{ code: 'borders' }] };
}

/** @param usual - The vertical alignment every cell of the file has, which is the grid's own here */
function readAlignment(alignment: XmlNode | undefined, usual: string | undefined): Read {
  const format: CellFormat = {};
  if (!alignment) return { format, issues: [] };
  const { horizontal = 'general', vertical, wrapText, indent, textRotation, shrinkToFit, readingOrder } = alignment.attrs;
  const steps = indexAttr(indent) ?? 0;
  if (steps > 0) format.indent = Math.min(steps, MAX_INDENT);
  let simple = steps <= MAX_INDENT && !Number(textRotation ?? 0) && !Number(readingOrder ?? 0) && !boolAttr(shrinkToFit);
  if (horizontal === 'left' || horizontal === 'center' || horizontal === 'right') format.textAlign = horizontal;
  else if (horizontal !== 'general') {
    format.textAlign = horizontal === 'centerContinuous' ? 'center' : 'left';
    simple = false;
  }
  if (vertical === usual) {
    // Nothing of its own
  } else if (vertical === 'top' || vertical === 'bottom') format.verticalAlign = vertical;
  else if (vertical !== undefined) {
    format.verticalAlign = 'middle';
    if (vertical !== 'center') simple = false;
  }
  if (boolAttr(wrapText)) format.wrap = true;
  return { format, issues: simple ? [] : [{ code: 'alignment' }] };
}

/** What of `<styleSheet>` is read, here and by `Palette` */
export const STYLES = ['numFmts', 'fonts', 'fills', 'borders', 'cellStyleXfs', 'cellXfs', 'dxfs', 'colors'];

const isEmpty = (format: object) => Object.keys(format).length === 0;

export class StyleReader {
  private readonly _cells: CellStyle[] = [];
  private _differential: readonly XmlNode[] = [];
  private readonly _codes = new Map<number, string>();
  private readonly _rules = new Map<number, Read>();

  private constructor(
    private readonly _palette: Palette,
    private readonly _formats?: FormatMemo
  ) {}

  static async read(root: XmlNode | null, palette: Palette, pace: Pace, formats?: FormatMemo): Promise<StyleReader> {
    const styles = new StyleReader(palette, formats);
    await styles._read(root ?? undefined, pace);
    return styles;
  }

  private async _read(sheet: XmlNode | undefined, pace: Pace): Promise<void> {
    const { budget } = pace;
    await pace.each(children(child(sheet, 'numFmts'), 'numFmt'), ({ attrs }) => {
      const id = indexAttr(attrs.numFmtId);
      if (id === undefined) return;
      budget.spend(COST.item);
      this._codes.set(id, attrs.formatCode ?? 'General');
    });
    const fonts = children(child(sheet, 'fonts'), 'font');
    const named = children(child(sheet, 'cellStyleXfs'), 'xf');
    const normal = fonts[indexAttr(named[0]?.attrs.fontId) ?? 0];
    const vertical = child(named[0], 'alignment')?.attrs.vertical;
    const read = async (list: string, name: string, one: (node: XmlNode) => Read) => {
      const out: Read[] = [];
      const nodes = children(child(sheet, list), name);
      budget.spend(nodes.length * COST.item * 2);
      await pace.each(nodes, (node) => void out.push(one(node)), 20);
      return out;
    };
    const fontsRead = await read('fonts', 'font', (f) => readFont(f, normal, this._palette));
    const fills = await read('fills', 'fill', (f) => readFill(f, this._palette));
    const borders = await read('borders', 'border', (b) => readBorder(b, this._palette));
    const numbers = new Map<number, Read & Pick<CellStyle, 'days'>>();
    const numberFormat = (id: number) => {
      let read = numbers.get(id);
      if (!read) {
        const listed = this._codes.get(id);
        const { code, known } = listed === undefined ? codeOfId(id) : { code: listed, known: true };
        numbers.set(id, (read = readNumberFormat(code, this._formats?.[id], known)));
      }
      return read;
    };
    const none: Read = { format: {}, issues: [] };
    const cells = children(child(sheet, 'cellXfs'), 'xf');
    budget.spend(cells.length * COST.item * 5);
    await pace.each(cells, (xf) => {
      // What a cell's own record leaves out is that of its named style
      const base = named[indexAttr(xf.attrs.xfId) ?? 0];
      const id = (name: string) => indexAttr(xf.attrs[name]) ?? indexAttr(base?.attrs[name]) ?? 0;
      const part = (name: string, apply: string) => child(xf, name) ?? (xf.attrs[apply] === undefined ? child(base, name) : undefined);
      const number = numberFormat(id('numFmtId'));
      const parts = [number, fontsRead[id('fontId')] ?? none, fills[id('fillId')] ?? none, borders[id('borderId')] ?? none, readAlignment(part('alignment', 'applyAlignment'), vertical)];
      const format = Object.assign({}, ...parts.map((p) => p.format)) as CellFormat;
      const protection = part('protection', 'applyProtection');
      this._cells.push({
        format: isEmpty(format) ? undefined : format,
        unlocked: !boolAttr(protection?.attrs.locked, true),
        hidden: boolAttr(protection?.attrs.hidden),
        days: number.days,
        issues: parts.flatMap((p) => p.issues),
      });
    }, 20);
    if (this._cells.length === 0) this._cells.push({ unlocked: false, hidden: false, days: null, issues: [] });
    this._differential = children(child(sheet, 'dxfs'), 'dxf');
  }

  /** The style with an index; the first for one there isn't. */
  cell(index: number | undefined): CellStyle {
    return this._cells[index ?? 0] ?? this._cells[0];
  }

  /** The format of a rule by its index in the file, or of one written with the rule. */
  rule(dxf: number | XmlNode | undefined): Read {
    if (typeof dxf !== 'number') return this._rule(dxf);
    let read = this._rules.get(dxf);
    if (!read) this._rules.set(dxf, (read = this._rule(this._differential[dxf])));
    return read;
  }

  private _rule(node: XmlNode | undefined): Read {
    if (!node) return { format: {}, issues: [] };
    const font = readFont(child(node, 'font'), undefined, this._palette);
    // A rule can only add to a cell's font: it has no size or family of its own
    delete font.format.fontSize;
    const number = child(node, 'numFmt');
    const parts: Read[] = [font, readFill(child(node, 'fill'), this._palette, true), readBorder(child(node, 'border'), this._palette)];
    if (number) parts.push(readNumberFormat(number.attrs.formatCode ?? 'General', this._formats?.[indexAttr(number.attrs.numFmtId) ?? -1]));
    return { format: Object.assign({}, ...parts.map((p) => p.format)) as CellFormat, issues: parts.flatMap((p) => p.issues) };
  }

  color(node: XmlNode | undefined): string | null {
    return this._palette.color(node);
  }

  drawing(node: XmlNode | undefined): string | null {
    return this._palette.drawing(node);
  }

  /** A colour of the theme, by the index cells refer to it with. */
  theme(index: number): string {
    return this._palette.theme(index);
  }
}
