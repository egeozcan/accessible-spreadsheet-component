/**
 * How cells look: `xl/styles.xml` both ways. Each side of a format (number
 * format, font, fill, border, alignment, protection) has a function that
 * reads it and one that writes it; what a file keeps in tables of its own
 * is stored there once.
 */
import type { CellFormat, NumberFormatOptions } from '../types.js';
import { type Palette, blend, colorElement, cssToHex } from './colors.js';
import { builtinCode, builtinId, formatCodeOf, optionsForCode } from './number-formats.js';
import { NS } from './package.js';
import type { XlsxReportCode } from './report.js';
import { pixelsToPoints, pointsToPixels } from './units.js';
import { type XmlNode, boolAttr, child, children, element, indexAttr, numberAttr } from './xml.js';

/** Something of a format that has no counterpart, for the report. */
export interface Issue {
  code: XlsxReportCode;
  name?: string;
}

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
  /** Numbers are shown as dates or times */
  date: boolean;
  issues: Issue[];
}

// ─── Reading ────────────────────────────────────────────

const MIN_FONT = 6;
const MAX_FONT = 96;

function readNumberFormat(code: string): Read & { date: boolean } {
  const { options, exact, date } = optionsForCode(code);
  return { format: options ? { numberFormat: options } : {}, issues: exact ? [] : [{ code: 'number-formats', name: code }], date };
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
    format.fontSize = Math.min(MAX_FONT, Math.max(MIN_FONT, px));
    if (format.fontSize !== px) issues.push({ code: 'font-size' });
  }
  const name = child(font, 'name')?.attrs.val ?? child(font, 'rFont')?.attrs.val;
  if (name && normal && name !== child(normal, 'name')?.attrs.val) issues.push({ code: 'font-family', name });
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

function readBorder(border: XmlNode | undefined): Read {
  const drawn = border?.children.some((side) => side.attrs.style !== undefined && side.attrs.style !== 'none');
  return { format: {}, issues: drawn ? [{ code: 'borders' }] : [] };
}

/** @param usual - The vertical alignment every cell of the file has, which is the grid's own here */
function readAlignment(alignment: XmlNode | undefined, usual: string | undefined): Read {
  const format: CellFormat = {};
  if (!alignment) return { format, issues: [] };
  const { horizontal = 'general', vertical, wrapText, indent, textRotation, shrinkToFit, readingOrder } = alignment.attrs;
  let simple = !Number(indent ?? 0) && !Number(textRotation ?? 0) && !Number(readingOrder ?? 0) && !boolAttr(shrinkToFit);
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

const isEmpty = (format: CellFormat) => Object.keys(format).length === 0;

export class StyleReader {
  private readonly _cells: CellStyle[];
  private readonly _differential: XmlNode[];
  private readonly _codes = new Map<number, string>();

  constructor(
    root: XmlNode | null,
    private readonly _palette: Palette
  ) {
    const sheet = root ?? undefined;
    for (const { attrs } of children(child(sheet, 'numFmts'), 'numFmt')) {
      const id = indexAttr(attrs.numFmtId);
      if (id !== undefined) this._codes.set(id, attrs.formatCode ?? 'General');
    }
    const fonts = children(child(sheet, 'fonts'), 'font');
    const named = children(child(sheet, 'cellStyleXfs'), 'xf');
    const normal = fonts[indexAttr(named[0]?.attrs.fontId) ?? 0];
    const vertical = child(named[0], 'alignment')?.attrs.vertical;
    const fontsRead = fonts.map((f) => readFont(f, normal, this._palette));
    const fills = children(child(sheet, 'fills'), 'fill').map((f) => readFill(f, this._palette));
    const borders = children(child(sheet, 'borders'), 'border').map(readBorder);
    const numbers = new Map<number, Read & { date: boolean }>();
    const numberFormat = (id: number) => {
      let read = numbers.get(id);
      if (!read) numbers.set(id, (read = readNumberFormat(this._codes.get(id) ?? builtinCode(id) ?? 'General')));
      return read;
    };
    const none: Read = { format: {}, issues: [] };
    this._cells = children(child(sheet, 'cellXfs'), 'xf').map((xf) => {
      // What a cell's own record leaves out is that of its named style
      const base = named[indexAttr(xf.attrs.xfId) ?? 0];
      const id = (name: string) => indexAttr(xf.attrs[name]) ?? indexAttr(base?.attrs[name]) ?? 0;
      const part = (name: string, apply: string) => child(xf, name) ?? (xf.attrs[apply] === undefined ? child(base, name) : undefined);
      const number = numberFormat(id('numFmtId'));
      const parts = [number, fontsRead[id('fontId')] ?? none, fills[id('fillId')] ?? none, borders[id('borderId')] ?? none, readAlignment(part('alignment', 'applyAlignment'), vertical)];
      const format = Object.assign({}, ...parts.map((p) => p.format)) as CellFormat;
      const protection = part('protection', 'applyProtection');
      return {
        format: isEmpty(format) ? undefined : format,
        unlocked: !boolAttr(protection?.attrs.locked, true),
        hidden: boolAttr(protection?.attrs.hidden),
        date: number.date,
        issues: parts.flatMap((p) => p.issues),
      };
    });
    if (this._cells.length === 0) this._cells.push({ unlocked: false, hidden: false, date: false, issues: [] });
    this._differential = children(child(sheet, 'dxfs'), 'dxf');
  }

  /** The style with an index; the first for one there isn't. */
  cell(index: number | undefined): CellStyle {
    return this._cells[index ?? 0] ?? this._cells[0];
  }

  /** The format of a rule by its index in the file, or of one written with the rule. */
  rule(dxf: number | XmlNode | undefined): { format: CellFormat; issues: Issue[] } {
    const node = typeof dxf === 'number' ? this._differential[dxf] : dxf;
    if (!node) return { format: {}, issues: [] };
    const font = readFont(child(node, 'font'), undefined, this._palette);
    // A rule can only add to a cell's font: it has no size or family of its own
    delete font.format.fontSize;
    const number = child(node, 'numFmt');
    const parts: Read[] = [font, readFill(child(node, 'fill'), this._palette, true), readBorder(child(node, 'border'))];
    if (number) parts.push(readNumberFormat(number.attrs.formatCode ?? 'General'));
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

// ─── Writing ────────────────────────────────────────────

/** A list of elements in which each is stored once. */
class Table {
  private readonly _index = new Map<string, number>();

  constructor(first: string[] = []) {
    for (const xml of first) this.add(xml);
  }

  add(xml: string): number {
    let index = this._index.get(xml);
    if (index === undefined) this._index.set(xml, (index = this._index.size));
    return index;
  }

  xml(name: string): string {
    return element(name, { count: this._index.size }, [...this._index.keys()].join(''));
  }

  get size(): number {
    return this._index.size;
  }
}

const NORMAL_FONT = { size: 11, name: 'Calibri' };
const NO_FILL = '<fill><patternFill patternType="none"/></fill>';
const NO_BORDER = '<border><left/><right/><top/><bottom/><diagonal/></border>';

/** The colour of a format as a file can have it. */
function writeColor(name: string, color: string, issues: Issue[]): string {
  const read = cssToHex(color);
  if (!read?.solid) issues.push({ code: 'colors' });
  return read ? colorElement(name, read.hex) : '';
}

function fontXml(format: CellFormat, issues: Issue[], differential = false): string {
  const size = format.fontSize === undefined ? NORMAL_FONT.size : pixelsToPoints(format.fontSize);
  return (
    (format.bold ? '<b/>' : '') +
    (format.italic ? '<i/>' : '') +
    (format.strikethrough ? '<strike/>' : '') +
    (format.underline ? '<u/>' : '') +
    (differential ? '' : element('sz', { val: size })) +
    ((format.textColor && writeColor('color', format.textColor, issues)) || (differential ? '' : '<color theme="1"/>')) +
    (differential ? '' : `${element('name', { val: NORMAL_FONT.name })}<family val="2"/><scheme val="minor"/>`)
  );
}

function fillXml(format: CellFormat, issues: Issue[]): string {
  const color = format.backgroundColor && writeColor('fgColor', format.backgroundColor, issues);
  return color ? `<fill><patternFill patternType="solid">${color}<bgColor indexed="64"/></patternFill></fill>` : NO_FILL;
}

function alignmentXml(format: CellFormat): string {
  const { textAlign, verticalAlign, wrap } = format;
  if (!textAlign && !verticalAlign && !wrap) return '';
  return element('alignment', { horizontal: textAlign, vertical: verticalAlign === 'middle' ? 'center' : verticalAlign, wrapText: wrap || undefined });
}

export class StyleWriter {
  private readonly _codes = new Table();
  private readonly _fonts = new Table([`<font>${fontXml({}, [])}</font>`]);
  // The first two are fixed
  private readonly _fills = new Table([NO_FILL, '<fill><patternFill patternType="gray125"/></fill>']);
  private readonly _borders = new Table([NO_BORDER]);
  private readonly _cells = new Table(['<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>']);
  private readonly _rules = new Table();
  private readonly _known = new Map<string, { index: number; issues: Issue[] }>();

  private _numberFormat(options: NumberFormatOptions | undefined, issues: Issue[]): { id: number; code: string } {
    if (!options) return { id: 0, code: 'General' };
    const code = formatCodeOf(options);
    if (!optionsForCode(code).exact) issues.push({ code: 'number-formats', name: options.datePattern ?? code });
    return { id: builtinId(code) ?? 164 + this._codes.add(element('numFmt', { numFmtId: 164 + this._codes.size, formatCode: code })), code };
  }

  /** The index of a cell's style. */
  cell(format: CellFormat | undefined, unlocked = false): { index: number; issues: Issue[] } {
    if (!format && !unlocked) return { index: 0, issues: [] };
    const key = `${unlocked} ${JSON.stringify(format)}`;
    let known = this._known.get(key);
    if (!known) {
      const issues: Issue[] = [];
      const f = format ?? {};
      const numFmtId = this._numberFormat(f.numberFormat, issues).id;
      const fontId = this._fonts.add(`<font>${fontXml(f, issues)}</font>`);
      const fillId = this._fills.add(fillXml(f, issues));
      const alignment = alignmentXml(f);
      const attrs = {
        numFmtId,
        fontId,
        fillId,
        borderId: 0,
        xfId: 0,
        applyNumberFormat: numFmtId > 0 || undefined,
        applyFont: fontId > 0 || undefined,
        applyFill: fillId > 0 || undefined,
        applyAlignment: alignment !== '' || undefined,
        applyProtection: unlocked || undefined,
      };
      known = { index: this._cells.add(element('xf', attrs, alignment + (unlocked ? '<protection locked="0"/>' : ''))), issues };
      this._known.set(key, known);
    }
    return known;
  }

  /** The index of a rule's format, or its XML for a rule that has it with it. */
  rule(format: CellFormat): { index: number; xml: string; issues: Issue[] } {
    const issues: Issue[] = [];
    const font = fontXml(format, issues, true);
    const number = format.numberFormat && formatCodeOf(format.numberFormat);
    const color = format.backgroundColor && writeColor('bgColor', format.backgroundColor, issues);
    const xml =
      (font ? `<font>${font}</font>` : '') +
      (number ? element('numFmt', { numFmtId: this._numberFormat(format.numberFormat, issues).id, formatCode: number }) : '') +
      (color ? `<fill><patternFill patternType="solid">${color}</patternFill></fill>` : '');
    return { index: this._rules.add(`<dxf>${xml}</dxf>`), xml, issues };
  }

  xml(): string {
    const count = (table: Table, name: string) => (table.size > 0 ? table.xml(name) : '');
    return element(
      'styleSheet',
      { xmlns: NS.main },
      count(this._codes, 'numFmts') +
        this._fonts.xml('fonts') +
        this._fills.xml('fills') +
        this._borders.xml('borders') +
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
        this._cells.xml('cellXfs') +
        '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>' +
        this._rules.xml('dxfs') +
        '<tableStyles count="0" defaultTableStyle="TableStyleMedium2" defaultPivotStyle="PivotStyleLight16"/>'
    );
  }
}
