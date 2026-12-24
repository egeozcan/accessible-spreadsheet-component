/** Writes how cells look, `xl/styles.xml`: every font, fill, border and style is there once. */
import type { BorderSide, CellFormat, NumberFormatOptions } from '../../types.js';
import { jsonEqual } from '../../utils/json.js';
import { element } from './xml.js';
import { type Issue, FONT_KINDS } from '../styles.js';
import { type FormatMemo, readCode } from '../number-formats.js';
import { idOfCode, writeCode } from './number-formats.js';
import { pixelsToPoints } from './units.js';
import { type Budget, COST } from '../budget.js';
import { colorElement, cssToHex } from './colors.js';
import { NS } from './package.js';

/** A list of elements in which each is stored once. */
class Table {
  private readonly _index = new Map<string, number>();

  constructor(
    private readonly _budget: Budget,
    first: string[] = []
  ) {
    // Bound: at most two
    for (const xml of first) this.add(xml);
  }

  add(xml: string): number {
    let index = this._index.get(xml);
    if (index === undefined) {
      this._budget.spend(COST.item);
      this._budget.text(xml);
      this._index.set(xml, (index = this._index.size));
    }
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
    (differential ? '' : familyXml(format.fontFamily, issues))
  );
}

/** A file has room for one font and its kind. */
function familyXml(family: string | undefined, issues: Issue[]): string {
  if (family === undefined) return `${element('name', { val: NORMAL_FONT.name })}<family val="2"/><scheme val="minor"/>`;
  const names = family.split(',').map((name) => name.trim().replace(/^(["'])(.*)\1$/, '$2').trim()).filter((name) => name !== '');
  const kindOf = (name: string | undefined) => FONT_KINDS.findIndex(([generic]) => generic !== '' && generic === name?.toLowerCase());
  const own = kindOf(names[0]);
  const kind = kindOf(names[names.length - 1]);
  // A name of a kind alone (`serif`) is no font in a file
  if (own > 0 || names.length > (kind > 0 ? 2 : 1)) issues.push({ code: 'font-family', name: family });
  const name = own > 0 ? FONT_KINDS[own][1] : names[0] ?? NORMAL_FONT.name;
  return element('name', { val: name.slice(0, 31) }) + (kind > 0 ? element('family', { val: kind }) : '');
}

const FILE_SIDES: readonly BorderSide[] = ['left', 'right', 'top', 'bottom'];

function borderXml({ borders }: CellFormat, issues: Issue[]): string {
  if (!borders) return NO_BORDER;
  const side = (name: BorderSide) => {
    const edge = borders[name];
    if (!edge) return `<${name}/>`;
    return element(name, { style: edge.style }, (edge.color && writeColor('color', edge.color, issues)) || '<color auto="1"/>');
  };
  return `<border>${FILE_SIDES.map(side).join('')}<diagonal/></border>`;
}

function fillXml(format: CellFormat, issues: Issue[]): string {
  const color = format.backgroundColor && writeColor('fgColor', format.backgroundColor, issues);
  return color ? `<fill><patternFill patternType="solid">${color}<bgColor indexed="64"/></patternFill></fill>` : NO_FILL;
}

function alignmentXml(format: CellFormat): string {
  const { textAlign, verticalAlign, wrap, indent } = format;
  if (!textAlign && !verticalAlign && !wrap && !indent) return '';
  return element('alignment', { horizontal: textAlign, vertical: verticalAlign === 'middle' ? 'center' : verticalAlign, wrapText: wrap || undefined, indent: indent || undefined });
}

export class StyleWriter {
  /** Number formats of the file's own, with their ids */
  private readonly _codes = new Map<string, number>();
  private readonly _fonts: Table;
  private readonly _fills: Table;
  private readonly _borders: Table;
  private readonly _cells: Table;
  private readonly _rules: Table;
  private readonly _known = new Map<string, { index: number; issues: Issue[] }>();

  /** What each code was written for; null when it was for several formats, which reading can't tell apart */
  private readonly _formats = new Map<string, { id: number; options: NumberFormatOptions | null }>();

  constructor(private readonly _budget: Budget) {
    this._fonts = new Table(_budget, [`<font>${fontXml({}, [])}</font>`]);
    // The first two are fixed
    this._fills = new Table(_budget, [NO_FILL, '<fill><patternFill patternType="gray125"/></fill>']);
    this._borders = new Table(_budget, [NO_BORDER]);
    this._cells = new Table(_budget, ['<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>']);
    this._rules = new Table(_budget);
  }

  private _numberFormat(options: NumberFormatOptions | undefined, issues: Issue[]): { id: number; code: string } {
    if (!options) return { id: 0, code: 'General' };
    const code = writeCode(options);
    if (code === null) {
      issues.push({ code: 'number-formats', name: options.datePattern ?? options.code });
      return { id: 0, code: 'General' };
    }
    let id = idOfCode(code) ?? this._codes.get(code);
    if (id === undefined) this._codes.set(code, (id = 164 + this._codes.size));
    const before = this._formats.get(code);
    this._formats.set(code, { id, options: before === undefined || jsonEqual(before.options, options) ? options : null });
    return { id, code };
  }

  /** The formats that are others when their codes are read by themselves. */
  memo(): FormatMemo | undefined {
    const own = [...this._formats].flatMap(([code, { id, options }]) => (options === null || jsonEqual(readCode(code).options, options) ? [] : [[id, { ...options }] as const]));
    return own.length > 0 ? Object.fromEntries(own) : undefined;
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
      const borderId = this._borders.add(borderXml(f, issues));
      const alignment = alignmentXml(f);
      const attrs = {
        numFmtId,
        fontId,
        fillId,
        borderId,
        xfId: 0,
        applyNumberFormat: numFmtId > 0 || undefined,
        applyFont: fontId > 0 || undefined,
        applyFill: fillId > 0 || undefined,
        applyBorder: borderId > 0 || undefined,
        applyAlignment: alignment !== '' || undefined,
        applyProtection: unlocked || undefined,
      };
      known = { index: this._cells.add(element('xf', attrs, alignment + (unlocked ? '<protection locked="0"/>' : ''))), issues };
      this._budget.spend(COST.item);
      this._budget.text(key);
      this._known.set(key, known);
    }
    return known;
  }

  /** The index of a rule's format, or its XML for a rule that has it with it. */
  rule(format: CellFormat): { index: number; xml: string; issues: Issue[] } {
    const issues: Issue[] = [];
    const font = fontXml(format, issues, true);
    const number = format.numberFormat && this._numberFormat(format.numberFormat, issues);
    const color = format.backgroundColor && writeColor('bgColor', format.backgroundColor, issues);
    const xml =
      (font ? `<font>${font}</font>` : '') +
      (number ? element('numFmt', { numFmtId: number.id, formatCode: number.code }) : '') +
      (color ? `<fill><patternFill patternType="solid">${color}</patternFill></fill>` : '');
    return { index: this._rules.add(`<dxf>${xml}</dxf>`), xml, issues };
  }

  xml(): string {
    return element(
      'styleSheet',
      { xmlns: NS.main },
      (this._codes.size > 0 ? element('numFmts', { count: this._codes.size }, [...this._codes].map(([formatCode, numFmtId]) => element('numFmt', { numFmtId, formatCode })).join('')) : '') +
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
