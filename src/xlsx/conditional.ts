/**
 * Conditional formats, both ways. Data bars and rules that look at other
 * sheets are in an extension of the file format (`x14`), data bars also in
 * their old form beside it, for programs that don't know the new one.
 */
import {
  type CellCoord,
  type ConditionalColorStop,
  type ConditionalDatePeriod,
  type ConditionalFormatCondition,
  type ConditionalFormatRule,
  type ConditionalIconSetName,
  type ConditionalOperand,
  type ConditionalTextOperator,
  type ConditionalThreshold,
  type SelectionRange,
  coordToRef,
} from '../types.js';
import { parseFormula, tokenizeFormula } from '../engine/parser.js';
import { foldCase } from '../engine/values.js';
import { ICON_SET_LABELS, rangeToA1 } from '../utils/conditional-format.js';
import { mapFormulaReferences, shiftFormulaReferences } from '../utils/references.js';
import { cssToHex } from './colors.js';
import { writeFormula } from './formulas.js';
import { type SheetPart, type SheetReading, parseRanges } from './reading.js';
import type { SheetWriting } from './writing.js';
import { type AttributeValues, type XmlNode, boolAttr, child, children, decodeXString, descend, element, encodeXString, escapeText, indexAttr, numberAttr } from './xml.js';

const EXTENSION = '{78C0D931-6437-407D-A8EE-F0AAD7539E65}';
const RULE_EXTENSION = '{B025F937-C7B1-47D3-B67F-A62EFF666E3E}';
/** What bars look like without colours of their own */
const BAR = '#8fb8ea';
const NEGATIVE_BAR = '#f0a1a1';

const COMPARISONS = new Set(['greaterThan', 'greaterThanOrEqual', 'lessThan', 'lessThanOrEqual', 'equal', 'notEqual', 'between', 'notBetween']);
const PERIODS = new Set(['yesterday', 'today', 'tomorrow', 'last7Days', 'lastWeek', 'thisWeek', 'nextWeek', 'lastMonth', 'thisMonth', 'nextMonth']);
const TEXTS: Readonly<Record<string, ConditionalTextOperator>> = { containsText: 'contains', notContainsText: 'notContains', beginsWith: 'beginsWith', endsWith: 'endsWith' };
const PLAIN = {
  containsBlanks: 'blanks',
  notContainsBlanks: 'notBlanks',
  containsErrors: 'errors',
  notContainsErrors: 'notErrors',
  duplicateValues: 'duplicates',
  uniqueValues: 'unique',
} as const;

/** Icon sets of files as ours; `skip`: the icon of ours that a set of four doesn't have. */
const ICONS: Readonly<Record<string, { set: ConditionalIconSetName; exact?: true; skip?: number }>> = {
  '3Arrows': { set: 'arrows3', exact: true },
  '3ArrowsGray': { set: 'arrows3' },
  '3Triangles': { set: 'arrows3' },
  '3Stars': { set: 'shapes3' },
  '3Flags': { set: 'shapes3' },
  '3TrafficLights1': { set: 'shapes3' },
  '3TrafficLights2': { set: 'shapes3' },
  '3Signs': { set: 'shapes3', exact: true },
  '3Symbols': { set: 'symbols3' },
  '3Symbols2': { set: 'symbols3', exact: true },
  '4Arrows': { set: 'arrows5', skip: 2 },
  '4ArrowsGray': { set: 'arrows5', skip: 2 },
  '4RedToBlack': { set: 'arrows5', skip: 2 },
  '4TrafficLights': { set: 'arrows5', skip: 2 },
  '4Rating': { set: 'bars5', skip: 0 },
  '5Arrows': { set: 'arrows5', exact: true },
  '5ArrowsGray': { set: 'arrows5' },
  '5Rating': { set: 'bars5', exact: true },
  '5Quarters': { set: 'bars5' },
  '5Boxes': { set: 'bars5' },
};
const FILE_ICONS: Readonly<Record<ConditionalIconSetName, string>> = { arrows3: '3Arrows', arrows5: '5Arrows', shapes3: '3Signs', symbols3: '3Symbols2', bars5: '5Rating' };

// ─── Reading ────────────────────────────────────────────

interface FileRule {
  priority: number;
  ranges: SelectionRange[];
  node: XmlNode;
  /** From the extension: its values are elements, not attributes */
  extended: boolean;
}

interface Found {
  rules: FileRule[];
  /** What the extension adds to rules of the old form, by the id that ties them together */
  bars: Map<string, { node: XmlNode; ranges: SelectionRange[]; used?: true }>;
}

const foundOn = new WeakMap<SheetReading, Found>();

function foundFor(sheet: SheetReading): Found {
  let found = foundOn.get(sheet);
  if (!found) foundOn.set(sheet, (found = { rules: [], bars: new Map() }));
  return found;
}

/** A rule whose formulas are written for the first cell of its range. */
class RuleReader {
  /** Something of it was left out */
  simplified = false;

  constructor(
    private readonly _sheet: SheetReading,
    private readonly _rule: FileRule,
    private readonly _bars: Found['bars']
  ) {}

  /** A formula as a rule has it, or null when there can be none. */
  private _formula(text: string | undefined): string | null {
    if (text === undefined) return null;
    const { names } = this._sheet.book;
    const read = names.read(decodeXString(text), { sheet: this._sheet.fileName, as: 'array' });
    if (read.formula === null) return null;
    if (read.unknown.length > 0) this.simplified = true;
    // References to the rule's own sheet need no name
    return mapFormulaReferences(read.formula, (ref, { ref: own }) => (ref.sheet !== undefined && foldCase(ref.sheet) === foldCase(this._sheet.name) ? own : null));
  }

  private _formulas(): string[] {
    return children(this._rule.node, this._rule.extended ? 'f' : 'formula').map((f) => f.text);
  }

  private _operand(text: string | undefined): ConditionalOperand | null {
    const formula = this._formula(text);
    if (formula === null) return null;
    const node = parseFormula(formula.slice(1));
    if (node.t === 'num') return node.v;
    if (node.t === 'unary' && node.op === '-' && node.x.t === 'num') return -node.x.v;
    return node.t === 'str' && !node.v.startsWith('=') ? node.v : formula;
  }

  private _threshold(cfvo: XmlNode | undefined, fallback: ConditionalThreshold): ConditionalThreshold {
    const type = cfvo?.attrs.type;
    const value = numberAttr(cfvo?.attrs.val ?? child(cfvo, 'f')?.text);
    if (cfvo && !boolAttr(cfvo.attrs.gte, true)) this.simplified = true;
    if (type === 'min' || type === 'max') return { type };
    if (value !== undefined && type === 'num') return { type: 'number', value };
    if (value !== undefined && (type === 'percent' || type === 'percentile')) return { type, value: Math.min(100, Math.max(0, value)) };
    // A formula, which may be another one for every cell
    this.simplified = true;
    return fallback;
  }

  private _colorScale(node: XmlNode): ConditionalFormatCondition | null {
    const points = children(node, 'cfvo');
    const colors = children(node, 'color').map((c) => this._sheet.book.styles.color(c) ?? 'ffffff');
    if (points.length < 2 || points.length > 3 || colors.length < points.length) return null;
    const stop = (i: number, fallback: ConditionalThreshold): ConditionalColorStop => ({ ...this._threshold(points[i], fallback), color: `#${colors[i]}` });
    const last = points.length - 1;
    return {
      type: 'colorScale',
      min: stop(0, { type: 'min' }),
      ...(last === 2 ? { mid: stop(1, { type: 'percentile', value: 50 }) } : {}),
      max: stop(last, { type: 'max' }),
    };
  }

  /** What the extension has for a rule of the old form. */
  private _newer(id: string | undefined): XmlNode | undefined {
    const bar = this._bars.get(id ?? '');
    if (bar) bar.used = true;
    return bar?.node;
  }

  private _dataBar(node: XmlNode): ConditionalFormatCondition {
    const { styles } = this._sheet.book;
    const id = descend(this._rule.node, 'extLst', 'ext', 'id')?.text.trim().toLowerCase();
    const extended = this._rule.extended ? node : child(this._newer(id), 'dataBar');
    const [low, high] = children(extended ?? node, 'cfvo');
    const out: Extract<ConditionalFormatCondition, { type: 'dataBar' }> = { type: 'dataBar' };
    const color = styles.color(child(node, 'color') ?? child(extended, 'fillColor'));
    if (color && `#${color}` !== BAR) out.color = `#${color}`;
    const negative = boolAttr(extended?.attrs.negativeBarColorSameAsPositive) ? color : styles.color(child(extended, 'negativeFillColor'));
    if (negative && `#${negative}` !== NEGATIVE_BAR) out.negativeColor = `#${negative}`;
    if (low && low.attrs.type !== 'autoMin') out.min = this._threshold(low, { type: 'min' });
    if (high && high.attrs.type !== 'autoMax') out.max = this._threshold(high, { type: 'max' });
    if (!boolAttr(node.attrs.showValue, true)) out.showValue = false;
    if (extended?.attrs.direction === 'rightToLeft' || boolAttr(extended?.attrs.border)) this.simplified = true;
    return out;
  }

  private _iconSet(node: XmlNode): ConditionalFormatCondition | null {
    const name = node.attrs.iconSet ?? '3TrafficLights1';
    const known = Object.prototype.hasOwnProperty.call(ICONS, name) ? ICONS[name] : undefined;
    if (!known) return null;
    if (!known.exact || boolAttr(node.attrs.custom)) this.simplified = true;
    const count = ICON_SET_LABELS[known.set].length;
    const steps = children(node, 'cfvo').slice(1);
    if (steps.length !== count - (known.skip === undefined ? 1 : 2)) return null;
    const thresholds = steps.map((step, i) => this._threshold(step, { type: 'percent', value: ((i + 1) * 100) / (steps.length + 1) }));
    // Our sets have five icons where the file's has four: one starts where the next one does, and so is never shown
    if (known.skip === 0) thresholds.unshift({ type: 'min' });
    else if (known.skip !== undefined) thresholds.splice(known.skip - 1, 0, thresholds[known.skip - 1]);
    const usual = thresholds.every((t, i) => t.type === 'percent' && Math.abs(t.value! - ((i + 1) * 100) / count) < 1e-6);
    return {
      type: 'iconSet',
      icons: known.set,
      ...(usual ? {} : { thresholds }),
      ...(boolAttr(node.attrs.reverse) ? { reverse: true } : {}),
      ...(boolAttr(node.attrs.showValue, true) ? {} : { showValue: false }),
    };
  }

  /** The condition of the rule; `first` is the first cell of all its ranges, `range` where it is wanted. */
  condition(range: SelectionRange): ConditionalFormatCondition | null {
    const { node } = this._rule;
    const { attrs } = node;
    const type = attrs.type ?? '';
    const formulas = this._formulas();
    if (Object.prototype.hasOwnProperty.call(PLAIN, type)) return { type: PLAIN[type as keyof typeof PLAIN] };
    if (Object.prototype.hasOwnProperty.call(TEXTS, type) && attrs.text !== undefined) return { type: 'text', operator: TEXTS[type], text: decodeXString(attrs.text) };
    switch (type) {
      case 'cellIs': {
        const operator = attrs.operator ?? 'equal';
        const value = this._operand(formulas[0]);
        if (!COMPARISONS.has(operator) || value === null) return null;
        const out = { type: 'cellValue', operator, value } as Extract<ConditionalFormatCondition, { type: 'cellValue' }>;
        if (operator !== 'between' && operator !== 'notBetween') return out;
        const value2 = this._operand(formulas[1]);
        return value2 === null ? null : { ...out, value2 };
      }
      case 'timePeriod':
        return PERIODS.has(attrs.timePeriod ?? '') ? { type: 'date', period: attrs.timePeriod as ConditionalDatePeriod } : null;
      case 'top10': {
        const percent = boolAttr(attrs.percent);
        const rank = Math.min(Math.max(1, indexAttr(attrs.rank) ?? 10), percent ? 100 : 1000);
        return { type: boolAttr(attrs.bottom) ? 'bottom' : 'top', rank, ...(percent ? { percent } : {}) };
      }
      case 'aboveAverage': {
        const above = boolAttr(attrs.aboveAverage, true);
        const deviations = numberAttr(attrs.stdDev) ?? 0;
        if (deviations > 0) {
          const cell = coordToRef(range.start);
          const all = `$${rangeToA1(range).replace(/([A-Z]+)(\d+)/g, '$1$$$2').replace(':', ':$')}`;
          this.simplified = true;
          return { type: 'formula', formula: `=AND(ISNUMBER(${cell}),${cell}${above ? '>' : '<'}AVERAGE(${all})${above ? '+' : '-'}${deviations}*STDEV.P(${all}))` };
        }
        return { type: above ? 'aboveAverage' : 'belowAverage', ...(boolAttr(attrs.equalAverage) ? { orEqual: true } : {}) };
      }
      case 'colorScale':
      case 'dataBar':
      case 'iconSet': {
        const drawn = child(node, type);
        if (!drawn) return null;
        return type === 'colorScale' ? this._colorScale(drawn) : type === 'dataBar' ? this._dataBar(drawn) : this._iconSet(drawn);
      }
      default: {
        // `expression`, and kinds of rules that say what they test with a formula too
        const formula = this._formula(formulas[0]);
        if (type !== 'expression') this.simplified = true;
        return formula === null ? null : { type: 'formula', formula };
      }
    }
  }
}

/** A condition written for one cell, for another one. */
function moved(condition: ConditionalFormatCondition, rows: number, cols: number): ConditionalFormatCondition {
  const shift = <T extends ConditionalOperand | undefined>(operand: T): T => (typeof operand === 'string' ? (shiftFormulaReferences(operand, rows, cols) as T) : operand);
  if (condition.type === 'formula') return { ...condition, formula: shift(condition.formula) };
  if (condition.type !== 'cellValue') return condition;
  return { ...condition, value: shift(condition.value), ...(condition.value2 === undefined ? {} : { value2: shift(condition.value2) }) };
}

/** What is worked out from all cells of a rule together: it is another rule when its ranges are taken apart. */
const TOGETHER = new Set(['duplicates', 'unique', 'top', 'bottom', 'aboveAverage', 'belowAverage', 'colorScale', 'dataBar', 'iconSet']);
const DRAWN = new Set(['colorScale', 'dataBar', 'iconSet']);

export const CONDITIONAL: SheetPart = {
  elements: ['conditionalFormatting'],
  extensions: [EXTENSION],

  read(node, sheet, extension) {
    const found = foundFor(sheet);
    if (!extension) {
      const ranges = parseRanges(node.attrs.sqref);
      ranges.forEach((range) => sheet.claim(range));
      for (const rule of children(node, 'cfRule')) found.rules.push({ priority: indexAttr(rule.attrs.priority) ?? 0, ranges, node: rule, extended: false });
      return;
    }
    for (const block of children(child(node, 'conditionalFormattings'), 'conditionalFormatting')) {
      const ranges = parseRanges(child(block, 'sqref')?.text);
      for (const rule of children(block, 'cfRule')) {
        // Without a priority it adds to a rule of the old form
        if (rule.attrs.priority === undefined) found.bars.set((rule.attrs.id ?? '').toLowerCase(), { node: rule, ranges });
        else {
          ranges.forEach((range) => sheet.claim(range));
          found.rules.push({ priority: indexAttr(rule.attrs.priority) ?? 0, ranges, node: rule, extended: true });
        }
      }
    }
  },

  finish(sheet) {
    const { rules, bars } = foundFor(sheet);
    const { styles, limits } = sheet.book;
    const out: ConditionalFormatRule[] = [];
    for (const rule of [...rules].sort((a, b) => a.priority - b.priority)) {
      const { node, ranges } = rule;
      const inside = ranges.flatMap((range) => sheet.clip(range) ?? []);
      const reader = new RuleReader(sheet, rule, bars);
      const condition = inside.length > 0 ? reader.condition(inside[0]) : null;
      if (!condition || out.length + inside.length > limits.conditionalFormatsPerSheet) {
        sheet.add('conditional-formats', ranges[0]?.start);
        continue;
      }
      const { format, issues } = DRAWN.has(condition.type) ? { format: {}, issues: [] } : styles.rule(rule.extended ? child(node, 'dxf') : indexAttr(node.attrs.dxfId));
      const { bold, italic, underline, strikethrough, textColor, backgroundColor, ...rest } = format;
      const style = Object.fromEntries(Object.entries({ bold, italic, underline, strikethrough, textColor, backgroundColor }).filter(([, v]) => v !== undefined));
      if (reader.simplified || issues.length > 0 || Object.keys(rest).length > 0 || (inside.length > 1 && TOGETHER.has(condition.type))) sheet.add('conditional-details', inside[0].start);
      // Relative references are written for the first cell of all the ranges together
      const first: CellCoord = { row: Math.min(...ranges.map((r) => r.start.row)), col: Math.min(...ranges.map((r) => r.start.col)) };
      const written = condition.type === 'formula' && (numberAttr(node.attrs.stdDev) ?? 0) > 0 ? inside[0].start : first;
      for (const range of inside) {
        const own: ConditionalFormatRule = { id: `cf${out.length + 1}`, range, condition: moved(condition, range.start.row - written.row, range.start.col - written.col) };
        if (Object.keys(style).length > 0) own.format = style;
        if (boolAttr(node.attrs.stopIfTrue)) own.stopIfTrue = true;
        out.push(own);
      }
    }
    // The newer half of a rule whose older half is gone
    for (const { ranges, used } of bars.values()) if (!used) sheet.add('conditional-formats', ranges[0]?.start);
    if (out.length > 0) sheet.out.conditionalFormats = out;
  },
};

// ─── Writing ────────────────────────────────────────────

const TEXT_TYPES: Readonly<Record<ConditionalTextOperator, string>> = { contains: 'containsText', notContains: 'notContainsText', beginsWith: 'beginsWith', endsWith: 'endsWith' };
const TEXT_OPERATORS: Readonly<Record<ConditionalTextOperator, string>> = { contains: 'containsText', notContains: 'notContains', beginsWith: 'beginsWith', endsWith: 'endsWith' };

/** What Excel writes beside a rule about dates or texts, `A1` being the first cell. */
function describing(condition: ConditionalFormatCondition, cell: string): string {
  if (condition.type === 'text') {
    const text = `"${condition.text.replace(/"/g, '""')}"`;
    const pattern = `"${condition.text.replace(/[~*?]/g, '~$&').replace(/"/g, '""')}"`;
    switch (condition.operator) {
      case 'contains':
        return `NOT(ISERROR(SEARCH(${pattern},${cell})))`;
      case 'notContains':
        return `ISERROR(SEARCH(${pattern},${cell}))`;
      default: {
        const side = condition.operator === 'beginsWith' ? 'LEFT' : 'RIGHT';
        return `${side}(${cell},LEN(${text}))=${text}`;
      }
    }
  }
  const day = `FLOOR(${cell},1)`;
  const ago = `TODAY()-ROUNDDOWN(${cell},0)`;
  const ahead = `ROUNDDOWN(${cell},0)-TODAY()`;
  const month = (by: string) => `AND(MONTH(${cell})=MONTH(${by}),YEAR(${cell})=YEAR(${by}))`;
  const periods: Record<ConditionalDatePeriod, string> = {
    yesterday: `${day}=TODAY()-1`,
    today: `${day}=TODAY()`,
    tomorrow: `${day}=TODAY()+1`,
    last7Days: `AND(TODAY()-${day}<=6,${day}<=TODAY())`,
    lastWeek: `AND(${ago}>=(WEEKDAY(TODAY())),${ago}<(WEEKDAY(TODAY())+7))`,
    thisWeek: `AND(${ago}<=WEEKDAY(TODAY())-1,${ahead}<=7-WEEKDAY(TODAY()))`,
    nextWeek: `AND(${ahead}>(7-WEEKDAY(TODAY())),${ahead}<(15-WEEKDAY(TODAY())))`,
    lastMonth: month('EDATE(TODAY(),0-1)'),
    thisMonth: month('TODAY()'),
    nextMonth: month('EDATE(TODAY(),0+1)'),
  };
  switch (condition.type) {
    case 'date':
      return periods[condition.period];
    case 'blanks':
      return `LEN(TRIM(${cell}))=0`;
    case 'notBlanks':
      return `LEN(TRIM(${cell}))>0`;
    case 'errors':
      return `ISERROR(${cell})`;
    case 'notErrors':
      return `NOT(ISERROR(${cell}))`;
    default:
      return '';
  }
}

const FILE_THRESHOLDS = { min: 'min', max: 'max', number: 'num', percent: 'percent', percentile: 'percentile' } as const;
const thresholdXml = ({ type, value }: ConditionalThreshold) => element('cfvo', { type: FILE_THRESHOLDS[type], val: value });

interface WrittenRule {
  attrs: AttributeValues;
  formulas: string[];
  content: string;
  /** Looks at another sheet */
  elsewhere: boolean;
}

export function writeConditional(target: SheetWriting): void {
  const { sheet, book } = target;
  const cells = book.computed.chartCells(sheet.id);
  const extended: string[] = [];

  /** A rule's formula as the file can have it, where neither tables nor arrays are allowed; null when it can't. */
  const formulaText = (formula: string, written: WrittenRule): string | null => {
    let plain = formula;
    let tokens;
    try {
      tokens = tokenizeFormula(formula.slice(1));
    } catch {
      return null;
    }
    for (let i = tokens.length - 1; i >= 0; i--) {
      if (tokens[i].type === 'LBRACE' || tokens[i].type === 'HASH') return null;
      if (tokens[i].type !== 'STRUCT') continue;
      const start = tokens[i - 1]?.type === 'NAME' ? tokens[i - 1].start : tokens[i].start;
      const place = cells.referenceOf(`=${formula.slice(1 + start, 1 + tokens[i].end)}`);
      if (!place) return null;
      const range = rangeToA1(place).replace(/([A-Z]+)(\d+)/g, '$$$1$$$2');
      plain = `${plain.slice(0, 1 + start)}'${place.sheet.replace(/'/g, "''")}'!${range}${plain.slice(1 + tokens[i].end)}`;
    }
    const local = mapFormulaReferences(plain, (ref, text) => {
      if (ref.sheet === undefined) return null;
      if (foldCase(ref.sheet) === foldCase(sheet.name)) return text.ref;
      written.elsewhere = true;
      return null;
    });
    return writeFormula(local, book.names, undefined, true).text;
  };

  const color = (css: string): string => {
    const read = cssToHex(css);
    if (!read?.solid) target.add('colors');
    return `FF${(read?.hex ?? 'ffffff').toUpperCase()}`;
  };

  const write = (rule: ConditionalFormatRule, id: string): WrittenRule | null => {
    const { condition, range } = rule;
    const cell = coordToRef(range.start);
    const out: WrittenRule = { attrs: {}, formulas: [], content: '', elsewhere: false };
    const operand = (value: ConditionalOperand): boolean => {
      const text = typeof value === 'number' ? String(value) : value.startsWith('=') ? formulaText(value, out) : `"${value.replace(/"/g, '""')}"`;
      if (text !== null) out.formulas.push(text);
      return text !== null;
    };
    switch (condition.type) {
      case 'cellValue':
        out.attrs = { type: 'cellIs', operator: condition.operator };
        if (!operand(condition.value)) return null;
        return condition.value2 === undefined || operand(condition.value2) ? out : null;
      case 'formula':
        out.attrs = { type: 'expression' };
        return operand(condition.formula) ? out : null;
      case 'text':
        out.attrs = { type: TEXT_TYPES[condition.operator], operator: TEXT_OPERATORS[condition.operator], text: encodeXString(condition.text) };
        out.formulas.push(describing(condition, cell));
        return out;
      case 'date':
        out.attrs = { type: 'timePeriod', timePeriod: condition.period };
        out.formulas.push(describing(condition, cell));
        return out;
      case 'blanks':
      case 'notBlanks':
      case 'errors':
      case 'notErrors':
        out.attrs = { type: Object.entries(PLAIN).find(([, ours]) => ours === condition.type)![0] };
        out.formulas.push(describing(condition, cell));
        return out;
      case 'duplicates':
      case 'unique':
        out.attrs = { type: condition.type === 'unique' ? 'uniqueValues' : 'duplicateValues' };
        return out;
      case 'top':
      case 'bottom':
        out.attrs = { type: 'top10', percent: condition.percent || undefined, bottom: condition.type === 'bottom' || undefined, rank: condition.rank };
        return out;
      case 'aboveAverage':
      case 'belowAverage':
        out.attrs = { type: 'aboveAverage', aboveAverage: condition.type === 'belowAverage' ? false : undefined, equalAverage: condition.orEqual || undefined };
        return out;
      case 'colorScale': {
        const stops = [condition.min, condition.mid, condition.max].filter((s): s is ConditionalColorStop => s !== undefined);
        out.attrs = { type: 'colorScale' };
        out.content = element('colorScale', {}, stops.map(thresholdXml).join('') + stops.map((s) => element('color', { rgb: color(s.color) })).join(''));
        return out;
      }
      case 'iconSet': {
        const count = ICON_SET_LABELS[condition.icons].length;
        const steps = condition.thresholds ?? Array.from({ length: count - 1 }, (_, i): ConditionalThreshold => ({ type: 'percent', value: ((i + 1) * 100) / count }));
        out.attrs = { type: 'iconSet' };
        out.content = element(
          'iconSet',
          { iconSet: FILE_ICONS[condition.icons], showValue: condition.showValue === false ? false : undefined, reverse: condition.reverse || undefined },
          thresholdXml({ type: 'percent', value: 0 }) + steps.map(thresholdXml).join('')
        );
        if (condition.labels) target.add('conditional-details', range.start);
        return out;
      }
      case 'dataBar': {
        const { min, max, showValue } = condition;
        const fill = color(condition.color ?? BAR);
        out.attrs = { type: 'dataBar' };
        out.content =
          element('dataBar', { showValue: showValue === false ? false : undefined }, thresholdXml(min ?? { type: 'min' }) + thresholdXml(max ?? { type: 'max' }) + element('color', { rgb: fill })) +
          `<extLst><ext uri="${RULE_EXTENSION}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:id>${id}</x14:id></ext></extLst>`;
        const point = (threshold: ConditionalThreshold | undefined, automatic: string) =>
          threshold ? element('x14:cfvo', { type: FILE_THRESHOLDS[threshold.type] }, threshold.value === undefined ? '' : `<xm:f>${threshold.value}</xm:f>`) : element('x14:cfvo', { type: automatic });
        const bar =
          point(min, 'autoMin') +
          point(max, 'autoMax') +
          element('x14:negativeFillColor', { rgb: color(condition.negativeColor ?? NEGATIVE_BAR) }) +
          element('x14:axisColor', { rgb: 'FF000000' });
        extended.push(block(element('x14:cfRule', { type: 'dataBar', id }, element('x14:dataBar', { minLength: 0, maxLength: 100, gradient: false }, bar)), range));
        return out;
      }
    }
  };
  const block = (rule: string, range: SelectionRange) =>
    `<x14:conditionalFormatting xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">${rule}<xm:sqref>${rangeToA1(range)}</xm:sqref></x14:conditionalFormatting>`;

  (sheet.conditionalFormats ?? []).forEach((rule, i) => {
    const id = `{00000000-0000-4000-8000-${String(i + 1).padStart(12, '0')}}`;
    const written = write(rule, id);
    if (!written) return target.add('conditional-formats', rule.range.start);
    if (rule.label) target.add('conditional-details', rule.range.start);
    const { index, xml, issues } = book.styles.rule(DRAWN.has(rule.condition.type) ? {} : (rule.format ?? {}));
    target.addIssues(issues, 'conditional-details');
    const attrs = { priority: i + 1, stopIfTrue: rule.stopIfTrue || undefined };
    if (written.elsewhere) {
      const formulas = written.formulas.map((f) => `<xm:f>${escapeText(encodeXString(f))}</xm:f>`).join('');
      extended.push(block(element('x14:cfRule', { ...written.attrs, ...attrs, id }, formulas + (xml ? `<x14:dxf>${xml}</x14:dxf>` : '')), rule.range));
      return;
    }
    const formulas = written.formulas.map((f) => `<formula>${escapeText(encodeXString(f))}</formula>`).join('');
    target.element(
      'conditionalFormatting',
      element('conditionalFormatting', { sqref: rangeToA1(rule.range) }, element('cfRule', { type: undefined, ...written.attrs, dxfId: xml ? index : undefined, ...attrs }, formulas + written.content))
    );
  });
  if (extended.length > 0) target.extension(EXTENSION, `<x14:conditionalFormattings>${extended.join('')}</x14:conditionalFormattings>`);
}
