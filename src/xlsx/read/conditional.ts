/**
 * Reads conditional formats. Rules that look at other sheets are in an
 * extension of the file format (`x14`); data bars are in it and in their
 * old form too, each with a half of what they are.
 */
import { type ConditionalColorStop, type ConditionalDatePeriod, type ConditionalFormatCondition, type ConditionalFormatRule, type ConditionalIconSetName, type ConditionalOperand, type ConditionalTextOperator, type ConditionalThreshold, type SelectionRange, coordToRef } from '../../types.js';
import { shiftFormulaReferences } from '../../utils/references.js';
import { parseFormula } from '../../engine/parser.js';
import { ICON_SET_LABELS, rangeToA1 } from '../../utils/conditional-format.js';
import { BAR, DRAWN, EXTENSION, NEGATIVE_BAR, PLAIN } from '../conditional.js';
import { type XmlNode, boolAttr, child, children, decodeXString, descend, indexAttr, numberAttr } from './xml.js';
import { type SheetPart, type SheetReading, parseRanges } from './sheet.js';
import { firstCell } from '../rules.js';
import { DAYS_1904, isLikelyDay } from './days.js';
import { readRuleFormula } from './rules.js';

const COMPARISONS = new Set(['greaterThan', 'greaterThanOrEqual', 'lessThan', 'lessThanOrEqual', 'equal', 'notEqual', 'between', 'notBetween']);
const PERIODS = new Set(['yesterday', 'today', 'tomorrow', 'last7Days', 'lastWeek', 'thisWeek', 'nextWeek', 'lastMonth', 'thisMonth', 'nextMonth']);
const TEXTS: Readonly<Record<string, ConditionalTextOperator>> = { containsText: 'contains', notContainsText: 'notContains', beginsWith: 'beginsWith', endsWith: 'endsWith' };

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
    private readonly _bars: Found['bars'],
    private readonly _inside: readonly SelectionRange[]
  ) {}

  /** A formula as a rule has it, or null when there can be none. */
  private _formula(text: string | undefined): string | null {
    const read = readRuleFormula(this._sheet, text, this._inside[0].start);
    if (read?.unknown) this.simplified = true;
    return read && read.formula;
  }

  /** A number the cells are compared with: a day when they are days. */
  private _number(value: number): number {
    const { book, days } = this._sheet;
    return book.date1904 && isLikelyDay(value) && days.anyIn(this._inside) ? value + DAYS_1904 : value;
  }

  private _formulas(): string[] {
    return children(this._rule.node, this._rule.extended ? 'f' : 'formula').map((f) => f.text);
  }

  private _operand(text: string | undefined): ConditionalOperand | null {
    const formula = this._formula(text);
    if (formula === null) return null;
    const node = parseFormula(formula.slice(1));
    if (node.t === 'num') return this._number(node.v);
    if (node.t === 'unary' && node.op === '-' && node.x.t === 'num') return -node.x.v;
    return node.t === 'str' && !node.v.startsWith('=') ? node.v : formula;
  }

  private _threshold(cfvo: XmlNode | undefined, fallback: ConditionalThreshold): ConditionalThreshold {
    const type = cfvo?.attrs.type;
    const value = numberAttr(cfvo?.attrs.val ?? child(cfvo, 'f')?.text);
    if (cfvo && !boolAttr(cfvo.attrs.gte, true)) this.simplified = true;
    if (type === 'min' || type === 'max') return { type };
    if (value !== undefined && type === 'num') return { type: 'number', value: this._number(value) };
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

  /** The condition of the rule, for the first of its ranges. */
  condition(): ConditionalFormatCondition | null {
    const [range] = this._inside;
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

export const CONDITIONAL: SheetPart = {
  elements: ['conditionalFormatting'],
  extensions: [EXTENSION],

  read(node, sheet, extension) {
    const found = foundFor(sheet);
    if (!extension) {
      const ranges = parseRanges(node.attrs.sqref, sheet.budget);
      ranges.forEach((range) => sheet.claim(range));
      for (const rule of children(node, 'cfRule')) found.rules.push({ priority: indexAttr(rule.attrs.priority) ?? 0, ranges, node: rule, extended: false });
      return;
    }
    for (const block of children(child(node, 'conditionalFormattings'), 'conditionalFormatting')) {
      const ranges = parseRanges(child(block, 'sqref')?.text, sheet.budget);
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

  async finish(sheet) {
    const { rules, bars } = foundFor(sheet);
    const { styles, limits, pace } = sheet.book;
    const out: ConditionalFormatRule[] = [];
    // Those that come to nothing take their time too
    let tries = limits.conditionalFormatsPerSheet * 4;
    // Many rules can have the same ranges, and many of them
    const onSheet = new Map<readonly SelectionRange[], { inside: SelectionRange[]; first: SelectionRange['start'] }>();
    const placed = (ranges: readonly SelectionRange[]) => {
      let place = onSheet.get(ranges);
      if (!place) onSheet.set(ranges, (place = { inside: ranges.flatMap((range) => sheet.clip(range) ?? []), first: ranges.length > 0 ? firstCell(ranges) : { row: 0, col: 0 } }));
      return place;
    };
    for (const rule of [...rules].sort((a, b) => a.priority - b.priority)) {
      if (pace.due) await pace.pause();
      const { node, ranges } = rule;
      const { inside, first } = placed(ranges);
      const reader = new RuleReader(sheet, rule, bars, inside);
      const condition = inside.length > 0 && out.length + inside.length <= limits.conditionalFormatsPerSheet && tries-- > 0 ? reader.condition() : null;
      if (!condition) {
        sheet.add('conditional-formats', ranges[0]?.start);
        continue;
      }
      const { format, issues } = DRAWN.has(condition.type) ? { format: {}, issues: [] } : styles.rule(rule.extended ? child(node, 'dxf') : indexAttr(node.attrs.dxfId));
      const { bold, italic, underline, strikethrough, textColor, backgroundColor, ...rest } = format;
      const style = Object.fromEntries(Object.entries({ bold, italic, underline, strikethrough, textColor, backgroundColor }).filter(([, v]) => v !== undefined));
      if (reader.simplified || issues.length > 0 || Object.keys(rest).length > 0 || (inside.length > 1 && TOGETHER.has(condition.type))) sheet.add('conditional-details', inside[0].start);
      // Relative references are written for the first cell of all the ranges together
      const written = condition.type === 'formula' && (numberAttr(node.attrs.stdDev) ?? 0) > 0 ? inside[0].start : first;
      for (const range of inside) {
        if (pace.due) await pace.pause();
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
