/**
 * Writes conditional formats: rules that look at other sheets into an
 * extension of the file format (`x14`), data bars into it and in their old
 * form beside it, for programs that don't know the new one.
 */
import { type ConditionalColorStop, type ConditionalDatePeriod, type ConditionalFormatCondition, type ConditionalFormatRule, type ConditionalIconSetName, type ConditionalOperand, type ConditionalTextOperator, type ConditionalThreshold, type SelectionRange, coordToRef } from '../../types.js';
import { tokenizeFormula } from '../../engine/parser.js';
import { ICON_SET_LABELS, rangeToA1 } from '../../utils/conditional-format.js';
import { mapFormulaReferences } from '../../utils/references.js';
import { foldCase } from '../../engine/values.js';
import { type AttributeValues, element, escapeText } from '../xml.js';
import { BAR, DRAWN, EXTENSION, NEGATIVE_BAR, PLAIN } from '../conditional.js';
import type { SheetWriting } from './sheet.js';
import { writeFormula } from './formulas.js';
import { cssToHex } from './colors.js';
import { encodeXString } from './xml.js';

const RULE_EXTENSION = '{B025F937-C7B1-47D3-B67F-A62EFF666E3E}';
const FILE_ICONS: Readonly<Record<ConditionalIconSetName, string>> = { arrows3: '3Arrows', arrows5: '5Arrows', shapes3: '3Signs', symbols3: '3Symbols2', bars5: '5Rating' };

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
