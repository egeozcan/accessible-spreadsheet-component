/** Reads data validation, from where it has always been and from the extension Excel puts rules in that look at other sheets. */
import type { SelectionRange, SheetValidation, SheetValidationOperator, SheetValidationType } from '../../types.js';
import { parseDelimited } from '../../utils/delimited.js';
import { shiftFormulaReferences } from '../../utils/references.js';
import { MAX_LIST_VALUE, MAX_LIST_VALUES, MAX_VALIDATION_RANGES, VALIDATIONS, VALIDATION_OPERATORS, VALIDATION_TYPES, hasLimits, takesTwo } from '../../validation/rule.js';
import { type SheetPart, type SheetReading, collect } from './sheet.js';
import { firstCell } from '../rules.js';
import { type Budget, COST } from '../budget.js';
import { DAYS_1904, isLikelyDay } from './days.js';
import { readRuleFormula } from './rules.js';
import { type XmlAttributes, type XmlNode, boolAttr, child, children, decodeXString } from './xml.js';

const EXTENSION = '{CCE6A557-97BC-4B89-ADB6-D9C93CAAB3DF}';
const MAX_TITLE = 255;
const MAX_MESSAGE = 2000;

interface FileRule {
  attrs: XmlAttributes;
  ranges: SelectionRange[];
  formulas: Array<string | undefined>;
  /** A list with commas in its values */
  list?: string;
}

const found = new WeakMap<SheetReading, FileRule[]>();

async function fileRule(node: XmlNode, sheet: SheetReading): Promise<FileRule> {
  // In the extension, what else are attributes and texts are elements
  const formula = (name: string) => {
    const at = child(node, name);
    return child(at, 'f')?.text ?? at?.text;
  };
  return {
    attrs: node.attrs,
    ranges: await sheet.ranges(node.attrs.sqref ?? child(node, 'sqref')?.text),
    formulas: [formula('formula1'), formula('formula2')],
    list: child(node, 'list')?.text,
  };
}

/** The values of a list that is written out, null when its source is a formula. */
function listValues({ formulas, list }: FileRule, budget: Budget): string[] | null {
  budget.spend((list ?? formulas[0] ?? '').length * COST.split);
  if (list !== undefined) return parseDelimited(decodeXString(list))[0] ?? [];
  const text = decodeXString(formulas[0] ?? '').trim();
  if (text.length < 2 || text[0] !== '"' || text[text.length - 1] !== '"') return null;
  // Quotes in it are doubled; a single one ends the text, and it goes on as a formula
  const parts = text.slice(1, -1).split('""');
  return parts.some((part) => part.includes('"')) ? null : parts.join('"').split(',');
}

/** What the file says of a rule, but for where it is; null when it can't be. */
function readRule(rule: FileRule, sheet: SheetReading, inside: readonly SelectionRange[]): { rule: Omit<SheetValidation, 'id' | 'ranges'>; simplified: boolean } | null {
  const { attrs, formulas } = rule;
  const type = (attrs.type === undefined || attrs.type === 'none' ? 'any' : attrs.type) as SheetValidationType;
  if (!VALIDATION_TYPES.includes(type)) return null;
  const out: Omit<SheetValidation, 'id' | 'ranges'> = { type };
  let simplified = false;
  const formula = (n: 0 | 1): boolean => {
    const read = readRuleFormula(sheet, formulas[n], inside[0].start);
    if (!read) return false;
    if (read.unknown) simplified = true;
    const number = sheet.book.date1904 && /^=\d+(\.\d+)?$/.test(read.formula) ? Number(read.formula.slice(1)) : NaN;
    const day = type === 'date' ? !Number.isNaN(number) : (type === 'whole' || type === 'decimal') && isLikelyDay(number) && sheet.days.anyIn(inside);
    out[n === 0 ? 'formula1' : 'formula2'] = day ? `=${number + DAYS_1904}` : read.formula;
    return true;
  };
  if (hasLimits(type)) {
    const operator = (attrs.operator ?? 'between') as SheetValidationOperator;
    if (!VALIDATION_OPERATORS.includes(operator) || !formula(0) || (takesTwo(operator) && !formula(1))) return null;
    if (operator !== 'between') out.operator = operator;
  } else if (type !== 'any') {
    const values = type === 'list' ? listValues(rule, sheet.budget) : null;
    if (values) {
      const texts = values.map((v) => v.trim()).filter((v) => v !== '');
      if (texts.length === 0) return null;
      out.values = texts.slice(0, MAX_LIST_VALUES).map((v) => v.slice(0, MAX_LIST_VALUE));
      if (texts.length > MAX_LIST_VALUES || texts.some((v) => v.length > MAX_LIST_VALUE)) simplified = true;
    } else if (!formula(0)) return null;
    if (type === 'list' && boolAttr(attrs.showDropDown)) out.dropdown = false;
  }
  if (type !== 'any' && !boolAttr(attrs.allowBlank)) out.ignoreBlank = false;

  const text = (name: string, max: number): string | undefined => {
    const value = decodeXString(attrs[name] ?? '');
    if (value.length > max) simplified = true;
    return value.slice(0, max) || undefined;
  };
  const [promptTitle, prompt] = [text('promptTitle', MAX_TITLE), text('prompt', MAX_MESSAGE)];
  if (promptTitle ?? prompt) {
    // A message that is written but not shown says nothing to anyone
    if (!boolAttr(attrs.showInputMessage)) simplified = true;
    else out.prompt = prompt ? { ...(promptTitle ? { title: promptTitle } : {}), text: prompt } : { text: promptTitle! };
  }
  if (type === 'any') return out.prompt || simplified ? { rule: out, simplified } : null;
  const [title, error] = [text('errorTitle', MAX_TITLE), text('error', MAX_MESSAGE)];
  const enforced = boolAttr(attrs.showErrorMessage);
  // A rule that says nothing and lets everything in: the mildest there is here says so, and lets it in
  if (!enforced) simplified = true;
  const style = !enforced || attrs.errorStyle === 'information' ? 'information' : attrs.errorStyle === 'warning' ? 'warning' : 'stop';
  if (style !== 'stop' || title || error) out.error = { style, ...(title ? { title } : {}), ...(error ? { text: error } : {}) };
  return { rule: out, simplified };
}

/** The rule written for one cell, for another one. */
function moved(sheet: SheetReading, rule: Omit<SheetValidation, 'id' | 'ranges'>, rows: number, cols: number): Omit<SheetValidation, 'id' | 'ranges'> {
  sheet.move(rule.formula1, rule.formula2);
  const out = { ...rule };
  if (rule.formula1 !== undefined) out.formula1 = shiftFormulaReferences(rule.formula1, rows, cols);
  if (rule.formula2 !== undefined) out.formula2 = shiftFormulaReferences(rule.formula2, rows, cols);
  return out;
}

export const VALIDATION: SheetPart = {
  elements: ['dataValidations'],
  extensions: [EXTENSION],

  async read(node, sheet, extension) {
    const list = extension ? child(node, 'dataValidations') : node;
    const rules: FileRule[] = [];
    await sheet.book.pace.each(children(list, 'dataValidation'), async (rule) => void rules.push(await fileRule(rule, sheet)));
    collect(found, sheet, rules);
  },

  async finish(sheet) {
    const { pace, limits } = sheet.book;
    const out: SheetValidation[] = [];
    const most = Math.min(VALIDATIONS.limit * 4, limits.objectsPerSheet);
    // Those that come to nothing take their time too
    let tries = most * 2;
    await pace.each(found.get(sheet) ?? [], async (fileRule) => {
      const { ranges, attrs } = fileRule;
      const inside = await sheet.clipAll(ranges);
      const read = inside.length > 0 && out.length < most && tries-- > 0 ? readRule(fileRule, sheet, inside) : null;
      if (!read) {
        // `none` without a message is no rule
        if (attrs.type !== undefined && attrs.type !== 'none') sheet.add('validations', ranges[0]?.start);
        return;
      }
      if (read.simplified) sheet.add('validation-details', inside[0].start);
      if (read.rule.type === 'any' && !read.rule.prompt) return;
      const first = firstCell(ranges);
      for (let i = 0; i < inside.length && out.length < most; i += MAX_VALIDATION_RANGES) {
        if (pace.step()) await pace.pause();
        const { row, col } = inside[i].start;
        // Of rules that overlap the one with the lowest id counts: the first in the file
        out.push({ id: `rule${String(out.length + 1).padStart(4, '0')}`, ranges: inside.slice(i, i + MAX_VALIDATION_RANGES), ...moved(sheet, read.rule, row - first.row, col - first.col) });
      }
    });
    if (out.length > 0) sheet.out.validations = out;
  },
};
