/**
 * What the columns of a filter select, as a file says it: a list of texts
 * and dates, comparisons, the largest or smallest, what lies above the
 * average, or dates of some time. Colours and icons are none of these: only
 * the rows that are hidden tell what they show.
 */
import type { CellValue } from '../../types.js';
import { cellMatchesCriteria, compileWildcard } from '../../engine/functions.js';
import { foldText, numberToText } from '../../engine/values.js';
import { dateSerialToDate } from '../../utils/date-serial.js';
import { type XmlNode, boolAttr, children, decodeXString, numberAttr } from './xml.js';

/** What a cell in a filtered column has and shows; one that shows nothing is a blank. */
export interface FilteredValue {
  value: CellValue;
  text: string;
  /** Texts of the values in it, when it has several */
  items?: readonly string[];
}
type Test = (cell: FilteredValue) => boolean;

export interface Criterion {
  /** The texts of a list */
  values?: string[];
  /** A list with no more to it than its texts and blanks: the grid's filter as it is */
  isList?: boolean;
  blank: boolean;
  /** It goes by all numbers of the column, which `test` gets */
  ofNumbers?: boolean;
  test(numbers: number[]): Test;
}
const ofNumbers = (test: (numbers: number[]) => (value: number) => boolean): Criterion => ({
  ofNumbers: true,
  blank: false,
  test: (numbers) => {
    const among = test(numbers);
    return ({ value }) => typeof value === 'number' && among(value);
  },
});

const OPERATORS = new Map([['equal', '='], ['notEqual', '<>'], ['greaterThan', '>'], ['greaterThanOrEqual', '>='], ['lessThan', '<'], ['lessThanOrEqual', '<=']]);
/** Undefined for LibreOffice's `**none**`, which is "not empty" there */
const operatorOf = (node: XmlNode): string | undefined => OPERATORS.get(node.attrs.operator ?? 'equal');

const attr = (node: XmlNode, name: string): string => decodeXString(node.attrs[name] ?? '');

const TIME_PARTS = [['year', ''], ['month', '-'], ['day', '-'], ['hour', 'T'], ['minute', ':'], ['second', ':']] as const;

/** A year, month, …, second of a list as dates begin that are in it: `2026-03`. */
function dateGroup({ attrs }: XmlNode): string | null {
  const last = TIME_PARTS.findIndex(([part]) => part === attrs.dateTimeGrouping);
  if (last < 0 || !attrs.year) return null;
  return TIME_PARTS.slice(0, last + 1).map(([part, before]) => before + (attrs[part] ?? '').padStart(before ? 2 : 4, '0')).join('');
}
const DATE_LENGTHS = [4, 7, 10, 13, 16, 19];

/** `x > 1000`: numbers with numbers, texts with texts, and `=` and `<>` with wildcards, as in `COUNTIF`. */
function comparison(node: XmlNode, moved: number): { test: Test; blank: boolean } {
  const operator = operatorOf(node)!;
  let operand = attr(node, 'val');
  // A space is how files say blank
  if (operand.trim() === '') return { test: () => operator !== '=', blank: operator === '=' };
  const number = Number(operand);
  if (!Number.isNaN(number)) operand = numberToText(number + moved);
  const criteria = operator + operand;
  const same = operator === '=' || operator === '<>';
  const shown = same && !compileWildcard(operand) ? foldText(attr(node, 'val').trim()) : null;
  return {
    test: ({ value, text }) => {
      if (shown !== null && foldText(text.trim()) === shown) return operator === '=';
      return cellMatchesCriteria(typeof value === 'number' || typeof value === 'boolean' ? value : text, criteria);
    },
    blank: operator === '<>',
  };
}

function dynamic({ attrs }: XmlNode, moved: number): Criterion | null {
  const { type = '' } = attrs;
  if (/^(above|below)Average$/.test(type)) {
    return ofNumbers((numbers) => {
      const average = numbers.reduce((sum, n) => sum + n, 0) / numbers.length;
      return (n) => (type === 'aboveAverage' ? n > average : n < average);
    });
  }
  const part = /^([MQ])(\d+)$/.exec(type);
  const from = numberAttr(attrs.val);
  const to = numberAttr(attrs.maxVal);
  let inside: (n: number) => boolean;
  if (part) {
    const months = part[1] === 'Q' ? 3 : 1;
    inside = (n) => n >= 0 && Math.floor(dateSerialToDate(n).getUTCMonth() / months) === Number(part[2]) - 1;
  } else if (from !== undefined && to !== undefined) {
    // "This month" is the one there was when it was applied
    inside = (n) => n >= from + moved && n < to + moved;
  } else return null;
  return ofNumbers(() => inside);
}

/**
 * The criterion of a `<filterColumn>`, or null for one only the file's rows tell.
 *
 * @param moved - Added to numbers that are days, in a file that counts them from another one
 */
export function readCriterion(node: XmlNode, moved: number): Criterion | null {
  if (node.name === 'filters') {
    const values = children(node, 'filter').map((f) => attr(f, 'val'));
    const days = new Set(children(node, 'dateGroupItem').flatMap((group) => dateGroup(group) ?? []));
    const blank = boolAttr(node.attrs.blank) || values.includes('');
    const texts = [...new Set(values.filter((v) => v !== ''))];
    return { values: texts, isList: days.size === 0, blank, test: () => listTest(texts, days) };
  }
  if (node.name === 'customFilters') {
    const given = children(node, 'customFilter');
    if (given.length === 0 || !given.every(operatorOf)) return null;
    const tests = given.map((f) => comparison(f, moved));
    const joined = (is: (test: (typeof tests)[number]) => boolean) => (boolAttr(node.attrs.and) ? tests.every(is) : tests.some(is));
    return {
      blank: joined((t) => t.blank),
      test: () => (cell) => joined((t) => t.test(cell)),
    };
  }
  if (node.name === 'top10') {
    const { val, top, percent } = node.attrs;
    const count = numberAttr(val) ?? 10;
    const largest = top === undefined || boolAttr(top);
    return ofNumbers((numbers) => {
      const sorted = numbers.sort((a, b) => (largest ? b - a : a - b));
      const last = sorted[Math.max(1, Math.min(sorted.length, Math.floor(boolAttr(percent) ? (sorted.length * count) / 100 : count))) - 1];
      return (n) => (largest ? n >= last : n <= last);
    });
  }
  return node.name === 'dynamicFilter' ? dynamic(node, moved) : null;
}

/** Whether a list has what a cell shows: its text, whatever its case, or the plain number. */
function listTest(values: readonly string[], days: ReadonlySet<string>): Test {
  const texts = new Set(values.map((v) => foldText(v.trim())));
  // Writers that don't format numbers have them plain
  const numbers = new Set(values.map((v) => (v.trim() === '' ? NaN : Number(v))));
  return ({ value, text, items }) => {
    if (items) return items.some((item) => texts.has(foldText(item.trim())));
    if (texts.has(foldText(text.trim()))) return true;
    if (typeof value !== 'number' || numbers.has(value) || days.size === 0) return numbers.has(value as number);
    // Half a second of what a number can't hold exactly
    const date = dateSerialToDate(value + 5e-6);
    return !Number.isNaN(date.getTime()) && DATE_LENGTHS.some((length) => days.has(date.toISOString().slice(0, length)));
  };
}
