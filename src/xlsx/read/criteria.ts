/**
 * What the columns of a filter select, as a file says it: a list of texts
 * and dates, comparisons, the largest or smallest, what lies above the
 * average, or dates of some time. Colours and icons are none of these: only
 * the rows that are hidden tell what they show.
 */
import type { CellValue } from '../../types.js';
import { cellMatchesCriteria, compileWildcard } from '../../engine/functions.js';
import { foldText, numberToText } from '../../engine/values.js';
import { dateSerialToDate, dateToSerial } from '../../utils/date-serial.js';
import { type XmlNode, boolAttr, children, decodeXString, indexAttr, numberAttr } from './xml.js';

/** What a cell in a filtered column has and shows; one that shows nothing is a blank. */
export interface FilteredValue {
  value: CellValue;
  text: string;
  /** Texts of the values in it, when it has several */
  items?: readonly string[];
}
type Test = (cell: FilteredValue) => boolean;

export type Criterion =
  | { is: 'list'; values: string[]; blank: boolean; days: Array<[from: number, to: number]> }
  | { is: 'test'; blank: boolean; test: Test }
  /** One that goes by all numbers of the column */
  | { is: 'of numbers'; test: (numbers: number[]) => (value: number) => boolean };

const OPERATORS: Readonly<Record<string, string>> = { equal: '=', notEqual: '<>', greaterThan: '>', greaterThanOrEqual: '>=', lessThan: '<', lessThanOrEqual: '<=' };

const attr = (node: XmlNode, name: string): string => decodeXString(node.attrs[name] ?? '');

/** The days, hours, … of a group of dates in a list, as serials. */
function dateGroup({ attrs }: XmlNode): [from: number, to: number] | null {
  const parts = ['year', 'month', 'day', 'hour', 'minute', 'second'];
  const given = parts.map((part, i) => indexAttr(attrs[part]) ?? (i === 1 || i === 2 ? 1 : 0));
  const last = parts.indexOf(attrs.dateTimeGrouping ?? '');
  if (last < 0 || !attrs.year) return null;
  const [from, to] = [0, 1].map((more) => {
    const [year, month, day, ...time] = given.map((n, i) => (i === last ? n + more : n));
    return dateToSerial(year, month - 1, day, ...(time as [number, number, number]));
  });
  // Half a second of what a number can't hold exactly
  return [from - 5e-6, to - 5e-6];
}

/** LibreOffice writes `**none**` for "not empty" */
const unknownOperator = (node: XmlNode): boolean => node.attrs.operator !== undefined && !(node.attrs.operator in OPERATORS);

/** `x > 1000`: numbers with numbers, texts with texts, and `=` and `<>` with wildcards, as in `COUNTIF`. */
function comparison(node: XmlNode, moved: number): { test: Test; blank: boolean } {
  const operator = OPERATORS[node.attrs.operator ?? 'equal'];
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
    const above = type === 'aboveAverage';
    return {
      is: 'of numbers',
      test: (numbers) => {
        const average = numbers.reduce((sum, n) => sum + n, 0) / numbers.length;
        return (n) => (above ? n > average : n < average);
      },
    };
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
  return { is: 'test', blank: false, test: ({ value }) => typeof value === 'number' && inside(value) };
}

/**
 * The criterion of a `<filterColumn>`, or null for one only the file's rows tell.
 *
 * @param moved - Added to numbers that are days, in a file that counts them from another one
 */
export function readCriterion(node: XmlNode, moved: number): Criterion | null {
  if (node.name === 'filters') {
    const values = children(node, 'filter').map((f) => attr(f, 'val'));
    const days = children(node, 'dateGroupItem').flatMap((group) => {
      const range = dateGroup(group);
      return range ? [range] : [];
    });
    const blank = boolAttr(node.attrs.blank) || values.includes('');
    return { is: 'list', values: [...new Set(values.filter((v) => v !== ''))], blank, days };
  }
  if (node.name === 'customFilters') {
    const given = children(node, 'customFilter');
    if (given.length === 0 || given.some(unknownOperator)) return null;
    const tests = given.map((f) => comparison(f, moved));
    const all = boolAttr(node.attrs.and);
    return {
      is: 'test',
      blank: all ? tests.every((t) => t.blank) : tests.some((t) => t.blank),
      test: (cell) => (all ? tests.every((t) => t.test(cell)) : tests.some((t) => t.test(cell))),
    };
  }
  if (node.name === 'top10') {
    const { val, top, percent } = node.attrs;
    const count = numberAttr(val) ?? 10;
    const largest = top === undefined || boolAttr(top);
    return {
      is: 'of numbers',
      test: (numbers) => {
        const sorted = numbers.sort((a, b) => (largest ? b - a : a - b));
        const last = sorted[Math.max(1, Math.min(sorted.length, Math.floor(boolAttr(percent) ? (sorted.length * count) / 100 : count))) - 1];
        return (n) => (largest ? n >= last : n <= last);
      },
    };
  }
  return node.name === 'dynamicFilter' ? dynamic(node, moved) : null;
}

/** Whether a list has what a cell shows: its text, whatever its case, or the plain number. */
export function listTest({ values, days }: Extract<Criterion, { is: 'list' }>): Test {
  const texts = new Set(values.map((v) => foldText(v.trim())));
  // Writers that don't format numbers have them plain
  const numbers = new Set(values.map((v) => (v.trim() === '' ? NaN : Number(v))));
  return ({ value, text, items }) => {
    if (items) return items.some((item) => texts.has(foldText(item.trim())));
    if (texts.has(foldText(text.trim()))) return true;
    return typeof value === 'number' && (numbers.has(value) || days.some(([from, to]) => value >= from && value < to));
  };
}
