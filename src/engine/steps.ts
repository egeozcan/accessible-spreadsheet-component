/** What a call of a built-in function costs by what it is given, for `maxSteps`; what it does beyond that it says with `tick()`. */
import { RangeValue } from './values.js';
import { CHARS_PER_STEP } from './watch.js';

/**
 * Functions that go over the ranges they are given in their own way, and
 * count that: up to what they find, with an index, or once for many calls.
 */
const COUNTED = new Set(
  `AVERAGEIF AVERAGEIFS COUNTIF COUNTIFS HLOOKUP LARGE LOOKUP MATCH MAXIFS MINIFS PERCENTILE PERCENTILE.EXC PERCENTILE.INC PERCENTRANK PERCENTRANK.EXC PERCENTRANK.INC
  QUARTILE QUARTILE.EXC QUARTILE.INC RANK RANK.AVG RANK.EQ SMALL SUMIF SUMIFS VLOOKUP XLOOKUP XMATCH`.split(/\s+/)
);

/** Functions that note every value they are given, to find it again. */
const NOTING = new Set('HAS HASALL HASANY MODE MODE.MULT MODE.SNGL UNIQUE'.split(' '));

/** Bytes a call of a built-in function takes until it ends, beside its arguments and its result: a copy of each value, or a note about it. */
export function callBytes(name: string, args: readonly unknown[]): number {
  if (COUNTED.has(name)) return 0;
  let values = 0;
  for (const arg of args) if (arg instanceof RangeValue) values += arg.values.length;
  return values * (NOTING.has(name) ? 150 : 16);
}

export function callSteps(name: string, args: readonly unknown[]): number {
  let steps = 1;
  const counted = COUNTED.has(name);
  for (const arg of args) {
    if (arg instanceof RangeValue) steps += counted ? 0 : arg.values.length;
    else if (typeof arg === 'string') steps += Math.floor(arg.length / CHARS_PER_STEP);
  }
  return steps;
}
