/** What a call of a built-in function costs, for `maxSteps`: about the time it takes for each part of a formula. */
import { RangeValue } from './values.js';

/** Functions that find a value in cells without looking at each of them */
const FINDS = new Set(['HLOOKUP', 'INDEX', 'LOOKUP', 'MATCH', 'VLOOKUP', 'XLOOKUP', 'XMATCH']);
/** Those that take a row times a column for each value of their result, or go through a matrix once for each column */
const MATRIX = new Set(['MDETERM', 'MINVERSE', 'MMULT']);
/** Characters of a text that take as long as one value */
const TEXT = 64;

export function callSteps(name: string, args: readonly unknown[]): number {
  if (MATRIX.has(name)) {
    const [a, b] = args;
    // Multiplying two numbers is far less than reading them
    return a instanceof RangeValue ? (a.values.length * (b instanceof RangeValue ? b.cols : a.cols)) >> 4 : 1;
  }
  let steps = 1;
  // `*` and `?` stand for any characters: then each value is compared
  const finds = FINDS.has(name) && !args.some((arg) => typeof arg === 'string' && /[*?~]/.test(arg));
  for (const arg of args) {
    if (arg instanceof RangeValue) steps += finds ? arg.values.length >> 6 : arg.values.length;
    else if (typeof arg === 'string') steps += Math.floor(arg.length / TEXT);
  }
  return steps;
}
