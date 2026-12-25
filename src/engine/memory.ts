/** About how many bytes values take, for `maxBytes`. Meant to be more than they do. */
import { LambdaValue, RangeValue } from './values.js';

/** A spilled value, with its cell and what the engine notes of it */
const SPILLED_VALUE = 220;
/** A value of an array kept in a cell */
const KEPT_VALUE = 40;
/** A place in an array, what a number takes that isn't whole, and a text beside its characters */
const PLACE = 8;
const FRACTION = 16;
const TEXT = 32;
/** Up to so many characters a text put together is one, longer ones are pieces until something reads them */
const SHORT = 13;

/**
 * Makes one text of one put together from pieces, which takes 32 bytes for
 * each of them and keeps them all, and gives its length.
 */
export function flatLength(text: string): number {
  if (text.length >= SHORT) text.charCodeAt(0);
  return text.length;
}

function valueBytes(value: unknown, shared: boolean): number {
  if (typeof value === 'number') return Object.is(value | 0, value) ? PLACE : PLACE + FRACTION;
  if (typeof value === 'string') return shared ? PLACE : PLACE + TEXT + flatLength(value) * (value.length < SHORT ? 1 : 2);
  if (value instanceof RangeValue) return PLACE + arrayBytes(value);
  return value instanceof LambdaValue ? PLACE + 100 : PLACE;
}

/** What an array takes while a formula holds it. `shared`: its texts are those of cells; `head`: an array of the same kind that it starts with. */
export function arrayBytes(array: RangeValue, shared = false, head?: RangeValue): number {
  if (array.bytes === undefined) {
    const { values } = array;
    let bytes = head?.bytes ?? 100;
    for (let i = head?.bytes === undefined ? 0 : head.values.length; i < values.length; i++) bytes += valueBytes(values[i], shared);
    array.bytes = bytes;
  }
  return array.bytes;
}

/** What the result of a formula takes: spilled values, arrays in a cell, long texts. */
export function resultBytes({ value, full }: { value?: unknown; full?: RangeValue }): number {
  const bytesOf = (v: unknown, each: number): number => {
    if (typeof v === 'string') return each + flatLength(v);
    return v instanceof RangeValue ? v.values.reduce<number>((sum, item) => sum + bytesOf(item, KEPT_VALUE), each) : each;
  };
  return full ? full.values.reduce<number>((sum, v) => sum + bytesOf(v, SPILLED_VALUE), 0) : bytesOf(value, 0);
}
