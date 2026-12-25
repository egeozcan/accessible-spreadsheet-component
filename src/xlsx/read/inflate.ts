/**
 * Inflate (RFC 1951), for runtimes that can't stream raw deflate. Decoding
 * is by canonical code lengths, one bit at a time over a small table: short
 * rather than fast, and it never reads or writes out of bounds.
 */
import { damaged } from '../errors.js';

const LENGTH_BASE = [3, 4, 5, 6, 7, 8, 9, 10, 11, 13, 15, 17, 19, 23, 27, 31, 35, 43, 51, 59, 67, 83, 99, 115, 131, 163, 195, 227, 258];
const LENGTH_EXTRA = [0, 0, 0, 0, 0, 0, 0, 0, 1, 1, 1, 1, 2, 2, 2, 2, 3, 3, 3, 3, 4, 4, 4, 4, 5, 5, 5, 5, 0];
const DISTANCE_BASE = [1, 2, 3, 4, 5, 7, 9, 13, 17, 25, 33, 49, 65, 97, 129, 193, 257, 385, 513, 769, 1025, 1537, 2049, 3073, 4097, 6145, 8193, 12289, 16385, 24577];
const LENGTHS_ORDER = [16, 17, 18, 0, 8, 7, 9, 6, 10, 5, 11, 4, 12, 3, 13, 2, 14, 1, 15];
const MAX_BITS = 15;

interface Code {
  /** How many codes there are of each length */
  counts: Uint16Array;
  symbols: Uint16Array;
}

function makeCode(lengths: ArrayLike<number>): Code {
  const counts = new Uint16Array(MAX_BITS + 1);
  // Bound, here and below: a code has at most 320 symbols, of 15 bits
  for (let i = 0; i < lengths.length; i++) counts[lengths[i]]++;
  let left = 1;
  for (let bits = 1; bits <= MAX_BITS; bits++) {
    left = left * 2 - counts[bits];
    if (left < 0) throw damaged('its compressed data is not valid');
  }
  const offsets = new Uint16Array(MAX_BITS + 2);
  for (let bits = 1; bits <= MAX_BITS; bits++) offsets[bits + 1] = offsets[bits] + counts[bits];
  const symbols = new Uint16Array(lengths.length);
  for (let i = 0; i < lengths.length; i++) if (lengths[i] !== 0) symbols[offsets[lengths[i]]++] = i;
  counts[0] = 0;
  return { counts, symbols };
}

let fixed: { literals: Code; distances: Code } | null = null;

function fixedCodes(): { literals: Code; distances: Code } {
  if (!fixed) {
    const lengths = Array.from({ length: 288 }, (_, i) => (i < 144 ? 8 : i < 256 ? 9 : i < 280 ? 7 : 8));
    fixed = { literals: makeCode(lengths), distances: makeCode(new Array<number>(30).fill(5)) };
  }
  return fixed;
}

/** Symbols and blocks between two pauses */
const PIECE = 1 << 16;

/**
 * Inflate raw deflate data.
 *
 * @param onSize - Called before the output grows beyond each size; throws to stop
 */
export function inflateRaw(input: Uint8Array, onSize: (size: number) => void): Uint8Array {
  const pieces = inflatePieces(input, onSize);
  // Bound: the size unpacked, which `onSize` limits
  for (;;) {
    const { done, value } = pieces.next();
    if (done) return value;
  }
}

/** The same in pieces: its work is about `PIECE` steps for each time it yields. */
export function* inflatePieces(input: Uint8Array, onSize: (size: number) => void): Generator<void, Uint8Array> {
  let done = 0;
  let out = new Uint8Array(Math.max(1024, Math.min(input.length * 4, 1 << 24)));
  let size = 0;
  let at = 0;
  let hold = 0;
  let held = 0;

  const bits = (count: number): number => {
    // Bound: two bytes
    while (held < count) {
      if (at >= input.length) throw damaged('its compressed data ends early');
      hold |= input[at++] << held;
      held += 8;
    }
    const value = hold & ((1 << count) - 1);
    hold >>>= count;
    held -= count;
    return value;
  };
  const symbol = ({ counts, symbols }: Code): number => {
    let code = 0;
    let first = 0;
    let index = 0;
    // Bound: MAX_BITS
    for (let length = 1; length <= MAX_BITS; length++) {
      code |= bits(1);
      const count = counts[length];
      if (code - count < first) return symbols[index + (code - first)];
      index += count;
      first = (first + count) << 1;
      code <<= 1;
    }
    throw damaged('its compressed data is not valid');
  };
  const reserve = (count: number): void => {
    const needed = size + count;
    onSize(needed);
    if (needed <= out.length) return;
    const larger = new Uint8Array(Math.max(needed, out.length * 2));
    larger.set(out.subarray(0, size));
    out = larger;
  };
  const block = function* (literals: Code, distances: Code): Generator<void> {
    // Bound: PIECE, then it yields
    for (;;) {
      if (++done % PIECE === 0) yield;
      const s = symbol(literals);
      if (s === 256) return;
      if (s < 256) {
        reserve(1);
        out[size++] = s;
        continue;
      }
      if (s > 285) throw damaged('its compressed data is not valid');
      const length = LENGTH_BASE[s - 257] + bits(LENGTH_EXTRA[s - 257]);
      const d = symbol(distances);
      if (d > 29) throw damaged('its compressed data is not valid');
      const distance = DISTANCE_BASE[d] + bits(d < 2 ? 0 : (d >> 1) - 1);
      if (distance > size) throw damaged('its compressed data is not valid');
      reserve(length);
      for (let i = 0; i < length; i++, size++) out[size] = out[size - distance];
    }
  };

  // Bound: PIECE, then it yields
  for (let last = 0; !last; ) {
    if (++done % PIECE === 0) yield;
    last = bits(1);
    const type = bits(2);
    if (type === 0) {
      hold = 0;
      held = 0;
      if (at + 4 > input.length) throw damaged('its compressed data ends early');
      const length = input[at] | (input[at + 1] << 8);
      const check = input[at + 2] | (input[at + 3] << 8);
      at += 4;
      if (length !== (~check & 0xffff) || at + length > input.length) throw damaged('its compressed data is not valid');
      reserve(length);
      out.set(input.subarray(at, at + length), size);
      size += length;
      at += length;
    } else if (type === 1) {
      const { literals, distances } = fixedCodes();
      yield* block(literals, distances);
    } else if (type === 2) {
      const literalCount = bits(5) + 257;
      const distanceCount = bits(5) + 1;
      const lengthCount = bits(4) + 4;
      const order = new Uint8Array(19);
      for (let i = 0; i < lengthCount; i++) order[LENGTHS_ORDER[i]] = bits(3);
      const lengthCode = makeCode(order);
      const lengths = new Uint8Array(literalCount + distanceCount);
      for (let i = 0; i < lengths.length; ) {
        const s = symbol(lengthCode);
        if (s < 16) {
          lengths[i++] = s;
          continue;
        }
        if (s === 16 && i === 0) throw damaged('its compressed data is not valid');
        const value = s === 16 ? lengths[i - 1] : 0;
        const count = s === 16 ? 3 + bits(2) : s === 17 ? 3 + bits(3) : 11 + bits(7);
        if (i + count > lengths.length) throw damaged('its compressed data is not valid');
        lengths.fill(value, i, i + count);
        i += count;
      }
      yield* block(makeCode(lengths.subarray(0, literalCount)), makeCode(lengths.subarray(literalCount)));
    } else throw damaged('its compressed data is not valid');
  }
  return out.slice(0, size);
}
