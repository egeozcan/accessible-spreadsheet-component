// @vitest-environment node
import * as fc from 'fast-check';
import { describe, expect, it } from 'vitest';
import { XlsxError } from '../errors.js';
import { inflateRaw } from '../read/inflate.js';
import { encodeUtf8 } from '../platform.js';
import { ZipReader } from '../read/zip.js';
import { ZipWriter } from '../write/zip.js';
import { crc32 } from '../zip.js';

// There are no types of Node here; which strategy packs with fixed codes, only zlib can be told
const ZLIB = 'node:zlib';
const { deflateRawSync } = (await import(/* @vite-ignore */ ZLIB)) as {
  deflateRawSync(bytes: Uint8Array, options?: { level?: number; strategy?: number }): Uint8Array;
};

const LIMITS = { entries: 100, unpackedBytes: 1 << 26, ratio: 400 };
const concat = (...parts: Uint8Array[]) => Uint8Array.from(parts.flatMap((p) => [...p]));
/** Bytes with 16 and 32 bit numbers (`[offset, bits, value]`) in them. */
const record = (length: number, fields: Array<[number, 16 | 32, number]>): Uint8Array => {
  const bytes = new Uint8Array(length);
  const view = new DataView(bytes.buffer);
  for (const [at, bits, value] of fields) {
    if (bits === 16) view.setUint16(at, value, true);
    else view.setUint32(at, value, true);
  }
  return bytes;
};
const TEXT = encodeUtf8('Ann, Bob and Cem. '.repeat(200));

async function zip(files: Record<string, Uint8Array>, native = true): Promise<Uint8Array> {
  const writer = new ZipWriter({ native });
  for (const [name, content] of Object.entries(files)) await writer.add(name, content);
  return writer.finish();
}

const codeOf = async (run: () => unknown): Promise<string> => {
  try {
    await run();
  } catch (e) {
    if (e instanceof XlsxError) return e.code;
    throw e;
  }
  return 'none';
};

describe('inflate', () => {
  it('unpacks what zlib packed, at every level and in every kind of block', () => {
    fc.assert(
      fc.property(fc.uint8Array({ maxLength: 3000 }), fc.integer({ min: 1, max: 40 }), fc.constantFrom(0, 1, 6, 9), fc.constantFrom(0, 4), (bytes, times, level, strategy) => {
        const input = new Uint8Array(bytes.length * times).map((_, i) => bytes[i % bytes.length]);
        const packed = deflateRawSync(input, { level, strategy });
        const out = inflateRaw(packed, () => undefined);
        expect(out.length === input.length && out.every((b, i) => b === input[i])).toBe(true);
      }),
      { numRuns: 100 }
    );
  });

  it('refuses anything that is not valid, without reading or writing out of bounds', () => {
    fc.assert(
      fc.property(fc.uint8Array({ maxLength: 300 }), (bytes) => {
        try {
          inflateRaw(bytes, (size) => {
            if (size > 1 << 20) throw new XlsxError('too-large', '');
          });
        } catch (e) {
          expect(e).toBeInstanceOf(XlsxError);
        }
      }),
      { numRuns: 500 }
    );
  });

  it('computes the CRC-32', () => {
    expect(crc32(encodeUtf8('123456789'))).toBe(0xcbf43926);
    expect(crc32(encodeUtf8('6789'), crc32(encodeUtf8('12345')))).toBe(0xcbf43926);
  });
});

describe('zip archives', () => {
  const files = { 'a.xml': TEXT, 'xl/ş.xml': encodeUtf8('x'), 'empty.xml': new Uint8Array() };

  it.each([
    [true, true],
    [true, false],
    [false, true],
    [false, false],
  ])('reads what it wrote (native streams writing: %s, reading: %s)', async (writing, reading) => {
    const bytes = await zip(files, writing);
    expect(bytes.length < TEXT.length).toBe(writing);
    const reader = new ZipReader(bytes, LIMITS, { native: reading });
    expect(reader.names).toEqual(Object.keys(files));
    for (const [name, content] of Object.entries(files)) expect(await reader.read(name)).toEqual(content);
    expect(await reader.read('A.XML')).toEqual(TEXT);
    expect(await reader.read('b.xml')).toBeNull();
  });

  it('writes the same bytes every time', async () => {
    expect(await zip(files)).toEqual(await zip(files));
  });

  it('goes by the central directory: data descriptors, junk in front and a comment don\'t matter', async () => {
    const packed = deflateRawSync(TEXT);
    const name = encodeUtf8('a.xml');
    // Bit 3 of the flags: the sizes follow the data
    const local = record(30, [[0, 32, 0x04034b50], [6, 16, 8], [8, 16, 8], [26, 16, name.length]]);
    const central = record(46, [[0, 32, 0x02014b50], [8, 16, 8], [10, 16, 8], [16, 32, crc32(TEXT)], [20, 32, packed.length], [24, 32, TEXT.length], [28, 16, name.length], [42, 32, 7]]);
    const start = 7 + 30 + name.length + packed.length + 16;
    const end = record(22, [[0, 32, 0x06054b50], [10, 16, 1], [16, 32, start], [20, 16, 3]]);
    const bytes = concat(new Uint8Array(7).fill(1), local, name, packed, new Uint8Array(16).fill(9), central, name, end, encodeUtf8('abc'));
    expect(await new ZipReader(bytes, LIMITS).read('a.xml')).toEqual(TEXT);
  });

  it('reads zip64 directories', async () => {
    const plain = await zip({ 'a.xml': TEXT });
    const end = plain.length - 22;
    const directory = new DataView(plain.buffer).getUint32(end + 16, true);
    // The offset of the entry moves into a zip64 field, that of the directory into a zip64 end
    const central = plain.slice(directory, end);
    new DataView(central.buffer).setUint32(42, 0xffffffff, true);
    new DataView(central.buffer).setUint16(30, 12, true);
    const field = record(12, [[0, 16, 1], [2, 16, 8]]);
    const end64 = record(56, [[0, 32, 0x06064b50], [32, 32, 1], [48, 32, directory]]);
    const locator = record(20, [[0, 32, 0x07064b50], [8, 32, directory + central.length + 12]]);
    const last = record(22, [[0, 32, 0x06054b50], [10, 16, 0xffff], [16, 32, 0xffffffff]]);
    const bytes = concat(plain.slice(0, directory), central, field, end64, locator, last);
    expect(await new ZipReader(bytes, LIMITS).read('a.xml')).toEqual(TEXT);
  });

  it('says what is wrong', async () => {
    const bytes = await zip({ 'a.xml': TEXT });
    expect(await codeOf(() => new ZipReader(new Uint8Array(), LIMITS))).toBe('not-a-zip');
    expect(await codeOf(() => new ZipReader(encodeUtf8('Name;Age\nAnn;30'), LIMITS))).toBe('not-a-zip');
    expect(await codeOf(() => new ZipReader(bytes.slice(0, bytes.length - 30), LIMITS))).toBe('damaged');
    expect(await codeOf(() => new ZipReader(bytes, { ...LIMITS, entries: 0 }))).toBe('too-large');
    const locked = bytes.slice();
    locked[new DataView(bytes.buffer).getUint32(bytes.length - 6, true) + 8] |= 1;
    expect(await codeOf(() => new ZipReader(locked, LIMITS).read('a.xml'))).toBe('encrypted');
  });

  it.each([true, false])('stops a bomb by what comes out, whatever its header says (native: %s)', async (native) => {
    const bomb = await zip({ 'a.xml': new Uint8Array(1 << 25) });
    const view = new DataView(bomb.buffer);
    view.setUint32(view.getUint32(bomb.length - 6, true) + 24, 10, true);
    expect(await codeOf(() => new ZipReader(bomb, LIMITS, { native }).read('a.xml'))).toBe('too-large');
    const many = await zip({ 'a.xml': new Uint8Array(900_000), 'b.xml': new Uint8Array(900_000) });
    const reader = new ZipReader(many, { ...LIMITS, unpackedBytes: 1_000_000 }, { native });
    await reader.read('a.xml');
    expect(await codeOf(() => reader.read('b.xml'))).toBe('too-large');
  });

  it.each([true, false])('gives an XlsxError, and nothing else, for changed bytes (native: %s)', async (native) => {
    const bytes = await zip(files);
    await fc.assert(
      fc.asyncProperty(fc.nat(bytes.length - 1), fc.integer({ min: 1, max: 255 }), fc.boolean(), async (at, flip, cut) => {
        const bad = cut ? bytes.slice(0, at) : bytes.map((b, i) => (i === at ? b ^ flip : b));
        const code = await codeOf(async () => {
          const reader = new ZipReader(bad, LIMITS, { native });
          for (const name of reader.names) await reader.read(name);
        });
        if (cut) expect(code).not.toBe('none');
      }),
      { numRuns: 300 }
    );
  });
});
