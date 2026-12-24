/**
 * Reads zip archives, as far as `.xlsx` files need them: by the central
 * directory (so data descriptors and junk between entries don't matter), an
 * entry only when it is asked for, every bound checked against what really
 * comes out, never against what a header claims.
 */
import { type ZipOptions, CENTRAL, END, LOCAL, U32, crc32, pump } from '../zip.js';
import { XlsxError, damaged, tooLarge } from '../errors.js';
import { type BytesTransform, decodeText, deflateRawStream } from '../platform.js';
import type { Pace } from '../pace.js';
import { inflatePieces } from './inflate.js';

export interface ZipLimits {
  /** Files in the archive */
  entries: number;
  /** Bytes of everything that is unpacked */
  unpackedBytes: number;
  /** How many times larger than packed an entry may become, once it is over a megabyte */
  ratio: number;
}
const END64 = 0x06064b50;
const END64_LOCATOR = 0x07064b50;
const RATIO_FROM = 1 << 20;
const CHUNK = 1 << 20;
/** What a piece of `inflatePieces()` is worth */
const PIECE_WORK = 1 << 14;

interface Entry {
  name: string;
  method: number;
  encrypted: boolean;
  crc: number;
  packed: number;
  unpacked: number;
  offset: number;
}

export class ZipReader {
  private readonly _entries = new Map<string, Entry>();
  private readonly _view: DataView;
  private _total = 0;

  constructor(
    private readonly _bytes: Uint8Array,
    private readonly _limits: ZipLimits,
    private readonly _options: ZipOptions = {}
  ) {
    this._view = new DataView(_bytes.buffer, _bytes.byteOffset, _bytes.byteLength);
    this._readDirectory();
  }

  /** The names of the files in the archive, in its order. */
  get names(): string[] {
    return [...this._entries.values()].map((e) => e.name);
  }

  /** Whether there is a file of that name; names of parts don't differ by case. */
  has(name: string): boolean {
    return this._entries.has(name.toLowerCase());
  }

  private _readDirectory(): void {
    const { _view: view, _bytes: bytes } = this;
    let end = -1;
    // Bound: a comment of 64 kB
    for (let at = bytes.length - 22; at >= 0 && at >= bytes.length - 22 - 0xffff; at--) {
      if (view.getUint32(at, true) === END) {
        end = at;
        break;
      }
    }
    if (end < 0) {
      const zip = bytes.length >= 4 && view.getUint32(0, true) === LOCAL;
      throw zip ? damaged('it is cut off') : new XlsxError('not-a-zip', 'The file is not a zip archive');
    }
    let count = view.getUint16(end + 10, true);
    let offset = view.getUint32(end + 16, true);
    if (end >= 20 && view.getUint32(end - 20, true) === END64_LOCATOR) {
      const at = this._big(end - 20 + 8);
      if (at + 56 > bytes.length || view.getUint32(at, true) !== END64) throw damaged('its directory is not where it should be');
      count = this._big(at + 32);
      offset = this._big(at + 48);
    }
    if (count > this._limits.entries) throw tooLarge(`${count} files in it`, { name: 'entries', most: this._limits.entries });
    let at = offset;
    // Bound: `entries`
    for (let i = 0; i < count; i++) {
      if (at + 46 > bytes.length || view.getUint32(at, true) !== CENTRAL) throw damaged('its directory is not valid');
      const flags = view.getUint16(at + 8, true);
      const nameLength = view.getUint16(at + 28, true);
      const extraLength = view.getUint16(at + 30, true);
      const next = at + 46 + nameLength + extraLength + view.getUint16(at + 32, true);
      if (next > bytes.length) throw damaged('its directory is not valid');
      const entry: Entry = {
        name: decodeText(bytes.subarray(at + 46, at + 46 + nameLength)).replace(/\\/g, () => '/').replace(/^\/+/, ''),
        method: view.getUint16(at + 10, true),
        encrypted: (flags & 1) !== 0,
        crc: view.getUint32(at + 16, true),
        packed: view.getUint32(at + 20, true),
        unpacked: view.getUint32(at + 24, true),
        offset: view.getUint32(at + 42, true),
      };
      this._readExtra(entry, at + 46 + nameLength, extraLength);
      at = next;
      if (entry.name.endsWith('/')) continue;
      const key = entry.name.toLowerCase();
      if (this._entries.has(key)) throw damaged(`it has "${entry.name}" twice`);
      this._entries.set(key, entry);
    }
  }

  /** Sizes and offset that don't fit 32 bits are in the zip64 field, only those, in this order. */
  private _readExtra(entry: Entry, start: number, length: number): void {
    const end = start + length;
    // Bound: 64 kB
    for (let at = start; at + 4 <= end; ) {
      const id = this._view.getUint16(at, true);
      const size = this._view.getUint16(at + 2, true);
      if (id === 1) {
        let field = at + 4;
        const stop = Math.min(end, field + size);
        for (const key of ['unpacked', 'packed', 'offset'] as const) {
          if (entry[key] !== U32) continue;
          if (field + 8 > stop) throw damaged('its directory is not valid');
          entry[key] = this._big(field);
          field += 8;
        }
        return;
      }
      at += 4 + size;
    }
  }

  private _big(at: number): number {
    const value = this._view.getUint32(at, true) + this._view.getUint32(at + 4, true) * 0x100000000;
    if (!Number.isSafeInteger(value)) throw damaged('its directory is not valid');
    return value;
  }

  /** The bytes of a file, or null when there is none of that name. */
  async read(name: string, pace?: Pace): Promise<Uint8Array | null> {
    const entry = this._entries.get(name.toLowerCase());
    if (!entry) return null;
    if (entry.encrypted) throw new XlsxError('encrypted', 'The file is encrypted');
    const { offset } = entry;
    if (offset + 30 > this._bytes.length || this._view.getUint32(offset, true) !== LOCAL) throw damaged(`"${entry.name}" is not where it should be`);
    const start = offset + 30 + this._view.getUint16(offset + 26, true) + this._view.getUint16(offset + 28, true);
    if (start + entry.packed > this._bytes.length) throw damaged(`"${entry.name}" is cut off`);
    const packed = this._bytes.subarray(start, start + entry.packed);
    const onSize = (size: number): void => {
      pace?.check();
      if (this._total + size > this._limits.unpackedBytes) throw tooLarge(`more than ${this._limits.unpackedBytes} bytes when unpacked`, { name: 'unpackedBytes', most: this._limits.unpackedBytes });
      if (size > RATIO_FROM && size > entry.packed * this._limits.ratio) throw tooLarge(`"${entry.name}" becomes more than ${this._limits.ratio} times larger`);
    };
    let bytes: Uint8Array;
    if (entry.method === 0) {
      onSize(packed.length);
      bytes = packed;
    } else if (entry.method === 8) {
      const stream = this._options.native === false ? null : deflateRawStream('decompress');
      const native = stream && (() => inflateNative(stream, packed, onSize));
      bytes = await (native ? (pace?.wait(native) ?? native()) : inflate(packed, onSize, pace));
    } else throw damaged(`"${entry.name}" is packed in a way .xlsx files don't use`);
    if (bytes.length !== entry.unpacked || (await checksum(bytes, pace)) !== entry.crc) throw damaged(`"${entry.name}" is not what was written`);
    this._total += bytes.length;
    return bytes;
  }
}

/** The CRC-32 of a file, which may be a large one. */
async function checksum(bytes: Uint8Array, pace?: Pace): Promise<number> {
  let crc = 0;
  for (let at = 0; at < bytes.length; at += CHUNK) {
    crc = crc32(bytes.subarray(at, at + CHUNK), crc);
    if (pace?.step(CHUNK >> 6)) await pace.pause();
  }
  return crc;
}

async function inflate(packed: Uint8Array, onSize: (size: number) => void, pace?: Pace): Promise<Uint8Array> {
  const pieces = inflatePieces(packed, onSize);
  for (;;) {
    const { done, value } = pieces.next();
    if (done) return value;
    if (pace?.step(PIECE_WORK)) await pace.pause();
  }
}

async function inflateNative(stream: BytesTransform, packed: Uint8Array, onSize: (size: number) => void): Promise<Uint8Array> {
  try {
    return await pump(stream, packed, onSize);
  } catch (e) {
    throw e instanceof XlsxError ? e : damaged('its compressed data is not valid');
  }
}
