/**
 * Zip archives, as far as `.xlsx` files need them. Reading goes by the
 * central directory (so data descriptors and junk between entries don't
 * matter), unpacks an entry only when it is asked for, and checks every
 * bound against what really comes out, never against what a header claims.
 */
import { XlsxError, damaged, tooLarge } from './errors.js';
import { crc32, inflateRaw } from './inflate.js';
import { type BytesTransform, decodeText, deflateRawStream, encodeUtf8 } from './platform.js';

export interface ZipLimits {
  /** Files in the archive */
  entries: number;
  /** Bytes of everything that is unpacked */
  unpackedBytes: number;
  /** How many times larger than packed an entry may become, once it is over a megabyte */
  ratio: number;
}

const LOCAL = 0x04034b50;
const CENTRAL = 0x02014b50;
const END = 0x06054b50;
const END64 = 0x06064b50;
const END64_LOCATOR = 0x07064b50;
const U32 = 0xffffffff;
const RATIO_FROM = 1 << 20;

interface Entry {
  name: string;
  method: number;
  encrypted: boolean;
  crc: number;
  packed: number;
  unpacked: number;
  offset: number;
}

/** Turns off the native streams, for tests of what runtimes without them do. */
export interface ZipOptions {
  native?: boolean;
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
    if (count > this._limits.entries) throw tooLarge(`${count} files in it`);
    let at = offset;
    for (let i = 0; i < count; i++) {
      if (at + 46 > bytes.length || view.getUint32(at, true) !== CENTRAL) throw damaged('its directory is not valid');
      const flags = view.getUint16(at + 8, true);
      const nameLength = view.getUint16(at + 28, true);
      const extraLength = view.getUint16(at + 30, true);
      const next = at + 46 + nameLength + extraLength + view.getUint16(at + 32, true);
      if (next > bytes.length) throw damaged('its directory is not valid');
      const entry: Entry = {
        name: decodeText(bytes.subarray(at + 46, at + 46 + nameLength)).replace(/\\/g, '/').replace(/^\/+/, ''),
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
  async read(name: string): Promise<Uint8Array | null> {
    const entry = this._entries.get(name.toLowerCase());
    if (!entry) return null;
    if (entry.encrypted) throw new XlsxError('encrypted', 'The file is encrypted');
    const { offset } = entry;
    if (offset + 30 > this._bytes.length || this._view.getUint32(offset, true) !== LOCAL) throw damaged(`"${entry.name}" is not where it should be`);
    const start = offset + 30 + this._view.getUint16(offset + 26, true) + this._view.getUint16(offset + 28, true);
    if (start + entry.packed > this._bytes.length) throw damaged(`"${entry.name}" is cut off`);
    const packed = this._bytes.subarray(start, start + entry.packed);
    const onSize = (size: number): void => {
      if (this._total + size > this._limits.unpackedBytes) throw tooLarge(`more than ${this._limits.unpackedBytes} bytes when unpacked`);
      if (size > RATIO_FROM && size > entry.packed * this._limits.ratio) throw tooLarge(`"${entry.name}" becomes more than ${this._limits.ratio} times larger`);
    };
    let bytes: Uint8Array;
    if (entry.method === 0) {
      onSize(packed.length);
      bytes = packed;
    } else if (entry.method === 8) {
      const stream = this._options.native === false ? null : deflateRawStream('decompress');
      bytes = stream ? await inflateNative(stream, packed, onSize) : inflateRaw(packed, onSize);
    } else throw damaged(`"${entry.name}" is packed in a way .xlsx files don't use`);
    if (bytes.length !== entry.unpacked || crc32(bytes) !== entry.crc) throw damaged(`"${entry.name}" is not what was written`);
    this._total += bytes.length;
    return bytes;
  }
}

function join(chunks: Uint8Array[], size: number): Uint8Array {
  if (chunks.length === 1) return chunks[0];
  const out = new Uint8Array(size);
  let at = 0;
  for (const chunk of chunks) {
    out.set(chunk, at);
    at += chunk.length;
  }
  return out;
}

/** Send bytes through a stream and collect what comes out; `onSize` may throw to stop. */
async function pump(stream: BytesTransform, input: Uint8Array, onSize: (size: number) => void): Promise<Uint8Array> {
  const writer = stream.writable.getWriter();
  const reader = stream.readable.getReader();
  // What goes wrong in writing also ends reading, which reports it
  const written = writer.write(input).then(() => writer.close()).catch(() => undefined);
  const chunks: Uint8Array[] = [];
  let size = 0;
  try {
    for (;;) {
      const { done, value } = await reader.read();
      if (done) break;
      size += value!.length;
      onSize(size);
      chunks.push(value!);
    }
  } catch (e) {
    void reader.cancel(e).catch(() => undefined);
    throw e;
  }
  await written;
  return join(chunks, size);
}

async function inflateNative(stream: BytesTransform, packed: Uint8Array, onSize: (size: number) => void): Promise<Uint8Array> {
  try {
    return await pump(stream, packed, onSize);
  } catch (e) {
    throw e instanceof XlsxError ? e : damaged('its compressed data is not valid');
  }
}

/** Files to pack: always the same bytes for the same content. */
export class ZipWriter {
  private readonly _files: Array<{ local: Uint8Array; data: Uint8Array; central: Uint8Array }> = [];

  constructor(private readonly _options: ZipOptions = {}) {}

  /** @param first - Put it before the files that are there: what tells kinds of archives apart looks at the first one */
  async add(name: string, content: Uint8Array, first = false): Promise<void> {
    const stream = this._options.native === false ? null : deflateRawStream('compress');
    let data = content;
    let method = 0;
    if (stream && content.length > 0) {
      const packed = await pump(stream, content, () => undefined);
      if (packed.length < content.length) {
        data = packed;
        method = 8;
      }
    }
    const path = encodeUtf8(name);
    const crc = crc32(content);
    // From the version needed on, the two headers have the same fields
    const header = (signature: number, length: number, at: number): Uint8Array => {
      const bytes = new Uint8Array(length + path.length);
      const view = new DataView(bytes.buffer);
      view.setUint32(0, signature, true);
      view.setUint16(at, 20, true);
      view.setUint16(at + 2, 0x800, true); // the name is UTF-8
      view.setUint16(at + 4, method, true);
      view.setUint32(at + 6, 0x00210000, true); // 1980-01-01 00:00
      view.setUint32(at + 10, crc, true);
      view.setUint32(at + 14, data.length, true);
      view.setUint32(at + 18, content.length, true);
      view.setUint16(at + 22, path.length, true);
      bytes.set(path, length);
      return bytes;
    };
    const central = header(CENTRAL, 46, 6);
    central[4] = 20;
    this._files[first ? 'unshift' : 'push']({ local: header(LOCAL, 30, 4), data, central });
  }

  finish(): Uint8Array {
    const parts: Uint8Array[] = [];
    let offset = 0;
    for (const { local, data, central } of this._files) {
      new DataView(central.buffer).setUint32(42, offset, true);
      parts.push(local, data);
      offset += local.length + data.length;
    }
    let directory = 0;
    for (const { central } of this._files) {
      parts.push(central);
      directory += central.length;
    }
    if (offset + directory > U32 || this._files.length > 0xffff) throw tooLarge('more than a zip archive can hold');
    const end = new Uint8Array(22);
    const view = new DataView(end.buffer);
    view.setUint32(0, END, true);
    view.setUint16(8, this._files.length, true);
    view.setUint16(10, this._files.length, true);
    view.setUint32(12, directory, true);
    view.setUint32(16, offset, true);
    parts.push(end);
    return join(parts, offset + directory + end.length);
  }
}
