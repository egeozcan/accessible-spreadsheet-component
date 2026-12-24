/** Writes zip archives. */
import { type FileBytes, type ZipOptions, CENTRAL, END, LOCAL, U32, crc32, join } from '../zip.js';
import { type BytesTransform, deflateRawStream, encodeUtf8 } from '../platform.js';
import { tooLarge } from '../errors.js';

type Wait = <T>(others: () => Promise<T>) => Promise<T>;

/** Files to pack: always the same bytes for the same content. */
export class ZipWriter {
  private readonly _files: Array<{ local: Uint8Array; data: readonly Uint8Array[]; central: Uint8Array }> = [];

  /**
   * @param _onKept - Told how many bytes are kept, whenever there are more
   * @param _wait - Waits for the runtime to pack something (`Pace.wait()`)
   */
  constructor(
    private readonly _options: ZipOptions = {},
    private readonly _onKept: (bytes: number) => void = () => undefined,
    private readonly _wait: Wait = (others) => others()
  ) {}

  /**
   * @param content - In pieces when it is large: only what is packed is kept
   * @param first - Put it before the files that are there: what tells kinds of archives apart looks at the first one
   */
  async add(name: string, content: Uint8Array | AsyncIterable<Uint8Array>, first = false): Promise<void> {
    let size = 0;
    let crc = 0;
    async function* counted(): AsyncGenerator<Uint8Array> {
      // Bound: the pieces, which whoever makes them counts
      for await (const piece of content instanceof Uint8Array ? [content] : content) {
        if (piece.length === 0) continue;
        size += piece.length;
        crc = crc32(piece, crc);
        yield piece;
      }
    }
    const stream = this._options.native === false ? null : deflateRawStream('compress');
    const data: Uint8Array[] = [];
    let packed = 0;
    const keep = (bytes: Uint8Array): void => {
      this._onKept(bytes.length);
      data.push(bytes);
      packed += bytes.length;
    };
    if (stream) await pack(stream, counted(), keep, this._wait);
    else {
      // Bound: as above
      for await (const piece of counted()) keep(piece);
    }
    const method = stream ? 8 : 0;
    const path = encodeUtf8(name);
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
      view.setUint32(at + 14, packed, true);
      view.setUint32(at + 18, size, true);
      view.setUint16(at + 22, path.length, true);
      bytes.set(path, length);
      return bytes;
    };
    if (Math.max(size, packed) > U32) throw tooLarge('more than a zip archive can hold');
    const central = header(CENTRAL, 46, 6);
    central[4] = 20;
    this._files[first ? 'unshift' : 'push']({ local: header(LOCAL, 30, 4), data, central });
  }

  finish(): FileBytes {
    const parts: Uint8Array[] = [];
    let offset = 0;
    // Bound, here and below: once over the files, and what they are packed to
    for (const { local, data, central } of this._files) {
      new DataView(central.buffer).setUint32(42, offset, true);
      parts.push(local);
      offset += local.length;
      for (const bytes of data) {
        parts.push(bytes);
        offset += bytes.length;
      }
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
    // Joined from several parts, so in a buffer of its own
    return join(parts, offset + directory + end.length) as FileBytes;
  }
}

/** Send pieces through a stream as they are made, and give on what comes out. */
async function pack(stream: BytesTransform, pieces: AsyncIterable<Uint8Array>, keep: (bytes: Uint8Array) => void, wait: Wait): Promise<void> {
  const writer = stream.writable.getWriter();
  const reader = stream.readable.getReader();
  const read = async (): Promise<void> => {
    // Bound: what is written into the other end
    for (;;) {
      const { done, value } = await reader.read();
      if (done) return;
      keep(value!);
    }
  };
  const write = async (): Promise<void> => {
    // Bound: the pieces, which whoever makes them counts
    for await (const piece of pieces) await wait(() => writer.write(piece));
    await wait(() => writer.close());
  };
  try {
    await Promise.all([read(), write()]);
  } catch (e) {
    // The other end may wait for this one
    void writer.abort(e).catch(() => undefined);
    void reader.cancel(e).catch(() => undefined);
    throw e;
  }
}
