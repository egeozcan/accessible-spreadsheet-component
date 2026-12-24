/** Writes zip archives. */
import { type FileBytes, type ZipOptions, CENTRAL, END, LOCAL, U32, crc32, join, pump } from '../zip.js';
import { deflateRawStream, encodeUtf8 } from '../platform.js';
import { tooLarge } from '../errors.js';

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

  finish(): FileBytes {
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
    // Joined from several parts, so in a buffer of its own
    return join(parts, offset + directory + end.length) as FileBytes;
  }
}
