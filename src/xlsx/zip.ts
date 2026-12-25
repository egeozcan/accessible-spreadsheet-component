/** What reading and writing zip archives share: the marks of their records, CRC-32, and streams that pack and unpack. */
import type { BytesTransform } from './platform.js';

/** Bytes that `new Blob([bytes])` takes in every version of TypeScript: not in shared memory. */
export type FileBytes = Uint8Array & { readonly buffer: ArrayBuffer };

let crcTable: Uint32Array | null = null;

/** The CRC-32 of some bytes; pass the last result to go on. */
export function crc32(bytes: Uint8Array, crc = 0): number {
  if (!crcTable) {
    crcTable = new Uint32Array(256);
    for (let i = 0; i < 256; i++) {
      let c = i;
      for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
      crcTable[i] = c >>> 0;
    }
  }
  let c = ~crc;
  for (let i = 0; i < bytes.length; i++) c = crcTable[(c ^ bytes[i]) & 255] ^ (c >>> 8);
  return ~c >>> 0;
}

export const LOCAL = 0x04034b50;
export const CENTRAL = 0x02014b50;
export const END = 0x06054b50;
export const U32 = 0xffffffff;

/** Turns off the native streams, for tests of what runtimes without them do. */
export interface ZipOptions {
  native?: boolean;
}

export function join(chunks: Uint8Array[], size: number): Uint8Array {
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
export async function pump(stream: BytesTransform, input: Uint8Array, onSize: (size: number) => void): Promise<Uint8Array> {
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
