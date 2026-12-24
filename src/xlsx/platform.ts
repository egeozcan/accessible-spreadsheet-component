/**
 * What the converter uses of the platform: only what browsers, workers and
 * Node all have. Declared here, so that `tsconfig.xlsx.json` can compile it
 * without the DOM library and the published types need neither that nor
 * `@types/node`.
 */

/** A file or other source of bytes: `File`, `Blob`, a `Response`. */
export interface BlobLike {
  arrayBuffer(): Promise<ArrayBuffer>;
}

/** An `AbortSignal`. */
export interface AbortSignalLike {
  readonly aborted: boolean;
  readonly reason?: unknown;
}

/** A Web Streams pair such as `DecompressionStream`. */
export interface BytesTransform {
  readonly writable: {
    getWriter(): { write(chunk: Uint8Array): Promise<void>; close(): Promise<void>; abort(reason?: unknown): Promise<void> };
  };
  readonly readable: {
    getReader(): { read(): Promise<{ done: boolean; value?: Uint8Array }>; cancel(reason?: unknown): Promise<void> };
  };
}

type TransformConstructor = new (format: string) => BytesTransform;

interface Platform {
  TextDecoder: new (label?: string) => { decode(bytes: Uint8Array): string };
  TextEncoder: new () => { encode(text: string): Uint8Array };
  setTimeout(run: () => void, ms: number): unknown;
  CompressionStream?: TransformConstructor;
  DecompressionStream?: TransformConstructor;
}

const platform = globalThis as unknown as Platform;

export function encodeUtf8(text: string): Uint8Array {
  return new platform.TextEncoder().encode(text);
}

export function decodeText(bytes: Uint8Array, label = 'utf-8'): string {
  return new platform.TextDecoder(label).decode(bytes);
}

/** Let the page, or the server's other requests, have a turn. */
export function nextTurn(): Promise<void> {
  return new Promise((resolve) => void platform.setTimeout(resolve, 0));
}

/** A native raw deflate stream, or null where the runtime has none (Node 18). */
export function deflateRawStream(kind: 'compress' | 'decompress'): BytesTransform | null {
  const Stream = kind === 'compress' ? platform.CompressionStream : platform.DecompressionStream;
  try {
    return Stream ? new Stream('deflate-raw') : null;
  } catch {
    return null;
  }
}
