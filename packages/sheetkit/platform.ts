import nodeAssert from 'node:assert';
import { isUtf8 } from 'node:buffer';
import { isProxy as nodeIsProxy } from 'node:util/types';

/**
 * Platform layer for the TypeScript wrapper (Node.js implementation).
 *
 * `index.ts`, `buffer-codec.ts`, `sheet-data.ts`, and `open-options.ts` reach
 * every runtime-specific API through this module, so another runtime can
 * compile the same sources against its own implementation of these exports.
 * Keep each function a single call: they sit on hot decode paths.
 */

/** Byte container passed to and returned from the native binding. */
export type Bytes = Buffer;

/**
 * Return the number of bytes in the UTF-8 encoding of `value`. A lone
 * surrogate counts as the 3 bytes of U+FFFD, as `TextEncoder` encodes it.
 * Never throws.
 */
export function utf8ByteLength(value: string): number {
  return Buffer.byteLength(value);
}

/**
 * Decode `bytes[start, end)` one byte per UTF-16 code unit (Latin-1). The
 * caller guarantees `0 <= start <= end <= bytes.length` and that every byte
 * in the range is ASCII (at most 0x7f), so the result equals the UTF-8
 * decoding. Never throws for such input.
 */
export function asciiSlice(bytes: Bytes, start: number, end: number): string {
  return bytes.toString('latin1', start, end);
}

/**
 * Decode `bytes[start, end)` as UTF-8 without validation. The range may hold
 * any bytes; each malformed sequence becomes U+FFFD as in a non-fatal
 * `TextDecoder('utf-8')`, and a leading byte order mark is kept rather than
 * stripped (`ignoreBOM: true`). The caller guarantees
 * `0 <= start <= end <= bytes.length`. Never throws for such input.
 */
export function utf8Slice(bytes: Bytes, start: number, end: number): string {
  return bytes.toString('utf8', start, end);
}

/**
 * Return true when every byte of `bytes` forms well-formed UTF-8 (an empty
 * input is valid). Never throws.
 */
export function isValidUtf8(bytes: Uint8Array): boolean {
  return isUtf8(bytes);
}

/**
 * Return a zero-copy `Bytes` view of `byteLength` bytes of `buffer` starting
 * at `byteOffset`; writes through either view are visible in the other. The
 * caller guarantees the range lies inside `buffer`.
 *
 * On Node.js the view is a Buffer constructed from JS. Buffers created by the
 * binding share a prototype-transitioned hidden class that V8 may discard
 * once the previous buffer is collected, which deoptimizes decode loops
 * specialized on it; a Buffer constructed from JS keeps a stable map.
 */
export function bytesView(buffer: ArrayBufferLike, byteOffset: number, byteLength: number): Bytes {
  return Buffer.from(buffer, byteOffset, byteLength);
}

/**
 * Convert bytes returned by the native binding into the `Bytes` handed to the
 * caller. Returns the same bytes without copying; on Node.js this is the
 * identity. Never throws.
 */
export function toBytes(bytes: Bytes): Bytes {
  return bytes;
}

/**
 * Return true when `value` is a Proxy. A runtime that cannot detect proxies
 * may return false; callers use this only to reject proxies early. Never
 * throws.
 */
export function isProxy<T extends object>(value: T): boolean {
  return nodeIsProxy(value);
}

/**
 * Throw an `AssertionError` (`code` `'ERR_ASSERTION'`) carrying `message`
 * when `condition` is false; otherwise return. Narrows `condition` for the
 * type checker.
 */
export function assert(condition: boolean, message: string): asserts condition {
  nodeAssert(condition, message);
}
