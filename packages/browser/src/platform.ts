/**
 * Platform layer for the TypeScript wrapper (browser implementation).
 *
 * The wrapper sources copied from `packages/sheetkit` reach every
 * runtime-specific API through this module. Each export honours the contract
 * documented in `packages/sheetkit/platform.ts` using web APIs only.
 */

/** Byte container passed to and returned from the WebAssembly binding. */
export type Bytes = Uint8Array;

const decoder = new TextDecoder('utf-8', { ignoreBOM: true });

/** Ranges at most this long decode faster code unit by code unit than through `TextDecoder`. */
const SHORT_ASCII_LENGTH = 16;

/**
 * Return the number of bytes in the UTF-8 encoding of `value`. A lone
 * surrogate counts as the 3 bytes of U+FFFD, as `TextEncoder` encodes it.
 * Never throws.
 */
export function utf8ByteLength(value: string): number {
  const length = value.length;
  let bytes = length;

  for (let i = 0; i < length; i++) {
    const unit = value.charCodeAt(i);

    if (unit < 0x80) continue;

    if (unit < 0x800) {
      bytes += 1;
      continue;
    }

    bytes += 2;

    // A surrogate pair is 2 code units and 4 bytes, so its low half adds nothing.
    if (unit >= 0xd800 && unit <= 0xdbff && i + 1 < length) {
      const next = value.charCodeAt(i + 1);

      if (next >= 0xdc00 && next <= 0xdfff) i++;
    }
  }

  return bytes;
}

/**
 * Decode `bytes[start, end)` one byte per UTF-16 code unit (Latin-1). The
 * caller guarantees `0 <= start <= end <= bytes.length` and that every byte
 * in the range is ASCII (at most 0x7f), so the result equals the UTF-8
 * decoding. Never throws for such input.
 */
export function asciiSlice(bytes: Bytes, start: number, end: number): string {
  if (end - start > SHORT_ASCII_LENGTH) return decoder.decode(bytes.subarray(start, end));

  let text = '';

  for (let i = start; i < end; i++) text += String.fromCharCode(bytes[i]);

  return text;
}

/**
 * Decode `bytes[start, end)` as UTF-8 without validation. The range may hold
 * any bytes; each malformed sequence becomes U+FFFD as in a non-fatal
 * `TextDecoder('utf-8')`, and a leading byte order mark is kept rather than
 * stripped (`ignoreBOM: true`). The caller guarantees
 * `0 <= start <= end <= bytes.length`. Never throws for such input.
 */
export function utf8Slice(bytes: Bytes, start: number, end: number): string {
  return decoder.decode(bytes.subarray(start, end));
}

/**
 * Return true when every byte of `bytes` forms well-formed UTF-8 (an empty
 * input is valid). Never throws.
 *
 * Validates in place rather than through a fatal `TextDecoder`, which would
 * allocate the decoded string only to discard it.
 */
export function isValidUtf8(bytes: Uint8Array): boolean {
  const length = bytes.length;
  let i = 0;

  while (i < length) {
    const lead = bytes[i];

    if (lead < 0x80) {
      i++;
      continue;
    }

    // Bounds of the second byte per lead byte, from the well-formed table in
    // Unicode section 3.9; they exclude overlong forms, surrogates, and code
    // points above U+10FFFF.
    let size: number;
    let low = 0x80;
    let high = 0xbf;

    if (lead >= 0xc2 && lead <= 0xdf) {
      size = 2;
    } else if (lead >= 0xe0 && lead <= 0xef) {
      size = 3;

      if (lead === 0xe0) low = 0xa0;
      else if (lead === 0xed) high = 0x9f;
    } else if (lead >= 0xf0 && lead <= 0xf4) {
      size = 4;

      if (lead === 0xf0) low = 0x90;
      else if (lead === 0xf4) high = 0x8f;
    } else {
      return false;
    }

    if (i + size > length) return false;

    const second = bytes[i + 1];

    if (second < low || second > high) return false;

    for (let k = 2; k < size; k++) {
      const next = bytes[i + k];

      if (next < 0x80 || next > 0xbf) return false;
    }

    i += size;
  }

  return true;
}

/**
 * Return a zero-copy `Bytes` view of `byteLength` bytes of `buffer` starting
 * at `byteOffset`; writes through either view are visible in the other. The
 * caller guarantees the range lies inside `buffer`.
 */
export function bytesView(buffer: ArrayBufferLike, byteOffset: number, byteLength: number): Bytes {
  return new Uint8Array(buffer, byteOffset, byteLength);
}

/**
 * Convert bytes returned by the binding into the `Bytes` handed to the
 * caller. The binding returns a polyfilled `Buffer`, a `Uint8Array`
 * subclass; this returns a plain `Uint8Array` view of the same memory
 * without copying. Never throws.
 */
export function toBytes(bytes: Bytes): Bytes {
  return new Uint8Array(bytes.buffer, bytes.byteOffset, bytes.byteLength);
}

/**
 * Return true when `value` is a Proxy. A browser cannot detect proxies, so
 * this always returns false. Never throws.
 */
export function isProxy<T extends object>(_value: T): boolean {
  return false;
}

/** The error {@link assert} throws, shaped like the `AssertionError` of `node:assert`. */
class AssertionError extends Error {
  readonly code = 'ERR_ASSERTION';

  constructor(message: string) {
    super(message);
    this.name = 'AssertionError';
  }
}

/**
 * Throw an `AssertionError` (`code` `'ERR_ASSERTION'`) carrying `message`
 * when `condition` is false; otherwise return. Narrows `condition` for the
 * type checker.
 */
export function assert(condition: boolean, message: string): asserts condition {
  if (!condition) throw new AssertionError(message);
}
