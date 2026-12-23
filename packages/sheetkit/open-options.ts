import type { JsOpenOptions } from './binding.js';
import type { OpenOptions } from './index.js';

/** Binary and date values that an own-property snapshot keeps by reference. */
type SnapshotLeaf = ArrayBufferView | ArrayBufferLike | Date;

/** A value an own-property snapshot can hold. */
type SnapshotValue =
  | string
  | number
  | boolean
  | bigint
  | symbol
  | null
  | undefined
  | SnapshotLeaf
  | SnapshotValue[]
  | SnapshotRecord;

/** A copied option record. */
interface SnapshotRecord {
  [key: string]: SnapshotValue;
}

/**
 * The class of the arrays that the wrapper builds for the native layer.
 *
 * Its prototype has no index property and inherits nothing, and caller code
 * cannot reach it. Assigning to the next index therefore always creates an own
 * data property, also when `Array.prototype` or `Object.prototype` has a
 * setter for that index, and nothing is inherited when the array is read.
 * Array methods are missing on purpose.
 */
export class OwnElements<Element> extends Array<Element> {}

Object.setPrototypeOf(OwnElements.prototype, null);

/** True for a value that a snapshot keeps by reference although it is an object. */
export function isSnapshotLeaf<Value>(value: Value): value is Value & SnapshotLeaf {
  return (
    ArrayBuffer.isView(value) ||
    value instanceof ArrayBuffer ||
    // Browsers without cross-origin isolation do not define SharedArrayBuffer.
    (typeof SharedArrayBuffer === 'function' && value instanceof SharedArrayBuffer) ||
    value instanceof Date
  );
}

/** True for an object whose own properties the snapshot copies into a record. */
function isSnapshotRecord(value: SnapshotValue): value is SnapshotRecord {
  return (
    typeof value === 'object' && value !== null && !Array.isArray(value) && !isSnapshotLeaf(value)
  );
}

function snapshotValue(
  value: SnapshotValue,
  copies: Map<SnapshotValue[] | SnapshotRecord, SnapshotValue>,
): SnapshotValue {
  if (Array.isArray(value)) {
    const known = copies.get(value);

    if (known !== undefined) return known;
    const copy = new OwnElements<SnapshotValue>();

    copies.set(value, copy);

    const length = value.length;

    for (let index = 0; index < length; index += 1) {
      copy[index] = Object.hasOwn(value, index) ? snapshotValue(value[index], copies) : undefined;
    }

    return copy;
  }

  if (!isSnapshotRecord(value)) return value;
  const known = copies.get(value);

  if (known !== undefined) return known;
  // SAFETY: Object.create(null) returns a fresh object with no own or inherited
  // properties, which is the empty SnapshotRecord filled in below.
  const copy = Object.create(null) as SnapshotRecord;

  copies.set(value, copy);

  for (const key of Object.getOwnPropertyNames(value)) {
    // A getter that ran for an earlier key can have removed this one. Reading
    // it would then return an inherited value, so the copy omits it.
    if (Object.hasOwn(value, key)) copy[key] = snapshotValue(value[key], copies);
  }

  return copy;
}

/**
 * Deep-copy an option, config, or cell-value object for the native layer.
 *
 * Plain objects become null-prototype objects holding only their own string
 * keys, and arrays become dense {@link OwnElements}, so a native reader can
 * never see a property inherited from a polluted prototype and no getter runs
 * once the native call starts. A property that a getter deletes before it is
 * read is missing from the copy. Buffers, typed arrays, ArrayBuffers, and
 * Dates are kept by reference; primitives are returned unchanged.
 */
export function ownSnapshot<T>(value: T): T {
  // An omitted option is returned as is without allocating the cycle map;
  // snapshotValue would return it unchanged.
  if (value === undefined || value === null) return value;

  // SAFETY: snapshotValue returns a primitive or leaf unchanged and otherwise
  // copies the value's own properties into an object of the same shape, so
  // every property the declared type promises is still present.
  return snapshotValue(value as SnapshotValue, new Map()) as T;
}

/**
 * Copy a caller's array into a new array, converting each element.
 *
 * Reads `length` once and each own index once. No method, iterator, or
 * species constructor of the caller's array runs, so none of them can replace
 * an element or skip `convert`. Throws a TypeError when `elements` is not an
 * array or has no own element at an index; `name` names it in the message.
 */
export function convertElements<Element, Converted>(
  name: string,
  elements: readonly Element[],
  convert: (element: Element) => Converted,
): Converted[] {
  if (!Array.isArray(elements)) throw new TypeError(`${name} must be an array`);
  const length = elements.length;
  const converted = new OwnElements<Converted>();

  for (let index = 0; index < length; index += 1) {
    if (!Object.hasOwn(elements, index)) {
      throw new TypeError(`${name} has no element at index ${index}`);
    }

    converted[index] = convert(elements[index]);
  }

  return converted;
}

/** True for legacy napi options that select `parseMode` without a `readMode`. */
function isLegacyParseModeOptions(options: OpenOptions | JsOpenOptions): options is JsOpenOptions {
  return (
    Object.hasOwn(options, 'parseMode') &&
    'parseMode' in options &&
    typeof options.parseMode === 'string' &&
    options.readMode == null
  );
}

/**
 * Convert user-facing `OpenOptions` to the internal napi `JsOpenOptions`.
 * Also accepts raw `JsOpenOptions` for backward compatibility. The result is
 * always an own-property snapshot (see {@link ownSnapshot}).
 */
export function toNativeOpenOptions(
  options?: OpenOptions | JsOpenOptions | null,
): JsOpenOptions | undefined {
  const own: OpenOptions | JsOpenOptions = ownSnapshot(options ?? {});

  // Preserve raw napi parseMode behavior when callers pass legacy JsOpenOptions.
  if (isLegacyParseModeOptions(own)) return own;

  return Object.assign(own, {
    readMode: own.readMode ?? 'lazy',
    auxParts: own.auxParts ?? 'deferred',
  }) satisfies JsOpenOptions;
}
