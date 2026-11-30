/**
 * Translation of the open flags that WASI passes to `openSync`.
 *
 * `@tybys/wasm-util` builds them from Linux values and, on Windows Node.js,
 * converts them to Windows values whatever file system it was given. A file
 * system reads them in its own values: `node:fs` in those of the host, the
 * in-memory one in Linux values. Without a translation `node:fs` on macOS
 * reads `O_CREAT` as `O_ASYNC`, and the in-memory file system on Windows
 * reads `O_CREAT` and `O_TRUNC` as `O_NOCTTY` and `O_TRUNC`, so creating a
 * file fails on both.
 */
import type { FileSystem } from './loader.js';
import { applyMethod, override } from './override.js';

type OpenFlag =
  | 'O_WRONLY'
  | 'O_RDWR'
  | 'O_CREAT'
  | 'O_EXCL'
  | 'O_TRUNC'
  | 'O_APPEND'
  | 'O_NONBLOCK'
  | 'O_DIRECTORY'
  | 'O_SYNC';

/** Open flag values by name, as the `constants` of `node:fs` give them. */
export type OpenFlagConstants = Partial<Record<OpenFlag, number>>;

/** Which values WASI emits: Windows ones on Windows Node.js, Linux ones elsewhere. */
export type FlagEmitter = 'linux' | 'windows';

const LINUX_FLAGS: Readonly<Record<OpenFlag, number>> = {
  O_WRONLY: 0x1,
  O_RDWR: 0x2,
  O_CREAT: 0x40,
  O_EXCL: 0x80,
  O_TRUNC: 0x200,
  O_APPEND: 0x400,
  O_NONBLOCK: 0x800,
  O_DIRECTORY: 0x1_0000,
  O_SYNC: 0x10_1000,
};

/**
 * The flags each emitter produces. The Windows conversion of wasm-util
 * (`_toWinOpenFlags`) keeps the access mode, `O_CREAT`, `O_EXCL`, `O_TRUNC`,
 * and `O_APPEND`, and drops the rest.
 */
const EMITTED_FLAGS: Readonly<Record<FlagEmitter, OpenFlagConstants>> = {
  linux: LINUX_FLAGS,
  windows: {
    O_WRONLY: 0x1,
    O_RDWR: 0x2,
    O_CREAT: 0x100,
    O_EXCL: 0x400,
    O_TRUNC: 0x200,
    O_APPEND: 0x8,
  },
};

/** Return the emitter of this host, decided as wasm-util decides it. */
export function hostFlagEmitter(): FlagEmitter {
  return globalThis.process?.platform === 'win32' ? 'windows' : 'linux';
}

/**
 * Return a function that maps the flags of `emitter` to the values in
 * `constants`, or `undefined` when no flag changes. A flag that `constants`
 * does not define, or every flag without `constants`, maps to its Linux
 * value, which is what a file system without host constants takes. Bits
 * outside the flags of `emitter`, which wasm-util does not emit, pass
 * through unchanged. The result is an unsigned 32-bit integer.
 */
export function openFlagTranslation(
  emitter: FlagEmitter,
  constants: OpenFlagConstants | undefined,
): ((flags: number) => number) | undefined {
  const pairs: Array<readonly [from: number, to: number]> = [];
  let known = 0;

  for (const [name, from] of Object.entries(EMITTED_FLAGS[emitter])) {
    if (!isOpenFlag(name)) continue;

    const value =
      constants !== undefined && Object.hasOwn(constants, name) ? constants[name] : undefined;

    pairs.push([from, value ?? LINUX_FLAGS[name]]);
    known |= from;
  }

  if (pairs.every(([from, to]) => from === to)) return undefined;

  return (flags) =>
    pairs.reduce(
      (result, [from, to]) => ((flags & from) === from ? result | to : result),
      flags & ~known,
    ) >>> 0;
}

/** `openSync` of a file system; WASI passes a number, or `'r'` for a preopen. */
type OpenSync = (path: string, flags: number | string, mode?: number) => number;

/**
 * The members of a file system that the translation reads, before their
 * values are checked. Any file system has this shape: reading a member it
 * lacks yields `undefined`.
 */
interface OpenMembers {
  readonly existsSync: FileSystem['existsSync'];
  readonly openSync?: unknown;
  readonly constants?: unknown;
}

function isOpenFlag(name: string): name is OpenFlag {
  return Object.hasOwn(LINUX_FLAGS, name);
}

function isOpenSync<Value>(value: Value): value is Value & OpenSync {
  return typeof value === 'function';
}

function isNumericFlags<Value>(flags: Value): flags is Value & number {
  return typeof flags === 'number';
}

/** A flag value a file system can mean: an unsigned 32-bit integer. */
function isFlagValue<Value>(value: Value): value is Value & number {
  return Number.isInteger(value) && Number(value) >= 0 && Number(value) <= 0xffff_ffff;
}

/** A `constants` object as a file system exposes it, read before its values are checked. */
interface FlagSource {
  readonly O_WRONLY?: unknown;
  readonly O_RDWR?: unknown;
  readonly O_CREAT?: unknown;
  readonly O_EXCL?: unknown;
  readonly O_TRUNC?: unknown;
  readonly O_APPEND?: unknown;
  readonly O_NONBLOCK?: unknown;
  readonly O_DIRECTORY?: unknown;
  readonly O_SYNC?: unknown;
}

/**
 * Anything that carries properties is a flag source, functions included:
 * reading a flag name from it yields some value or none.
 */
function isFlagSource<Value>(value: Value): value is Value & FlagSource {
  return (typeof value === 'object' && value !== null) || typeof value === 'function';
}

/**
 * Return the open flag constants of `fileSystem`, read once each by ordinary
 * property access, so that inherited, accessor, and proxy-supplied ones count.
 * A constant that is not a flag value is left out, and an error a read throws
 * propagates. Returns `undefined` when `constants` carries no properties.
 */
function constantsOf(fileSystem: OpenMembers): OpenFlagConstants | undefined {
  const { constants } = fileSystem;

  if (!isFlagSource(constants)) return undefined;

  // No prototype, so that a flag this does not hold is never inherited.
  const flags: OpenFlagConstants = Object.create(null);

  for (const name of Object.keys(LINUX_FLAGS)) {
    if (!isOpenFlag(name)) continue;

    const value = constants[name];

    if (isFlagValue(value)) flags[name] = value;
  }

  return flags;
}

/**
 * Return `fileSystem` with an `openSync` that takes the flags of `emitter`.
 *
 * - Read when this is called: `fileSystem.constants`, then each flag name on
 *   it, once each, by ordinary property access. Nothing else is read, and
 *   `openSync` is not probed.
 * - Propagates: an error either read throws.
 * - Falls back: a flag whose constant is missing or is not an unsigned 32-bit
 *   integer, or every flag when `constants` is not an object or function,
 *   keeps its Linux value.
 * - Returned as is: `fileSystem` itself, when no flag then needs a different
 *   value.
 * - Otherwise: a view (see `override`) whose `openSync` reads
 *   `fileSystem.openSync` on each call and calls it with `fileSystem` as
 *   `this`. Numeric flags are translated; any other flags, such as the `'r'`
 *   WASI opens a preopen with, pass unchanged. When `openSync` is then not a
 *   function, the call throws a `TypeError`, as a plain call would. Every
 *   other member is `fileSystem`'s own.
 */
export function withOpenFlags(fileSystem: FileSystem, emitter: FlagEmitter): FileSystem {
  const members: OpenMembers = fileSystem;
  const translate = openFlagTranslation(emitter, constantsOf(members));

  if (translate === undefined) return fileSystem;

  const openSync: OpenSync = (path, flags, mode) => {
    const current = members.openSync;

    if (!isOpenSync(current)) throw new TypeError('fileSystem.openSync is not a function');

    return applyMethod(current, fileSystem, [
      path,
      isNumericFlags(flags) ? translate(flags) : flags,
      mode,
    ]);
  };

  return override<FileSystem & OpenMembers>(fileSystem, { openSync });
}
