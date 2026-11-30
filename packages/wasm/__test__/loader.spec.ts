import assert from 'node:assert';
import { readFileSync } from 'node:fs';
import { createRequire } from 'node:module';
import { join } from 'node:path';
import { runInNewContext } from 'node:vm';
import { memfs } from '@napi-rs/wasm-runtime/fs';
import { describe, expect, it } from 'vitest';
import { instantiate, type FileSystem } from '../dist/loader.js';
import { withOpenFlags } from '../dist/open-flags.js';

const ZIP_MAGIC = [0x50, 0x4b, 0x03, 0x04];

const TRAPPED = expect.objectContaining({
  code: 'GenericFailure',
  message: expect.stringMatching(/WebAssembly module trapped/),
});

function isDateValue<Value>(value: Value): value is Value & { serial: number } {
  return typeof value === 'object' && value !== null && 'serial' in value;
}

function serialOf<Value>(value: Value): number {
  if (!isDateValue(value)) throw new TypeError('expected a date value');

  return value.serial;
}

function errorOf(call: () => void): Error {
  try {
    call();
  } catch (error) {
    if (error instanceof Error) return error;

    throw new TypeError('expected the call to throw an Error', { cause: error });
  }

  throw new Error('expected the call to throw');
}

/** Collect garbage and let the finalizers it queues run. */
async function collectGarbage(): Promise<void> {
  assert(globalThis.gc != null, 'run Node.js with --expose-gc');

  for (let round = 0; round < 4; round++) {
    globalThis.gc();
    await new Promise((resolve) => setTimeout(resolve, 0));
    await new Promise((resolve) => setImmediate(resolve));
  }
}

/** Run `body` and return how many function-table entries were looked up meanwhile. */
async function countTableLookups(body: () => Promise<void>): Promise<number> {
  const lookup = WebAssembly.Table.prototype.get;
  let lookups = 0;

  WebAssembly.Table.prototype.get = function (this: WebAssembly.Table, index: number) {
    lookups += 1;

    return lookup.call(this, index);
  };

  try {
    await body();
  } finally {
    WebAssembly.Table.prototype.get = lookup;
  }

  return lookups;
}

/** Open flag constants by name, as `node:fs` and the in-memory file system give them. */
interface OpenConstants {
  readonly [name: string]: number;
}

/** The calls of the in-memory file system that opening a file needs. */
interface OpeningFileSystem extends FileSystem {
  readonly constants: OpenConstants;
  openSync(path: string, flags: number, mode?: number): number;
  closeSync(fd: number): void;
  realpathSync(path: string): string;
}

function isOpening(fileSystem: FileSystem): fileSystem is OpeningFileSystem {
  return 'constants' in fileSystem && 'openSync' in fileSystem && 'closeSync' in fileSystem;
}

/** Whether reading `openSync` from `fileSystem`, as WASI does, yields a function. */
function readsOpenSync(
  fileSystem: FileSystem,
): fileSystem is FileSystem & Pick<OpeningFileSystem, 'openSync'> {
  const members: { readonly existsSync: FileSystem['existsSync']; readonly openSync?: unknown } =
    fileSystem;

  return typeof members.openSync === 'function';
}

function openingMemfs(): OpeningFileSystem {
  const { fs } = memfs();

  assert(isOpening(fs));

  return fs;
}

/** A file system whose members live on its prototype and use a private field. */
class PrivateFileSystem implements OpeningFileSystem {
  readonly #fs = openingMemfs();

  get constants(): OpenConstants {
    return this.#fs.constants;
  }

  existsSync(path: string): boolean {
    return this.#fs.existsSync(path);
  }

  mkdirSync(path: string, options: { recursive: true }): string | undefined {
    return this.#fs.mkdirSync(path, options);
  }

  readdirSync(path: string): string[] {
    return this.#fs.readdirSync(path);
  }

  readFileSync(path: string): Uint8Array {
    return this.#fs.readFileSync(path);
  }

  unlinkSync(path: string): void {
    this.#fs.unlinkSync(path);
  }

  writeFileSync(path: string, data: Uint8Array): void {
    this.#fs.writeFileSync(path, data);
  }

  openSync(path: string, flags: number, mode?: number): number {
    return this.#fs.openSync(path, flags, mode);
  }

  closeSync(fd: number): void {
    this.#fs.closeSync(fd);
  }

  realpathSync(path: string): string {
    return this.#fs.realpathSync(path);
  }
}

function isFlagConversion(value: unknown): value is (flags: number) => number {
  return typeof value === 'function';
}

/** Return the conversion that wasm-util applies to open flags on Windows Node.js. */
function windowsOpenFlags(): (flags: number) => number {
  const entry = createRequire(import.meta.url).resolve('@tybys/wasm-util');
  const source = readFileSync(join(entry, '../../mjs/wasi/preview1.mjs'), 'utf8');
  const match = /function _toWinOpenFlags\(f\) \{[\s\S]*?\n\}/.exec(source);

  assert(match !== null, 'wasm-util no longer defines _toWinOpenFlags');

  const conversion: unknown = runInNewContext(`(${match[0]})`);

  assert(isFlagConversion(conversion));

  return conversion;
}

/** Open `/file` with `flags` and describe the outcome and the file afterwards. */
function openOutcome(fileSystem: OpeningFileSystem, flags: number, existing: boolean): string {
  if (existing) fileSystem.writeFileSync('/file', Uint8Array.of(1, 2, 3));
  else if (fileSystem.existsSync('/file')) fileSystem.unlinkSync('/file');

  let outcome = 'opened';

  try {
    fileSystem.closeSync(fileSystem.openSync('/file', flags, 0o666));
  } catch (error) {
    outcome = error instanceof Error && 'code' in error ? String(error.code) : String(error);
  }

  if (!fileSystem.existsSync('/file')) return `${outcome}, absent`;

  return `${outcome}, ${fileSystem.readFileSync('/file').length} bytes`;
}

/** Return what `call` returns, or the text of what it throws. */
function attempt(call: () => string): string {
  try {
    return call();
  } catch (error) {
    return String(error);
  }
}

function isArrayBuffer(value: unknown): value is ArrayBuffer {
  return Object.prototype.toString.call(value) === '[object ArrayBuffer]';
}

describe('instantiate', () => {
  it('round-trips a workbook through bytes and paths, and the entry exports the binding', async () => {
    const { binding, files } = await instantiate();
    const workbook = new binding.Workbook();

    workbook.setCellValue('Sheet1', 'A1', 'hello');
    workbook.setCellValue('Sheet1', 'B2', 42.5);

    const bytes = workbook.writeBufferSync();
    const reopened = binding.Workbook.openBufferSync(Uint8Array.from(bytes));

    expect([...bytes.subarray(0, 4)]).toEqual(ZIP_MAGIC);
    expect(reopened.getCellValue('Sheet1', 'A1')).toBe('hello');
    expect(reopened.getCellValue('Sheet1', 'B2')).toBe(42.5);

    workbook.saveSync('/out.xlsx');

    expect([...files.read('/out.xlsx').subarray(0, 4)]).toEqual(ZIP_MAGIC);
    expect(binding.Workbook.openSync('/out.xlsx').getCellValue('Sheet1', 'A1')).toBe('hello');

    // The entry lists the exports by hand, so compare them with the declarations.
    const declarations = readFileSync(join(import.meta.dirname, '../dist/binding.d.ts'), 'utf8');

    const declared = [...declarations.matchAll(/^export declare (?:class|const) (\w+)/gm)].map(
      (match) => match[1],
    );

    const entry = await import('../dist/index.js');

    expect(Object.keys(entry).sort()).toEqual(declared.sort());
  });

  it('spools through the temporary directory and leaves it empty', async () => {
    const { binding, files } = await instantiate();
    const workbook = new binding.Workbook();
    const writer = workbook.newStreamWriter('Big');

    for (let row = 1; row <= 1000; row++) writer.writeRow(row, [`r${row}`, row, true]);

    workbook.applyStreamWriter(writer);

    const reopened = binding.Workbook.openBufferSync(workbook.writeBufferSync());
    const reader = reopened.openSheetReader('Big');

    expect(reader.nextBatch(10)).toHaveLength(10);
    reader.close();
    expect(reopened.getRows('Big')).toHaveLength(1000);
    expect(files.list('/tmp')).toEqual([]);
  });

  it('settles the promise-returning methods like their synchronous twins', async () => {
    const { binding } = await instantiate();
    const workbook = new binding.Workbook();
    const garbage = new Uint8Array([1, 2, 3, 4, 5, 6, 7, 8]);

    workbook.setCellValue('Sheet1', 'A1', 1);

    const reopened = await binding.Workbook.openBuffer(await workbook.writeBuffer());
    const syncError = errorOf(() => binding.Workbook.openBufferSync(garbage));

    expect(reopened.getCellValue('Sheet1', 'A1')).toBe(1);
    expect(syncError).toMatchObject({ code: 'GenericFailure' });
    await expect(binding.Workbook.openBuffer(garbage)).rejects.toEqual(syncError);
  });

  it('evaluates NOW() in the configured time zone', async () => {
    const seoul = await instantiate({ timeZone: 'Asia/Seoul' });
    const utc = await instantiate({ timeZone: 'UTC' });
    const seoulNow = serialOf(new seoul.binding.Workbook().evaluateFormula('Sheet1', 'NOW()'));
    const utcNow = serialOf(new utc.binding.Workbook().evaluateFormula('Sheet1', 'NOW()'));

    // Seoul is nine hours ahead of UTC all year.
    expect(seoulNow - utcNow).toBeCloseTo(9 / 24, 3);
  });

  it('returns varying RAND() values between consecutive calls', async () => {
    const { binding } = await instantiate();
    const workbook = new binding.Workbook();
    const values = Array.from({ length: 32 }, () => workbook.evaluateFormula('Sheet1', 'RAND()'));

    expect(new Set(values).size).toBeGreaterThan(16);
  });

  it('refuses every call after the module traps and leaves other instances alone', async () => {
    // 1100 pages leave about 7 MiB of heap above the memory the module starts with.
    const small = await instantiate({ maximumMemoryPages: 1100 });
    const other = await instantiate();
    const workbook = new small.binding.Workbook();

    const fill = (): void => {
      // Distinct texts of the longest length a cell accepts, so none is shared.
      for (let row = 1; row <= 4096; row++) {
        workbook.setCellValue('Sheet1', `A${row}`, String(row).padEnd(32_767, 'x'));
      }
    };

    expect(fill).toThrow(TRAPPED);
    expect(() => new small.binding.Workbook()).toThrow(TRAPPED);
    expect(() => small.binding.Workbook.formatNumber(1, '0.00')).toThrow(TRAPPED);
    await expect(small.binding.Workbook.openBuffer(new Uint8Array(8))).rejects.toThrow(TRAPPED);
    expect(other.binding.Workbook.formatNumber(1, '0.00')).toBe('1.00');
  });

  it('runs no finalizer in the module after it traps', async () => {
    const small = await instantiate({ maximumMemoryPages: 1100 });
    const first = new small.binding.Workbook();

    let second: InstanceType<typeof small.binding.Workbook> | undefined =
      new small.binding.Workbook();

    // Before the trap, dropping a workbook runs its finalizer in the module.
    await collectGarbage();

    const before = await countTableLookups(async () => {
      void new small.binding.Workbook();
      await collectGarbage();
    });

    expect(before).toBeGreaterThan(0);

    expect(() => {
      for (let row = 1; row <= 4096; row++) {
        first.setCellValue('Sheet1', `A${row}`, String(row).padEnd(32_767, 'x'));
      }
    }).toThrow(TRAPPED);

    const after = await countTableLookups(async () => {
      second = undefined;
      await collectGarbage();
    });

    expect(second).toBeUndefined();
    expect(after).toBe(0);
  });

  it('compiles a response with media type parameters and a buffer of another realm', async () => {
    const bytes = readFileSync(join(import.meta.dirname, '../dist/sheetkit.wasm'));

    const response = new Response(bytes, {
      headers: { 'content-type': 'application/wasm; charset=utf-8' },
    });

    const foreign: unknown = runInNewContext('new ArrayBuffer(length)', { length: bytes.length });

    assert(isArrayBuffer(foreign) && !(foreign instanceof ArrayBuffer));
    new Uint8Array(foreign).set(bytes);

    for (const wasm of [response, foreign]) {
      const { binding } = await instantiate({ wasm });

      expect(binding.Workbook.formatNumber(1, '0.00')).toBe('1.00');
    }
  });
});

describe('withOpenFlags', () => {
  it('lets the in-memory file system read the flags of Windows WASI, keeping its methods', () => {
    const toWindows = windowsOpenFlags();
    const linux = openingMemfs();
    const windowsTarget = new PrivateFileSystem();
    const windows = withOpenFlags(windowsTarget, 'windows');

    assert(isOpening(windows));
    expect(windows.realpathSync('/')).toBe('/');

    const access = [0, 0x1, 0x2];
    // O_CREAT, O_EXCL, O_TRUNC, O_APPEND, O_NONBLOCK, O_DIRECTORY, O_SYNC.
    const modifiers = [0x40, 0x80, 0x200, 0x400, 0x800, 0x1_0000, 0x10_1000];
    // wasm-util drops these on Windows, so the reference leaves them out too.
    const droppedOnWindows = 0x800 | 0x1_0000 | 0x10_1000;

    for (const mode of access) {
      for (let subset = 0; subset < 1 << modifiers.length; subset++) {
        const flags = modifiers.reduce(
          (result, flag, bit) => ((subset >> bit) & 1 ? result | flag : result),
          mode,
        );

        for (const existing of [false, true]) {
          expect([flags, existing, openOutcome(windows, toWindows(flags), existing)]).toEqual([
            flags,
            existing,
            openOutcome(linux, flags & ~droppedOnWindows, existing),
          ]);
        }
      }
    }

    // The adapter reads the file system and its constants as ordinary code does.
    const source = openingMemfs();

    const forwarding = new Proxy<OpeningFileSystem>(Object.create(null), {
      has: (_target, key) => key in source,
      // SAFETY: reading any key of `source` is an ordinary property read; the
      // cast only names the type of what it yields.
      get: (_target, key) => source[key as keyof OpeningFileSystem],
    });

    const rootOf = (fileSystem: OpeningFileSystem): string => {
      return attempt(() => {
        const view = withOpenFlags(fileSystem, 'windows');

        assert(isOpening(view));

        return view.realpathSync('/');
      });
    };

    /** How the proxy file system of `receivedFlags` behaves. */
    interface Probe {
      /** Answer `in` checks; without this the proxy has only a `get` trap. */
      readonly answersIn?: boolean;
      /** The flags to open with; a create by default. */
      readonly flags?: number | string;
      /** Give `openSync` own `call` and `bind` properties that are not functions. */
      readonly poisoned?: boolean;
      /** Make reading `openSync` throw until `mkdirSync` has run. */
      readonly openAfterMkdir?: boolean;
    }

    // What `openSync` receives through the view of a proxy file system whose
    // `constants` reads `constants()` each time.
    const receivedFlags = (
      constants: () => OpenConstants | (() => void),
      probe: Probe = {},
    ): string => {
      let received: number | string = -1;
      let ready = probe.openAfterMkdir !== true;

      const record = (_path: string, flags: number | string): number => {
        received = flags;

        return 3;
      };

      const openSync =
        probe.poisoned === true ? Object.assign(record, { call: 0, bind: 0 }) : record;

      const mkdirSync = (): undefined => {
        ready = true;

        return undefined;
      };

      const member = (key: string | symbol) => {
        if (key === 'constants') return constants();

        if (key === 'mkdirSync') return mkdirSync;

        if (key !== 'openSync') return undefined;

        if (!ready) throw new Error('not initialized');

        return openSync;
      };

      const traps: ProxyHandler<OpeningFileSystem> = { get: (_target, key) => member(key) };

      if (probe.answersIn !== false) {
        traps.has = (_target, key) => ['constants', 'mkdirSync', 'openSync'].includes(String(key));
      }

      const fileSystem = new Proxy<OpeningFileSystem>(Object.create(null), traps);

      return attempt(() => {
        const view = withOpenFlags(fileSystem, 'linux');

        view.mkdirSync('/tmp', { recursive: true });
        assert(readsOpenSync(view));
        // SAFETY: the recorder accepts string flags, as `node:fs` does; the
        // cast only widens the declared parameter to say so.
        (view.openSync as (path: string, flags: number | string) => number)(
          '/new',
          probe.flags ?? 0x241,
        );

        return String(received);
      });
    };

    // A method whose own `call` and `bind` are not functions.
    const poisonedMethod = openingMemfs();
    const realpath = poisonedMethod.realpathSync.bind(poisonedMethod);

    Object.defineProperty(poisonedMethod, 'realpathSync', {
      value: Object.assign((path: string) => realpath(path), { call: 0, bind: 0 }),
    });

    const created = { O_CREAT: 0x8000 };

    const createWith = (constants: (base: OpenConstants) => OpenConstants): string => {
      const fileSystem = openingMemfs();

      Object.defineProperty(fileSystem, 'constants', { value: constants(fileSystem.constants) });

      const view = withOpenFlags(fileSystem, 'linux');

      assert(isOpening(view));

      return attempt(() => openOutcome(view, 0x241, false));
    };

    const accessors = (base: OpenConstants): OpenConstants =>
      Object.defineProperties(
        {},
        Object.fromEntries(
          Object.entries(base).map(([name, value]) => [name, { get: () => value }]),
        ),
      );

    const throwingPrototype = new Proxy(openingMemfs(), {
      getPrototypeOf: () => {
        throw new Error('no prototype');
      },
    });

    // A flag that `constants` lacks is not looked up on `Object.prototype`.
    const ignoresPrototypeFlags = (): string =>
      attempt(() => {
        const fileSystem = openingMemfs();
        // The case needs a polluted prototype, which it removes again below.
        const objectPrototype: object = Object.getPrototypeOf({});

        Object.defineProperty(fileSystem, 'constants', { value: Object.create(null) });
        Object.defineProperty(objectPrototype, 'O_CREAT', { value: 0x8000, configurable: true });

        try {
          return String(withOpenFlags(fileSystem, 'linux') === fileSystem);
        } finally {
          Reflect.deleteProperty(objectPrototype, 'O_CREAT');
        }
      });

    expect([
      rootOf(Object.freeze(openingMemfs())),
      rootOf(forwarding),
      rootOf(throwingPrototype),
      rootOf(poisonedMethod),
      createWith((base) => Object.create(base)),
      createWith(accessors),
      createWith(() => ({ O_RDWR: 2 })),
      receivedFlags(() => created, { answersIn: false }),
      receivedFlags(() => Object.assign(() => {}, created)),
      receivedFlags(() => ({ O_CREAT: 0x8000_0000 }), { flags: 0x40 }),
      receivedFlags(() => created, { poisoned: true }),
      receivedFlags(() => created, { openAfterMkdir: true }),
      receivedFlags(() => created, { flags: 'r' }),
      receivedFlags(() => {
        throw new Error('no constants');
      }),
      ignoresPrototypeFlags(),
    ]).toEqual([
      '/',
      '/',
      '/',
      '/',
      'opened, 0 bytes',
      'opened, 0 bytes',
      'opened, 0 bytes',
      '33281',
      '33281',
      '2147483648',
      '33281',
      '33281',
      'r',
      'Error: no constants',
      'true',
    ]);
  });
});
