import { instantiateAddon } from '@emnapi/core';
import { asyncWork, tsfn } from '@emnapi/core/plugins';
import { createContext } from '@emnapi/runtime';
import { WASI } from '@napi-rs/wasm-runtime';
import { Buffer as PolyfillBuffer, memfs } from '@napi-rs/wasm-runtime/fs';
import type * as Binding from './binding.js';
import { TrapLatch, guardBinding } from './guard.js';
import { hostFlagEmitter, withOpenFlags } from './open-flags.js';
import { override } from './override.js';

/**
 * A synchronous file system that path arguments resolve in.
 *
 * This names the calls the loader itself makes. The object must also provide
 * the synchronous `node:fs` calls that WASI uses to open, read, write, and
 * stat files, so `node:fs` and the in-memory default qualify.
 *
 * `instantiate` reads `constants` and its open flag names once, and an error
 * from those reads rejects it; flags it does not define are passed in their
 * Linux values. The object may be frozen, a class instance, or a proxy. When
 * its constants differ from what WASI emits, WASI sees a view of it that only
 * answers member reads, `in`, assignment, and deletion, and forwards prototype
 * queries (`Object.getPrototypeOf`, `instanceof`) to it.
 */
export interface FileSystem {
  /** Return whether `path` exists. */
  existsSync(path: string): boolean;
  /** Create `path` and its missing parents; return the first one created. */
  mkdirSync(path: string, options: { recursive: true }): string | undefined;
  /** Return the names in the directory `path`. */
  readdirSync(path: string): string[];
  /** Return the bytes of the file at `path`. */
  readFileSync(path: string): Uint8Array;
  /** Delete the file at `path`. */
  unlinkSync(path: string): void;
  /** Create or replace the file at `path` with `data`. */
  writeFileSync(path: string, data: Uint8Array): void;
}

/** The classes of the SheetKit binding, as `@sheetkit/node` loads them natively. */
export type NativeBinding = Pick<
  typeof Binding,
  'JsStreamWriter' | 'NativeSheetStreamReader' | 'Workbook'
>;

/** Where the compiled module comes from. */
export type WasmSource = URL | Response | Promise<Response> | BufferSource | WebAssembly.Module;

/** Options of {@link instantiate}. */
export interface InstantiateOptions {
  /** The module to load. Defaults to `sheetkit.wasm` next to this file. */
  wasm?: WasmSource;
  /**
   * IANA time zone that `NOW()` and `TODAY()` evaluate in. Defaults to the
   * zone of the host; without one the module uses UTC.
   */
  timeZone?: string;
  /** Upper bound of linear memory in 64 KiB pages. Defaults to 65536 (4 GiB). */
  maximumMemoryPages?: number;
  /** Print the panic message of a trap to `console.error`. It can quote file content. */
  debug?: boolean;
  /**
   * File system that paths resolve in, such as `node:fs`. Defaults to a new
   * in-memory file system.
   */
  fileSystem?: FileSystem;
  /** Directory for temporary spool files. Defaults to `/tmp`; it is created when missing. */
  tempDirectory?: string;
}

/** Access to the file system that path arguments such as `save(path)` resolve in. */
export interface Files {
  /** Return whether `path` exists. */
  exists(path: string): boolean;
  /** Return the names in `directory`. */
  list(directory: string): string[];
  /** Return a copy of the bytes of the file at `path`. */
  read(path: string): Uint8Array;
  /** Delete the file at `path`. */
  remove(path: string): void;
  /** Create or replace the file at `path` with `data`. */
  write(path: string, data: Uint8Array): void;
}

/** One instantiated module. */
export interface SheetKitWasm {
  /** The binding classes. A trap in any call disables every later call. */
  binding: NativeBinding;
  /** The file system of this instance. */
  files: Files;
}

/**
 * Pages of the imported memory. The module declares 985: its data plus the
 * 64 MB shadow stack that napi-build links.
 */
const INITIAL_MEMORY_PAGES = 1024;
const MAXIMUM_MEMORY_PAGES = 65_536;

function isNativeBinding(value: unknown): value is NativeBinding {
  return (
    typeof value === 'object' &&
    value !== null &&
    'JsStreamWriter' in value &&
    'NativeSheetStreamReader' in value &&
    'Workbook' in value
  );
}

/** A function of the module, reached through its exports or its function table. */
type ModuleEntry = (...args: never[]) => void;

function isModuleEntry(value: unknown): value is ModuleEntry {
  return typeof value === 'function';
}

/** What a function-table lookup yields after a trap: a function that does nothing. */
function notEntered(): void {}

/**
 * Return a view of the function table whose entries are gated by `latch`.
 *
 * emnapi calls every callback of the module through this table: finalizers,
 * cleanup hooks, the functions it creates for the binding, and the work of
 * its plugins. After a trap a lookup returns a function that does nothing.
 */
function gateTable(latch: TrapLatch, table: WebAssembly.Table): WebAssembly.Table {
  const gated = new WeakMap<ModuleEntry, ModuleEntry>();

  return override<WebAssembly.Table>(table, {
    get: (index: number) => {
      if (latch.tripped) return notEntered;

      const entry: unknown = table.get(index);

      if (!isModuleEntry(entry)) return entry;

      const known = gated.get(entry);

      if (known !== undefined) return known;

      const wrapped = latch.gate(entry);

      gated.set(entry, wrapped);

      return wrapped;
    },
  });
}

/**
 * Gate every exported function of the module by `latch`, in place.
 *
 * emnapi calls exports such as `free` on its own, for one when garbage
 * collection reclaims a buffer it copied into the module.
 */
function gateExports(latch: TrapLatch, exports: WebAssembly.Exports): void {
  if (Object.isFrozen(exports)) {
    throw new Error('Cannot guard the module: emnapi no longer copies its exports');
  }

  for (const [name, value] of Object.entries(exports)) {
    if (isModuleEntry(value)) exports[name] = latch.gate(value);
  }
}

function functionTable(exports: WebAssembly.Exports): WebAssembly.Table {
  // The module exports one table, `__indirect_function_table`.
  for (const value of Object.values(exports)) {
    if (value instanceof WebAssembly.Table) return value;
  }

  throw new Error('The module exports no function table');
}

/** Read a `file:` URL, which `fetch` rejects on Node.js. */
function readFileUrl(url: URL): Uint8Array<ArrayBuffer> {
  const fs = globalThis.process?.getBuiltinModule?.('node:fs');

  if (fs === undefined) throw new Error(`Cannot read ${url.href}: this host has no file access`);

  return new Uint8Array(fs.readFileSync(url));
}

function tagOf(source: WasmSource): string {
  return Object.prototype.toString.call(source);
}

// The checks below read internal tags rather than use `instanceof`, which
// fails for a value made in another realm, such as an iframe or a `node:vm`
// context. A value of the wrong kind can pass them only by faking its tag.

function isWasmModule(source: WasmSource): source is WebAssembly.Module {
  return tagOf(source) === '[object WebAssembly.Module]';
}

function isUrl(source: WasmSource): source is URL {
  return tagOf(source) === '[object URL]';
}

function isResponse(source: WasmSource): source is Response {
  return typeof source === 'object' && source !== null && tagOf(source) === '[object Response]';
}

function isBufferSource(source: WasmSource): source is BufferSource {
  return ArrayBuffer.isView(source) || tagOf(source) === '[object ArrayBuffer]';
}

function isThenable(source: WasmSource): source is Promise<Response> {
  return (
    typeof source === 'object' &&
    source !== null &&
    'then' in source &&
    typeof source.then === 'function'
  );
}

async function compileResponse(response: Response): Promise<WebAssembly.Module> {
  if (!response.ok) {
    throw new Error(`Failed to fetch ${response.url}: HTTP ${response.status}`);
  }

  // Streaming compilation takes only a response of this realm whose media
  // type is exactly this one, without parameters.
  if (response instanceof Response && response.headers.get('content-type') === 'application/wasm') {
    return WebAssembly.compileStreaming(response);
  }

  return WebAssembly.compile(await response.arrayBuffer());
}

/**
 * Compile `source` off the calling stack. Browsers refuse to compile a
 * module of this size synchronously on the main thread.
 */
async function compile(source: WasmSource): Promise<WebAssembly.Module> {
  if (isUrl(source)) {
    const url = new URL(source.href);

    if (url.protocol === 'file:') return WebAssembly.compile(readFileUrl(url));

    return compileResponse(await fetch(url));
  }

  if (isBufferSource(source)) return WebAssembly.compile(source);

  if (isResponse(source)) return compileResponse(source);

  if (isThenable(source)) {
    const response = await source;

    if (isResponse(response)) return compileResponse(response);

    throw new TypeError('The wasm option must be a promise of a Response');
  }

  // Checked last: TypeScript sees every object as a WebAssembly.Module.
  if (isWasmModule(source)) {
    if (source instanceof WebAssembly.Module) return source;

    throw new TypeError(
      'The wasm option is a WebAssembly.Module of another realm, which cannot be ' +
        'instantiated here; pass its URL or bytes instead',
    );
  }

  throw new TypeError(
    'The wasm option must be a URL, a Response or a promise of one, a BufferSource, ' +
      'or a WebAssembly.Module',
  );
}

function hostTimeZone(): string | undefined {
  return Intl.DateTimeFormat().resolvedOptions().timeZone;
}

/**
 * Create an emnapi context that never calls back into the module at exit,
 * and that runs the callbacks it schedules only until the module traps.
 *
 * emnapi destroys a context when Node.js is about to exit, which a trapped
 * module cannot answer. `suppressDestroy` disarms that callback but leaves its
 * `beforeExit` listener registered, one per instance, so it is removed here.
 * The scheduled callbacks include every finalizer that garbage collection
 * queues, and the work of the asynchronous plugins.
 */
function createDetachedContext(latch: TrapLatch): ReturnType<typeof createContext> {
  const host = globalThis.process;
  const before = new Set(host?.listeners?.('beforeExit'));
  const context = createContext();

  context.suppressDestroy();

  for (const listener of host?.listeners?.('beforeExit') ?? []) {
    if (!before.has(listener)) host.removeListener('beforeExit', listener);
  }

  const schedule = context.features.setImmediate;

  context.features.setImmediate = (callback) => schedule(() => latch.settle(callback));

  return context;
}

function createFiles(fileSystem: FileSystem): Files {
  return {
    exists: (path) => fileSystem.existsSync(path),
    list: (directory) => fileSystem.readdirSync(directory),
    read: (path) => Uint8Array.from(fileSystem.readFileSync(path)),
    remove: (path) => fileSystem.unlinkSync(path),
    write: (path, data) => fileSystem.writeFileSync(path, data),
  };
}

/**
 * Load the SheetKit module and return its binding.
 *
 * The module runs on the calling thread with its own linear memory and file
 * system. Each call makes an independent instance.
 */
export async function instantiate(options: InstantiateOptions = {}): Promise<SheetKitWasm> {
  const module = await compile(options.wasm ?? new URL('./sheetkit.wasm', import.meta.url));
  const fileSystem = options.fileSystem ?? memfs().fs;
  const wasiFileSystem = withOpenFlags(fileSystem, hostFlagEmitter());
  const tempDirectory = options.tempDirectory ?? '/tmp';
  const timeZone = options.timeZone ?? hostTimeZone();
  const latch = new TrapLatch();

  // The module spools to this directory and reports an I/O error without it.
  fileSystem.mkdirSync(tempDirectory, { recursive: true });

  const wasi = new WASI({
    version: 'preview1',
    fs: wasiFileSystem,
    preopens: { '/': '/' },
    env:
      timeZone === undefined ? { TMPDIR: tempDirectory } : { TMPDIR: tempDirectory, TZ: timeZone },
    print: () => {},
    printErr: options.debug === true ? (text) => console.error(text) : () => {},
  });

  const initialize = wasi.initialize.bind(wasi);
  let exportsGated = false;

  // emnapi initializes WASI with the copy of the exports that it later reads
  // its own entry points from, such as `free`.
  wasi.initialize = (instance) => {
    initialize(instance);
    gateExports(latch, instance.exports);
    exportsGated = true;
  };

  const memory = new WebAssembly.Memory({
    initial: INITIAL_MEMORY_PAGES,
    maximum: options.maximumMemoryPages ?? MAXIMUM_MEMORY_PAGES,
  });

  const context = createDetachedContext(latch);

  // Without a Buffer every call that returns bytes throws, and a browser has none.
  if (!('Buffer' in globalThis)) context.features.Buffer = PolyfillBuffer;

  const { addonModule } = await latch.load(() =>
    instantiateAddon(module, {
      context,
      // No worker threads: the module is built without shared memory, and it
      // imports the asynchronous work and callback functions from these plugins.
      asyncWorkPoolSize: 0,
      plugins: [asyncWork, tsfn],
      wasi,
      getTable: (exports) => gateTable(latch, functionTable(exports)),
      overwriteImports(importObject) {
        importObject.env = {
          ...importObject.env,
          ...importObject.napi,
          ...importObject.emnapi,
          memory,
        };

        return importObject;
      },
      beforeInit({ instance }) {
        for (const [name, value] of Object.entries(instance.exports)) {
          if (name.startsWith('__napi_register__') && isModuleEntry(value)) value();
        }
      },
    }),
  );

  if (!exportsGated) throw new Error('Cannot guard the module: emnapi did not initialize WASI');

  const exports: unknown = addonModule.exports;

  if (!isNativeBinding(exports)) throw new Error('The module did not register the binding');

  return { binding: guardBinding(exports, latch), files: createFiles(fileSystem) };
}
