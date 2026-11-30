# Browser and Web Workers

`@sheetkit/browser` runs SheetKit in web pages and module Web Workers. It exposes the same API as `@sheetkit/node`: it is built from the same TypeScript wrapper sources, and it runs the same Rust binding crate compiled to WebAssembly (`wasm32-wasip1`) and loaded through [emnapi](https://github.com/toyobayashi/emnapi). The WebAssembly module itself ships as `@sheetkit/wasm`, which `@sheetkit/browser` installs as a dependency.

The module is single-threaded. It needs no cross-origin isolation (COOP/COEP headers) and no `SharedArrayBuffer`.

## Install

```bash
npm install @sheetkit/browser
```

`examples/web` in the repository is a complete Vite page that runs SheetKit in a module worker.

## Requirements and browser support

The package needs a browser with ES modules, top-level `await`, and WebAssembly. It is ESM only, and its entry loads the module with top-level `await`.

An automated test lane (`pnpm test:browser`, Vitest browser mode with Playwright) runs on every change in headless Chromium 159, Firefox 159, and WebKit 27.2, on pages and in module workers, without cross-origin isolation. WebKit 27.2 is Playwright's WebKit build, not Safari. Safari 27.2 on macOS 27.2.1 and Mobile Safari 27.2 in the iOS Simulator (iOS 27.2) were checked once by hand, on pages and in module workers, and passed the same checks; that run is not part of CI, and the simulator uses the Mac's CPU and engine build, so it says nothing about a physical device. Physical iPhones and iPads, Android browsers, and other Safari versions have not been tested.

## Basic use

```ts
import { Workbook } from '@sheetkit/browser';

const workbook = new Workbook();
workbook.setCellValue('Sheet1', 'A1', 'Name');
workbook.setCellValue('Sheet1', 'B1', 42);

const bytes: Uint8Array = workbook.writeBufferSync();
const reopened = Workbook.openBufferSync(bytes);
console.log(reopened.getCellValue('Sheet1', 'B1')); // 42
```

The first import of `@sheetkit/browser` downloads and compiles `sheetkit.wasm`, and every module that imports it waits until the module has loaded. Importing anything from the package loads the module, even `SheetData`, which only decodes buffers.

## Opening and downloading files

In a browser, workbooks usually arrive as bytes and leave as bytes. Read a file the user picks with `<input type="file">`:

```ts
import { Workbook } from '@sheetkit/browser';

const input = document.querySelector<HTMLInputElement>('input[type=file]');

input?.addEventListener('change', async () => {
  const file = input.files?.[0];

  if (file === undefined) return;

  const workbook = Workbook.openBufferSync(new Uint8Array(await file.arrayBuffer()));
  console.log(workbook.sheetNames);
});
```

Or fetch one:

```ts
const response = await fetch('/reports/sales.xlsx');
const workbook = Workbook.openBufferSync(new Uint8Array(await response.arrayBuffer()));
```

To offer a workbook as a download, wrap its bytes in a `Blob` and click a temporary link:

```ts
const bytes = workbook.writeBufferSync();
const blob = new Blob([new Uint8Array(bytes)], {
  type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
});
const url = URL.createObjectURL(blob);
const link = document.createElement('a');

link.href = url;
link.download = 'report.xlsx';
link.click();
URL.revokeObjectURL(url);
```

`new Uint8Array(bytes)` copies the bytes into a fresh `ArrayBuffer`, which the TypeScript DOM types require of a `BlobPart`.

## Paths and the in-memory file system

There is no disk. Path arguments, such as `Workbook.openSync(path)`, `Workbook.open(path)`, and `workbook.saveSync(path)`, resolve in an in-memory file system that belongs to the module. The exported `files` object moves bytes in and out of it:

```ts
import { files, Workbook } from '@sheetkit/browser';

files.write('/input.xlsx', bytes);

const workbook = Workbook.openSync('/input.xlsx');
workbook.saveSync('/output.xlsx');

const output: Uint8Array = files.read('/output.xlsx');

console.log(files.exists('/output.xlsx'), files.list('/'));
files.remove('/input.xlsx');
```

| Method | Behavior |
| --- | --- |
| `files.write(path, data)` | Create or replace the file at `path` with `data` |
| `files.read(path)` | Return a copy of the bytes of the file at `path` |
| `files.remove(path)` | Delete the file at `path` |
| `files.list(directory)` | Return the names in `directory` |
| `files.exists(path)` | Return whether `path` exists |

Files stay in memory until they are removed, so remove the ones you no longer need. The buffer methods (`openBufferSync`, `openBuffer`, `writeBufferSync`, `writeBuffer`) need no paths. SheetKit also writes its temporary spool files, for example those of a stream writer, to `/tmp` in this file system.

## Configuring the module

Options such as the module URL, the time zone of `NOW()` and `TODAY()`, and the memory limit are fixed when the module loads. Set them with `configure` from `@sheetkit/browser/configure` before the first import of `@sheetkit/browser`, which then has to be a dynamic `import()`:

```ts
import { configure } from '@sheetkit/browser/configure';

configure({
  wasm: new URL('/static/sheetkit.wasm', location.href),
  timeZone: 'Europe/Berlin',
});

const { Workbook } = await import('@sheetkit/browser');
```

`configure` throws once the module has started loading. A static `import ... from '@sheetkit/browser'` anywhere in the module graph is evaluated before your code runs, so it loads the module with the defaults.

| Option | Default | Meaning |
| --- | --- | --- |
| `wasm` | `sheetkit.wasm` next to the package entry | The module to load: a `URL`, a `Response` or a promise of one (such as `fetch(...)`), the bytes as any `BufferSource` (also one made in another realm, such as an iframe), or a `WebAssembly.Module` compiled in the same realm |
| `timeZone` | The browser's zone from `Intl.DateTimeFormat().resolvedOptions().timeZone`; UTC when it has none | IANA time zone that `NOW()` and `TODAY()` evaluate in |
| `maximumMemoryPages` | `65536` (4 GiB) | Upper bound of linear memory in 64 KiB pages |
| `debug` | `false` | Print the panic message of a trap to `console.error`. The message can quote file content |
| `fileSystem` | A new in-memory file system | The synchronous file system that paths resolve in |
| `tempDirectory` | `/tmp` | Directory for temporary spool files; created when missing |

Self-host the module, or load it from a CDN, by passing its URL as `wasm`. Serve `.wasm` files with the `Content-Type` exactly `application/wasm`: then the browser compiles the module while it downloads. With any other value, parameters such as `; charset=binary` included, the loader downloads the whole file first and compiles it then.

## Running in a Web Worker

Every call runs to completion on the thread that makes it, including the methods that return a promise (`open`, `openBuffer`, `openWithPassword`, `openBufferWithPassword`, `save`, `saveWithPassword`, and `writeBuffer`). Opening or saving a large workbook on the main thread blocks rendering for as long as it takes. To keep a page responsive, import SheetKit only in a module worker and exchange bytes and plain data with the page.

The package finishes loading the module before the rest of the worker script runs, and a message posted to the worker before it sets `onmessage` is lost. Let the worker announce when it is ready, and post work only after that:

```ts
// worker.ts
import { SheetData, Workbook } from '@sheetkit/browser';

self.onmessage = (event: MessageEvent<ArrayBuffer>) => {
  const workbook = Workbook.openBufferSync(new Uint8Array(event.data));
  const sheet = new SheetData(workbook.getRowsBufferV2(workbook.sheetNames[0]));

  self.postMessage({ rows: sheet.rowCount, firstRow: sheet.getRow(sheet.minRow) });
};

self.postMessage('ready');
```

```ts
// main.ts
const worker = new Worker(new URL('./worker.ts', import.meta.url), { type: 'module' });

worker.onmessage = async (event) => {
  if (event.data === 'ready') {
    const bytes = await (await fetch('/reports/sales.xlsx')).arrayBuffer();

    worker.postMessage(bytes, [bytes]);
  } else {
    console.log(event.data);
  }
};
```

The main thread does not import `@sheetkit/browser` at all, so it never loads the module. Transferring the input `ArrayBuffer` (the second argument of `postMessage`) hands it to the worker without a copy.

A module worker is also where WebKit and Safari give the engine the smallest call stack measured, which bounds how deep formula evaluation can go: in a Safari module worker the costliest admitted input measured needs up to 78% of that stack, and on a page the same inputs need at most about 6%. See [Formula evaluation depth is capped on WebAssembly](./known-limitations.md#formula-evaluation-depth-is-capped-on-webassembly).

## Bundlers

The package is ESM with top-level `await`, and it finds `sheetkit.wasm` with `new URL('./sheetkit.wasm', import.meta.url)`. A bundler has to keep top-level `await` and emit the referenced file as an asset. Only Vite 8 has been checked; other bundlers have not been tested.

With Vite 8, pages need no configuration. Workers need the ES worker format, because the default `iife` format rejects top-level `await`:

```js
// vite.config.js
export default {
  worker: { format: 'es' },
};
```

## Content Security Policy

A page whose Content Security Policy restricts `script-src` has to allow WebAssembly compilation, which browsers gate behind the `'wasm-unsafe-eval'` source expression:

```text
Content-Security-Policy: script-src 'self' 'wasm-unsafe-eval'
```

This is the standard platform requirement for any WebAssembly module; SheetKit has not been tested separately under a CSP.

## Size and performance

The sizes come from one build and change between releases. The timings were taken on one machine (Apple M4 Pro): WebAssembly in headless Chromium 156, native with `@sheetkit/node` on Node.js 26. Each is the median of four runs after one warm-up run. Neither is a benchmark; use them to judge orders of magnitude, and expect other machines, engines, and workbooks to differ.

| Asset | Size |
| --- | --- |
| `sheetkit.wasm` | 11.4 MB raw, 3.1 MB with `gzip -9`, 1.6 MB with `brotli -q 11` |
| JavaScript of the package and its runtime (the worker chunk of `examples/web`, built with Vite 8) | 644 kB raw, 167 kB with `gzip -9` |

On a generated workbook of 100,000 rows by 8 columns of numbers and strings (4.4 MB):

| Operation | WebAssembly | Native |
| --- | --- | --- |
| `Workbook.openBufferSync` | 24 ms | 16 ms |
| First `getRowsBufferV2`, which parses the sheet | 400 ms | 240 ms |
| `getRowsBufferV2` on the parsed sheet | 19 ms | 10 ms |
| `getRows` on the parsed sheet | 46 ms | 40 ms |
| `writeBufferSync` | 70 ms | 55 ms |

Safari 27.2 on the same machine, in single runs on a different workbook (`scale-100k.xlsx`, 100,000 rows by 10 columns, 7.58 MB, from the benchmark fixtures described in `benchmarks/FIXTURES.md`), took 72 ms to open it, 540 ms for the first `getRowsBufferV2`, and 219 ms for `writeBufferSync`.

By default (`readMode: 'lazy'`) opening a workbook does not parse its sheets; a sheet is parsed when it is first read, which is the largest cost in both builds. `getRows` decodes the buffer that `getRowsBufferV2` produces into one JavaScript object per cell. For large sheets, read with `getRowsBufferV2` and decode with `SheetData`, which reads cells from the buffer on demand instead of keeping an object per cell on the JavaScript heap.

## Memory

The module works in a WebAssembly linear memory that starts at 64 MiB and grows as needed up to 4 GiB. `maximumMemoryPages` lowers that cap (one page is 64 KiB, so `16_384` pages is 1 GiB). Linear memory never shrinks while the module is loaded, and a browser can refuse to grow it before the cap is reached. An operation that runs out of memory traps, which disables the module instance (see below). Workbook bytes, the in-memory files, and the module's working data all share this memory; the JavaScript objects that `getRows` and similar methods return live on the JavaScript heap instead.

## Differences from `@sheetkit/node`

- **Single thread.** The promise-returning methods do their work on the calling thread before the promise settles. Use a Web Worker to keep a page responsive.
- **Bytes are `Uint8Array`.** Methods that take or return bytes use plain `Uint8Array` values instead of `Buffer`; the exported `Bytes` type is `Uint8Array` here and `Buffer` in `@sheetkit/node`.
- **Paths are in memory.** `open(path)`, `save(path)`, and the other path methods resolve in the in-memory file system that `files` exposes.
- **A trap disables the module.** A Rust panic cannot be caught in WebAssembly; it traps. After a trap, or after the engine's call stack is exhausted, every later call on that module instance throws a fixed error with `code: 'GenericFailure'`. Discard the workbooks it holds and reload the page or worker. On Node.js, a panic becomes an error for that one call.
- **Shallower formula evaluation.** `evaluateFormula` on a long chain of formula cells stops with a `nesting_depth` resource-limit error (limit 2,600) where Node.js returns a value; `calculateAll` is not affected. See [Formula evaluation depth is capped on WebAssembly](./known-limitations.md#formula-evaluation-depth-is-capped-on-webassembly).
- **Proxies are not rejected.** `fromJSON` on Node.js rejects a `Proxy` passed as a row; a browser cannot detect one, so the browser build reads it through its traps.
- **Time zone.** `NOW()` and `TODAY()` use the browser's time zone from `Intl`, or the `timeZone` passed to `configure`, instead of `TZ` and the system setting.
- **Memory.** Memory is a WebAssembly linear memory with a 4 GiB ceiling, described above.

These are also listed in [Known Limitations](./known-limitations.md#webassembly-and-browser-build).
