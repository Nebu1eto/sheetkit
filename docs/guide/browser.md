Browser and Web Workers
=======================

`@sheetkit/browser` runs SheetKit in web pages and module Web Workers. It
exposes the same API as `@sheetkit/node`: it builds from the same TypeScript
wrapper sources and runs the same Rust binding crate compiled to WebAssembly
(`wasm32-wasip1`) through [emnapi]. `@sheetkit/browser` installs
`@sheetkit/wasm` as a dependency to provide the WebAssembly binary.

The module is single-threaded. It requires neither cross-origin isolation
(COOP/COEP headers) nor `SharedArrayBuffer`.

[emnapi]: https://github.com/toyobayashi/emnapi


Install
-------

Install the package with npm:

~~~~ bash
npm install @sheetkit/browser
~~~~

`examples/web` in the repository is a complete Vite application that runs
SheetKit inside a module worker.


Requirements and browser support
--------------------------------

`@sheetkit/browser` is ESM-only and loads its WebAssembly module with top-level
`await`, so target browsers must support ES modules, top-level `await`, and
WebAssembly.

On every change, `pnpm test:browser` runs the browser suite across headless
Chromium, Firefox, and WebKit (via Playwright) on both main-thread pages and
module Web Workers without cross-origin isolation.

Playwright's WebKit build is not Safari. Desktop Safari and Mobile Safari in
the iOS Simulator passed manual checks on pages and module workers, but those
runs are not automated, and the simulator runs on the Mac CPU and engine build
rather than physical hardware. Physical iOS devices, Android browsers, and
other Safari versions have not been tested.


Basic use
---------

Import `Workbook` and read or write workbooks in memory:

~~~~ ts
import { Workbook } from '@sheetkit/browser';

const workbook = new Workbook();
workbook.setCellValue('Sheet1', 'A1', 'Name');
workbook.setCellValue('Sheet1', 'B1', 42);

const bytes: Uint8Array = workbook.writeBufferSync();
const reopened = Workbook.openBufferSync(bytes);
console.log(reopened.getCellValue('Sheet1', 'B1')); // 42
~~~~

The first import of `@sheetkit/browser` downloads and compiles `sheetkit.wasm`,
and every module that imports it waits until loading completes. Importing any
export from the package loads the module, including `SheetData`, which only
decodes buffers.


Opening and downloading files
-----------------------------

In a browser, workbooks usually arrive and leave as byte arrays. Read a file
chosen by the user with `<input type="file">`:

~~~~ ts
import { Workbook } from '@sheetkit/browser';

const input = document.querySelector<HTMLInputElement>('input[type=file]');

input?.addEventListener('change', async () => {
  const file = input.files?.[0];

  if (file === undefined) return;

  const workbook = Workbook.openBufferSync(new Uint8Array(await file.arrayBuffer()));
  console.log(workbook.sheetNames);
});
~~~~

You can also fetch a workbook over HTTP:

~~~~ ts
const response = await fetch('/reports/sales.xlsx');
const workbook = Workbook.openBufferSync(new Uint8Array(await response.arrayBuffer()));
~~~~

To trigger a file download, wrap the output bytes in a `Blob` and click a
temporary anchor link:

~~~~ ts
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
~~~~

`new Uint8Array(bytes)` copies the bytes into a fresh `ArrayBuffer`, which the
TypeScript DOM types require for a `BlobPart`.


Paths and the in-memory file system
-----------------------------------

Browsers have no local disk access. Path-based calls such as
`Workbook.openSync(path)`, `Workbook.open(path)`, and `workbook.saveSync(path)`
resolve against an in-memory file system owned by the module. Use the exported
`files` helper to move bytes into and out of it:

~~~~ ts
import { files, Workbook } from '@sheetkit/browser';

files.write('/input.xlsx', bytes);

const workbook = Workbook.openSync('/input.xlsx');
workbook.saveSync('/output.xlsx');

const output: Uint8Array = files.read('/output.xlsx');

console.log(files.exists('/output.xlsx'), files.list('/'));
files.remove('/input.xlsx');
~~~~

The `files` helper provides five operations:

| Method                    | Behavior                                         |
| ------------------------- | ------------------------------------------------ |
| `files.write(path, data)` | Create or replace the file at `path` with `data` |
| `files.read(path)`        | Return a copy of the bytes at `path`             |
| `files.remove(path)`      | Delete the file at `path`                        |
| `files.list(directory)`   | Return entry names in `directory`                |
| `files.exists(path)`      | Return whether `path` exists                     |

Files stay in memory until removed, so delete files you no longer need. Buffer
methods (`openBufferSync`, `openBuffer`, `writeBufferSync`, `writeBuffer`) do
not touch the in-memory file system. Features that spool temporary data, such
as a stream writer, write temporary files under `/tmp` in this file system.


Configuring the module
----------------------

Options such as the module URL, the time zone for `NOW()` and `TODAY()`, and
the memory ceiling are fixed when the module loads. Call `configure` from
`@sheetkit/browser/configure` before the first import of `@sheetkit/browser`,
using a dynamic `import()`:

~~~~ ts
import { configure } from '@sheetkit/browser/configure';

configure({
  wasm: new URL('/static/sheetkit.wasm', location.href),
  timeZone: 'Europe/Berlin',
});

const { Workbook } = await import('@sheetkit/browser');
~~~~

`configure` throws once the module has started loading. Any static
`import ... from '@sheetkit/browser'` in the module graph runs before your
top-level statements and loads the module with defaults.

The table below lists every option accepted by `configure`:

| Option               | Default                                                                                            | Meaning                                                                                                                                                                                          |
| -------------------- | -------------------------------------------------------------------------------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------ |
| `wasm`               | `sheetkit.wasm` next to the package entry                                                          | Module source: a `URL`, a `Response` or promise of one (such as `fetch(...)`), bytes as any `BufferSource` (including cross-realm buffers), or a `WebAssembly.Module` compiled in the same realm |
| `timeZone`           | Browser time zone from `Intl.DateTimeFormat().resolvedOptions().timeZone`, or `UTC` if unavailable | IANA time zone used by `NOW()` and `TODAY()`                                                                                                                                                     |
| `maximumMemoryPages` | `65536` (4 GiB)                                                                                    | Upper bound of linear memory in 64 KiB pages                                                                                                                                                     |
| `debug`              | `false`                                                                                            | Print trap panic messages to `console.error` (messages can quote workbook content)                                                                                                               |
| `fileSystem`         | New in-memory file system                                                                          | Synchronous file system used to resolve path arguments                                                                                                                                           |
| `tempDirectory`      | `/tmp`                                                                                             | Directory for temporary spool files (created if missing)                                                                                                                                         |

To self-host `sheetkit.wasm` or serve it from a CDN, pass its URL as `wasm`.
Serve `.wasm` files with `Content-Type: application/wasm` so the browser can
compile the module while downloading. Any other header value, including
parameters such as `; charset=binary`, forces the loader to download the full
file before compiling.


Running in a Web Worker
-----------------------

Every SheetKit call runs to completion on the calling thread, including methods
that return a promise (`open`, `openBuffer`, `openWithPassword`,
`openBufferWithPassword`, `save`, `saveWithPassword`, and `writeBuffer`).
Opening or saving a large workbook on the main thread blocks rendering until
the operation finishes. To keep pages responsive, import `@sheetkit/browser`
only inside a module Web Worker and exchange bytes or plain data with the main
thread.

The package finishes loading WebAssembly before the rest of the worker script
runs, and messages posted before the worker assigns `onmessage` are dropped.
Have the worker post a ready signal first:

~~~~ ts
// worker.ts
import { SheetData, Workbook } from '@sheetkit/browser';

self.onmessage = (event: MessageEvent<ArrayBuffer>) => {
  const workbook = Workbook.openBufferSync(new Uint8Array(event.data));
  const sheet = new SheetData(workbook.getRowsBufferV2(workbook.sheetNames[0]));

  self.postMessage({ rows: sheet.rowCount, firstRow: sheet.getRow(sheet.minRow) });
};

self.postMessage('ready');
~~~~

In the main thread, wait for `'ready'` before transferring the `ArrayBuffer`:

~~~~ ts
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
~~~~

The main thread never imports `@sheetkit/browser` and never loads the
WebAssembly binary. Passing `[bytes]` as the transfer list in `postMessage`
moves the `ArrayBuffer` without copying.

WebKit and Safari give module workers smaller call stacks than main-thread
pages, which bounds recursive formula evaluation. In a Safari module worker,
the deepest allowed formula chain uses up to 78% of the stack, compared to at
most about 6% on a page. See
[Formula evaluation depth is capped on WebAssembly](./known-limitations.md#formula-evaluation-depth-is-capped-on-webassembly).


Bundlers
--------

`@sheetkit/browser` uses ESM with top-level `await` and resolves
`sheetkit.wasm` via `new URL('./sheetkit.wasm', import.meta.url)`. Your bundler
must preserve top-level `await` and emit `sheetkit.wasm` as an asset. Only Vite
8 has been tested.

With Vite 8, main-thread pages require no configuration. Workers require the ES
worker format because the default `iife` format rejects top-level `await`:

~~~~ js
// vite.config.js
export default {
  worker: { format: 'es' },
};
~~~~


Content Security Policy
-----------------------

Pages whose Content Security Policy restricts `script-src` must allow
WebAssembly compilation with `'wasm-unsafe-eval'`:

~~~~ text
Content-Security-Policy: script-src 'self' 'wasm-unsafe-eval'
~~~~

This is the standard browser requirement for WebAssembly modules; SheetKit has
not been tested separately under a CSP.


Size and performance
--------------------

Bundle sizes vary between releases. The timings below were measured on an Apple
M4 Pro, comparing WebAssembly in headless Chromium against native
`@sheetkit/node` on Node.js (median of four runs after one warm-up). Treat
these numbers as order-of-magnitude references; hardware, browser engines, and
workbooks differ.

The package assets have the following sizes:

| Asset                                                                          | Size                                                           |
| ------------------------------------------------------------------------------ | -------------------------------------------------------------- |
| `sheetkit.wasm`                                                                | 11.4 MB raw, 3.1 MB with `gzip -9`, 1.6 MB with `brotli -q 11` |
| Package and runtime JavaScript (`examples/web` worker chunk built with Vite 8) | 644 kB raw, 167 kB with `gzip -9`                              |

On a generated 100,000-row by 8-column workbook of numbers and strings (4.4 MB):

| Operation                                  | WebAssembly | Native |
| ------------------------------------------ | ----------- | ------ |
| `Workbook.openBufferSync`                  | 24 ms       | 16 ms  |
| First `getRowsBufferV2` (parses the sheet) | 400 ms      | 240 ms |
| `getRowsBufferV2` on the parsed sheet      | 19 ms       | 10 ms  |
| `getRows` on the parsed sheet              | 46 ms       | 40 ms  |
| `writeBufferSync`                          | 70 ms       | 55 ms  |

In single runs on Safari on the same machine using the 100,000-row by 10-column
`scale-100k.xlsx` benchmark fixture (7.58 MB), opening took 72 ms, the first
`getRowsBufferV2` took 540 ms, and `writeBufferSync` took 219 ms.

By default (`readMode: 'lazy'`), opening a workbook skips parsing sheets until
they are first read, which accounts for most of the total read time in both
builds. `getRows` decodes the `getRowsBufferV2` buffer into one JavaScript
object per cell. For large sheets, read with `getRowsBufferV2` and wrap the
buffer in `SheetData` to access cells on demand instead of allocating an object
per cell on the JavaScript heap.


Memory
------

The module allocates a WebAssembly linear memory starting at 64 MiB and growing
up to 4 GiB. Set `maximumMemoryPages` to lower that cap (one page is 64 KiB, so
`16_384` pages equals 1 GiB). Linear memory never shrinks while the module
stays loaded, and a browser may refuse to grow it before reaching the cap.

If an operation exhausts memory, it traps and disables the module instance (see
below). Workbook bytes, files in the in-memory file system, and working native
data all share linear memory, whereas JavaScript objects returned by `getRows`
and similar methods live on the JavaScript heap.


Differences from `@sheetkit/node`
---------------------------------

The browser build differs from `@sheetkit/node` in eight ways:

 -  **Single thread.** Promise-returning methods finish their work on the
    calling thread before settling. Run SheetKit in a Web Worker to keep pages
    responsive.
 -  **Bytes are `Uint8Array`.** Methods accepting or returning bytes use plain
    `Uint8Array` instead of `Buffer`; the exported `Bytes` type is `Uint8Array`
    here and `Buffer` in `@sheetkit/node`.
 -  **Paths are in memory.** `open(path)`, `save(path)`, and other path methods
    resolve inside the in-memory file system exposed via `files`.
 -  **A trap disables the module.** Rust panics cannot be caught in WebAssembly
    and trap instead. After a trap or stack exhaustion, every later call on
    that module instance throws an error with `code: 'GenericFailure'`. Discard
    held workbooks and reload the page or worker. On Node.js, a panic fails
    only that single call.
 -  **Shallower formula evaluation.** `evaluateFormula` on a long chain of
    formula cells stops with a `nesting_depth` resource-limit error (limit
    2,600) where Node.js succeeds; `calculateAll` is unaffected. See
    [Formula evaluation depth is capped on WebAssembly](./known-limitations.md#formula-evaluation-depth-is-capped-on-webassembly).
 -  **Proxies are not rejected.** `fromJSON` on Node.js rejects a `Proxy`
    passed as a row; a browser cannot detect a `Proxy`, so the browser build
    reads through its traps.
 -  **Time zone.** `NOW()` and `TODAY()` use the browser's `Intl` time zone (or
    the `timeZone` passed to `configure`) instead of `TZ` and the OS setting.
 -  **Memory.** Linear memory is capped at 4 GiB, as described above.

These differences are also summarized in
[Known Limitations](./known-limitations.md#webassembly-and-browser-build).
