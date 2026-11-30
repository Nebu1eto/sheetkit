# @sheetkit/browser

SheetKit for browsers and Web Workers. It exposes the same API as
`@sheetkit/node` and runs on the WebAssembly build of the SheetKit binding
(`@sheetkit/wasm`), which it installs as a dependency.

## Install

```bash
npm install @sheetkit/browser
```

## Usage

```ts
import { Workbook } from '@sheetkit/browser';

const workbook = new Workbook();
workbook.setCellValue('Sheet1', 'A1', 'hello');

const bytes = workbook.writeBufferSync(); // Uint8Array
const reopened = Workbook.openBufferSync(bytes);
```

The entry loads and compiles the WebAssembly module with top-level `await`
when it is first imported, so every module that imports it waits for the
module to load.

## Configuring the module

Options such as the module URL, the time zone of `NOW()` and `TODAY()`, or
the memory limit are fixed when the module loads. Set them through
`@sheetkit/browser/configure` before the first import of the entry, which
then has to be a dynamic `import()`:

```ts
import { configure } from '@sheetkit/browser/configure';

configure({ timeZone: 'Europe/Berlin', maximumMemoryPages: 16_384 });

const { Workbook } = await import('@sheetkit/browser');
```

`configure` throws once the entry has started loading.

## Files

Path arguments such as `Workbook.openSync(path)` and `workbook.saveSync(path)`
resolve in an in-memory file system that belongs to the module. `files`
moves bytes in and out of it:

```ts
import { files, Workbook } from '@sheetkit/browser';

files.write('/input.xlsx', new Uint8Array(await file.arrayBuffer()));

const workbook = Workbook.openSync('/input.xlsx');
workbook.saveSync('/output.xlsx');

const output = files.read('/output.xlsx');
files.remove('/input.xlsx');
```

`files` also provides `exists(path)` and `list(directory)`. The buffer
methods (`openBufferSync`, `writeBufferSync`) need no file system at all.

## Running in a Web Worker

Every call runs to completion on the calling thread, including the methods
that return a promise. Opening or saving a large workbook on the main thread
blocks rendering for that long. Import the package in a module worker and
exchange bytes with the page instead.
A module worker is also where WebKit and Safari give the engine the
smallest call stack measured, which bounds formula evaluation; see
[Known Limitations](https://sheetkit.dev/guide/known-limitations#formula-evaluation-depth-is-capped-on-webassembly).

The entry finishes loading the module before the rest of the worker script
runs, and messages that arrive before `onmessage` is set are lost. Let the
worker announce when it is ready:

```ts
// worker.ts
import { Workbook } from '@sheetkit/browser';

self.onmessage = (event: MessageEvent<Uint8Array>) => {
  const rows = Workbook.openBufferSync(event.data).getRows('Sheet1');
  self.postMessage(rows);
};

self.postMessage('ready');
```

```ts
// main.ts
const worker = new Worker(new URL('./worker.ts', import.meta.url), { type: 'module' });

worker.onmessage = (event) => {
  if (event.data === 'ready') worker.postMessage(bytes);
  else console.log(event.data);
};
```

## Bundlers

The package is ESM with top-level `await`, and it locates `sheetkit.wasm`
with `new URL('./sheetkit.wasm', import.meta.url)`. A bundler has to keep
top-level `await` and emit the referenced file as an asset.

Vite 8 needs no configuration for pages: `vite build` emits the module as
an asset, and the dev server's dependency pre-bundling rewrites the URL to
the installed file, so `optimizeDeps.exclude` is not required. Workers need
the ES worker format, because the default `iife` format rejects top-level
`await`:

```js
// vite.config.js
export default {
  worker: { format: 'es' },
};
```

The production build emits the module as an 11.4 MB asset (3.1 MB with
`gzip -9`), plus about 644 kB of JavaScript (167 kB with `gzip -9`) for the
package and its runtime. Serve `.wasm` files with the `Content-Type` exactly
`application/wasm`, without parameters, so the browser compiles them while
they download. The module needs no cross-origin isolation
(COOP/COEP headers).

To load the module from elsewhere, such as a CDN, pass its URL as `wasm`
to `configure`.

## Differences from @sheetkit/node

- Single-threaded. The asynchronous methods (`Workbook.open`,
  `Workbook.openBuffer`, `save`, `writeBuffer`, and the password variants)
  run synchronously on the calling thread and return a settled promise.
- Bytes are plain `Uint8Array` values rather than `Buffer`.
- A trap inside the module, such as an internal panic or call stack
  exhaustion, disables the module: every later call throws an error with
  code `GenericFailure`. Discard the workbooks it holds and reload the page
  or worker to recover.
- `evaluateFormula` on a long chain of formula cells can stop with a
  `nesting_depth` resource-limit error where `@sheetkit/node` returns a
  value; `calculateAll` is not affected. See
  [Known Limitations](https://sheetkit.dev/guide/known-limitations#formula-evaluation-depth-is-capped-on-webassembly).
- `workbook.fromJSON` cannot detect a `Proxy` in the browser, so it does not
  reject proxy rows up front as `@sheetkit/node` does.
- Paths resolve in the in-memory file system described above, not on disk.
