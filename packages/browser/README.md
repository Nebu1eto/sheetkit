@sheetkit/browser
=================

SheetKit for browsers and Web Workers. It exposes the same API as
`@sheetkit/node` and runs on the WebAssembly build of the SheetKit binding
(`@sheetkit/wasm`), which it installs as a dependency.


Install
-------

Install the package with npm:

~~~~ bash
npm install @sheetkit/browser
~~~~


Usage
-----

Create a workbook in memory, serialize it to a `Uint8Array`, and open it again:

~~~~ ts
import { Workbook } from '@sheetkit/browser';

const workbook = new Workbook();
workbook.setCellValue('Sheet1', 'A1', 'hello');

const bytes = workbook.writeBufferSync(); // Uint8Array
const reopened = Workbook.openBufferSync(bytes);
~~~~

The package entry point loads and compiles the WebAssembly binary with top-level
`await` on first import, so importing files wait until initialization completes.


Configuring the module
----------------------

Options such as the WebAssembly URL, the time zone for `NOW()` and `TODAY()`,
and the memory limit are fixed at load time. Call `configure` from
`@sheetkit/browser/configure` first, then load `@sheetkit/browser` with a
dynamic `import()`:

~~~~ ts
import { configure } from '@sheetkit/browser/configure';

configure({ timeZone: 'Europe/Berlin', maximumMemoryPages: 16_384 });

const { Workbook } = await import('@sheetkit/browser');
~~~~

`configure` throws an error once `@sheetkit/browser` has started loading.


Files
-----

Path arguments such as `Workbook.openSync(path)` and `workbook.saveSync(path)`
resolve in an in-memory file system scoped to the WebAssembly instance. Use
`files` to move bytes in and out of it:

~~~~ ts
import { files, Workbook } from '@sheetkit/browser';

// `file` is a browser File or Blob, such as from an <input type="file">.
files.write('/input.xlsx', new Uint8Array(await file.arrayBuffer()));

const workbook = Workbook.openSync('/input.xlsx');
workbook.saveSync('/output.xlsx');

const output = files.read('/output.xlsx');
files.remove('/input.xlsx');
~~~~

`files` also provides `exists(path)` and `list(directory)`. The buffer
methods (`openBufferSync`, `writeBufferSync`) need no file system at all.


Running in a Web Worker
-----------------------

Every call runs to completion on the calling thread, including methods that
return a promise. Opening or saving a large workbook on the main thread blocks
rendering until the call finishes. Import the package in a module Web Worker
and pass byte arrays between the worker and the page instead.

WebKit and Safari also allocate a smaller call stack in module workers than on
the main thread, which caps deep formula evaluation; see
[Known Limitations].

Top-level `await` finishes loading the WebAssembly binary before the rest of
the worker script executes, so messages posted before `onmessage` is registered
are lost. Have the worker signal when it is ready:

~~~~ ts
// worker.ts
import { Workbook } from '@sheetkit/browser';

self.onmessage = (event: MessageEvent<Uint8Array>) => {
  const rows = Workbook.openBufferSync(event.data).getRows('Sheet1');
  self.postMessage(rows);
};

self.postMessage('ready');
~~~~

~~~~ ts
// main.ts
const worker = new Worker(new URL('./worker.ts', import.meta.url), { type: 'module' });

worker.onmessage = (event) => {
  if (event.data === 'ready') worker.postMessage(bytes);
  else console.log(event.data);
};
~~~~

[Known Limitations]: https://sheetkit.dev/guide/known-limitations#formula-evaluation-depth-is-capped-on-webassembly


Bundlers
--------

The package is ESM with top-level `await`, and it locates `sheetkit.wasm`
with `new URL('./sheetkit.wasm', import.meta.url)`. A bundler has to keep
top-level `await` and emit the referenced file as an asset.

Vite 8 needs no configuration for pages: `vite build` emits the module as
an asset, and the dev server's dependency pre-bundling rewrites the URL to
the installed file, so `optimizeDeps.exclude` is not required. Workers need
the ES worker format, because the default `iife` format rejects top-level
`await`:

~~~~ js
// vite.config.js
export default {
  worker: { format: 'es' },
};
~~~~

The production build emits the WebAssembly binary as an 11.4 MB asset (3.1 MB
with `gzip -9`), plus about 644 kB of JavaScript (167 kB with `gzip -9`) for the
package and its runtime. Serve `.wasm` files with an exact
`Content-Type: application/wasm` header (no parameters) so the browser can
stream-compile them during download. The module needs no cross-origin isolation
(COOP/COEP headers).

To load the module from elsewhere, such as a CDN, pass its URL as `wasm`
to `configure`.


Differences from @sheetkit/node
-------------------------------

`@sheetkit/browser` differs from `@sheetkit/node` in the following ways:

 -  Execution is single-threaded. Asynchronous methods (`Workbook.open`,
    `Workbook.openBuffer`, `save`, `writeBuffer`, and the password variants)
    run synchronously on the calling thread and return a settled promise.
 -  Bytes are plain `Uint8Array` values rather than `Buffer`.
 -  A trap inside the WebAssembly instance, such as an internal panic or
    call-stack exhaustion, disables the instance so every later call throws an
    error with code `GenericFailure`. Discard existing workbooks and reload the
    page or worker to recover.
 -  One formula that nests operators and functions deeply, such as
    `1+SUM(1+SUM(...))` beyond 55 levels, stops with a `nesting_depth`
    resource-limit error where `@sheetkit/node` returns a value. Chains of
    formula cells can have any length. See [Known Limitations].
 -  `workbook.fromJSON` cannot detect a `Proxy` in the browser, so it does not
    reject proxy rows up front as `@sheetkit/node` does.
 -  Paths resolve in the in-memory file system described above, not on disk.
