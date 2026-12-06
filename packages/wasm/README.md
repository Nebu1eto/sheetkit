@sheetkit/wasm
==============

The SheetKit binding compiled to WebAssembly (`wasm32-wasip1`, single-threaded)
and loaded through [emnapi]. It is built from the same Rust crate as
`@sheetkit/node`.

Most users want [`@sheetkit/browser`], which installs this package and puts the
`@sheetkit/node` API on top of it. Use this package directly only to load the
low-level binding yourself, for example to run several independent instances.

[emnapi]: https://github.com/toyobayashi/emnapi
[`@sheetkit/browser`]: https://www.npmjs.com/package/@sheetkit/browser


Loading the module
------------------

Call `instantiate` to compile and initialize an independent WebAssembly
instance:

~~~~ ts
import { instantiate } from '@sheetkit/wasm/loader';

const { binding, files } = await instantiate({ timeZone: 'UTC' });

const workbook = new binding.Workbook();
workbook.setCellValue('Sheet1', 'A1', 'hello');
files.write('/hello.xlsx', workbook.writeBufferSync());
~~~~

`instantiate(options)` compiles and instantiates the WebAssembly module,
resolving to `{ binding, files }`. `binding` exposes the binding classes
(`Workbook`, `JsStreamWriter`, `NativeSheetStreamReader`), and `files` reads
and writes the instance's file system (`read`, `write`, `remove`, `list`,
`exists`). Each call creates an independent instance with its own linear memory
and file system. A trap in any call, such as a Rust panic or an exhausted call
stack, disables that instance so every later call throws an error with
`code: 'GenericFailure'`.

The `options` object accepts the following fields:

| Option               | Default                                            | Meaning                                                                                                                                                    |
| -------------------- | -------------------------------------------------- | ---------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `wasm`               | `sheetkit.wasm` next to the loader                 | A `URL`, a `Response` or promise of one, bytes as any `BufferSource` (including cross-realm buffers), or a `WebAssembly.Module` compiled in the same realm |
| `timeZone`           | Host time zone from `Intl`; `UTC` when unavailable | IANA time zone for `NOW()` and `TODAY()`                                                                                                                   |
| `maximumMemoryPages` | `65536` (4 GiB)                                    | Upper bound of linear memory in 64 KiB pages; memory starts at 64 MiB                                                                                      |
| `debug`              | `false`                                            | Print a trap's panic message to `console.error` (may quote file content)                                                                                   |
| `fileSystem`         | A new in-memory file system                        | Synchronous file system used to resolve path arguments (such as `node:fs`)                                                                                 |
| `tempDirectory`      | `/tmp`                                             | Directory for temporary spool files; created when missing                                                                                                  |

### Custom `fileSystem` behavior

The loader translates WASI open flags into the values defined by the file
system's `constants` object, falling back to Linux values for any flag not
defined there. That makes `node:fs` work on macOS and Linux, and the default
in-memory file system work on every host. Windows uses the same translation,
though it has not been tested on a real Windows host.

The loader wraps the file system in a view that replaces only `openSync`, so
class instances, frozen objects, and proxies all work. Because the view is not
a full copy, code that enumerates its own properties sees none.

The package entry (`@sheetkit/wasm`) exports the binding classes of a default
instance, loaded with top-level `await` on first import.
`@sheetkit/wasm/configure` sets that instance's options before the first
import, and `@sheetkit/wasm/files` exposes its file system.


Pre-release dependencies
------------------------

The runtime glue depends on three packages pinned to exact versions, two of
them pre-releases: `@emnapi/core` and `@emnapi/runtime` `2.0.0-beta.3`, with
`@napi-rs/wasm-runtime` `1.2.7`. Fixes in newer releases of those packages
reach applications only through an updated SheetKit release.

See the [browser guide] for bundling, Web Workers, and the differences from
`@sheetkit/node`.

[browser guide]: https://sheetkit.dev/guide/browser
