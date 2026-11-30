# @sheetkit/wasm

The SheetKit binding compiled to WebAssembly (`wasm32-wasip1`, single-threaded) and loaded through [emnapi](https://github.com/toyobayashi/emnapi). It is built from the same Rust crate as `@sheetkit/node`.

Most users want [`@sheetkit/browser`](https://www.npmjs.com/package/@sheetkit/browser), which installs this package and puts the `@sheetkit/node` API on top of it. Use this package directly only to load the low-level binding yourself, for example to run several independent instances.

## Loading the module

```ts
import { instantiate } from '@sheetkit/wasm/loader';

const { binding, files } = await instantiate({ timeZone: 'UTC' });

const workbook = new binding.Workbook();
workbook.setCellValue('Sheet1', 'A1', 'hello');
files.write('/hello.xlsx', workbook.writeBufferSync());
```

`instantiate(options)` compiles and instantiates the module and resolves to `{ binding, files }`: `binding` holds the binding classes (`Workbook`, `JsStreamWriter`, `NativeSheetStreamReader`), and `files` reads and writes the instance's file system (`read`, `write`, `remove`, `list`, `exists`). Each call creates an independent instance with its own memory and file system. A trap in any call, such as a Rust panic or an exhausted call stack, makes every later call on that instance throw an error with `code: 'GenericFailure'`.

| Option | Default | Meaning |
| --- | --- | --- |
| `wasm` | `sheetkit.wasm` next to the loader | A `URL`, a `Response` or a promise of one, the bytes as any `BufferSource` (also one from another realm), or a `WebAssembly.Module` compiled in the same realm |
| `timeZone` | The host zone from `Intl`; UTC when it has none | IANA time zone of `NOW()` and `TODAY()` |
| `maximumMemoryPages` | `65536` (4 GiB) | Upper bound of linear memory in 64 KiB pages; memory starts at 64 MiB |
| `debug` | `false` | Print the panic message of a trap to `console.error`. It can quote file content |
| `fileSystem` | A new in-memory file system | Synchronous file system that paths resolve in, such as `node:fs`. The loader passes WASI's open flags in the values the file system's `constants` define, and in Linux values for flags it does not define, so `node:fs` works on macOS and Linux and the in-memory default on every host; Windows is handled by the same translation but has never run on a real Windows host. The file system is used through a view that replaces only `openSync`, so class instances, frozen objects, and proxies work; the view is not a full copy, so code that enumerates its members sees none |
| `tempDirectory` | `/tmp` | Directory for temporary spool files; created when missing |

The package entry (`@sheetkit/wasm`) exports the binding classes of a default instance, loaded with top-level `await` on first import. `@sheetkit/wasm/configure` sets that instance's options before the first import, and `@sheetkit/wasm/files` exposes its file system.

## Pre-release dependencies

The runtime glue depends on three packages pinned to exact versions, two of them pre-releases: `@emnapi/core` and `@emnapi/runtime` `2.0.0-beta.3`, with `@napi-rs/wasm-runtime` `1.2.7`. Fixes in later releases of them reach users only through a SheetKit release.

See the [browser guide](https://sheetkit.dev/guide/browser) for bundling, Web Workers, and the differences from `@sheetkit/node`.
