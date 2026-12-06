Migration Guide: Async-First Lazy-Open
======================================

This guide covers the behavioral changes and new APIs introduced by the
async-first lazy-open refactor in the Node.js (`@sheetkit/node`) package. The
Rust crate API is not affected.

This guide applies when migrating from versions before `0.5.0` to `0.5.0` or
later. For subsequent major changes, see
[Migrating from 0.5.1 to 1.0](./migration-v1.md) and
[Migrating to 1.1](./migration-v1-1.md).


Summary of changes
------------------

### Breaking changes

1.  **Default read mode changed**: `Workbook.open()` defaults to
    `readMode: 'lazy'` instead of parsing every sheet during open.
2.  **Auxiliary parts deferred by default**: Auxiliary parts such as comments,
    charts, and images load on first access (`auxParts: 'deferred'`) instead of
    during open.
3.  **`parseMode` deprecated**: `readMode` (`'eager' | 'lazy' | 'stream'`)
    replaces `parseMode` (`'full' | 'readfast'`). Passing `parseMode` without
    `readMode` still falls back to the matching read mode, so update existing
    callers to `readMode`.

### New APIs

1.  `ReadMode` (`'eager' | 'lazy' | 'stream'`) and `AuxParts`
    (`'eager' | 'deferred'`) types.
2.  Extended `OpenOptions` interface with `readMode`, `auxParts`, `sheets`, and
    `sheetRows`.
3.  `Workbook.openSheetReader(sheet, opts?)`: async forward-streaming
    alternative to `getRowsIterator()` that returns a `SheetStreamReader` with
    `for await...of` support.
4.  `getRowsBufferV2(sheet)`: v2 raw buffer with inline strings for incremental
    decoding.

`getRowsIterator()` still exists and works as before; `openSheetReader()` is
the new forward-streaming alternative with bounded memory.


ReadMode mapping
----------------

The table below maps legacy `parseMode` values to the new `readMode` values and
summarizes how each mode opens a workbook.

| Old (`parseMode`) | New (`readMode`) | Behavior                                                                                                                                                                                   |
| ----------------- | ---------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------ |
| `'full'`          | `'eager'`        | Parses all sheets and auxiliary parts during open, matching the previous default behavior.                                                                                                 |
| `'readfast'`      | `'lazy'`         | Parses only the ZIP index and metadata during open. Sheet XML parses on first access (for example, `getRows()`).                                                                           |
| (no equivalent)   | `'stream'`       | Uses the same open-path behavior as `'lazy'` (deferred sheet loading and skipped eager auxiliary parsing), paired with `openSheetReader()` for forward-only streaming with bounded memory. |

### Before (v0.4)

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = await Workbook.open('large.xlsx', {
  parseMode: 'readfast',
  sheetRows: 1000,
});
~~~~

### After (v0.5)

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = await Workbook.open('large.xlsx', {
  readMode: 'lazy',
  sheetRows: 1000,
});
~~~~

If you used `parseMode: 'full'` or omitted `parseMode`, the matching behavior
is `readMode: 'eager'`. Consider switching to `readMode: 'lazy'` to reduce open
latency and memory usage. Lazy mode loads sheets automatically on demand, so
most existing code works without further changes.


OpenOptions changes
-------------------

The typed `OpenOptions` interface introduces `readMode` and `auxParts`
alongside the existing filtering and archive options.

~~~~ typescript
interface OpenOptions {
  readMode?: 'lazy' | 'stream' | 'eager'; // default: 'lazy'
  auxParts?: 'deferred' | 'eager';        // default: 'deferred'
  sheets?: string[];
  sheetRows?: number;
  maxUnzipSize?: number;
  maxZipEntries?: number;
}
~~~~

Key differences from the legacy `JsOpenOptions`:

 -  `parseMode` is deprecated. Use `readMode` instead; when `readMode` is
    omitted, `parseMode: 'full'` falls back to `'eager'` and
    `parseMode: 'readfast'` falls back to `'lazy'`.
 -  `auxParts` is new. It controls whether comments, charts, images, and other
    auxiliary parts parse during open (`'eager'`) or load automatically on
    demand (`'deferred'`).
 -  Existing `JsOpenOptions` fields (`sheets`, `sheetRows`, `maxUnzipSize`,
    `maxZipEntries`) continue to work unchanged.

### AuxParts policy

When `auxParts` is `'deferred'` (the default), SheetKit skips parsing auxiliary
parts such as comments, charts, images, and pivot tables during `open()`. It
loads each part on demand the first time you call a method that needs it, such
as `getComments()` or `getPivotTables()`.

This reduces open latency and memory usage for workloads that read only cell
data.

~~~~ typescript
import { Workbook } from '@sheetkit/node';

// Deferred (default): comments are not parsed during open
const wb = await Workbook.open('report.xlsx');
// Comments load on first access:
const comments = wb.getComments('Sheet1');

// Eager: all parts parse during open (previous behavior)
const wb2 = await Workbook.open('report.xlsx', { auxParts: 'eager' });
~~~~


Streaming reader migration
--------------------------

### Existing: `getRowsIterator()`

`getRowsIterator()` remains supported, but as a synchronous generator it
materializes the sheet buffer first and then yields rows one at a time. That
reduces peak JavaScript object count, not peak Rust memory.

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = Workbook.openSync('large.xlsx');
for (const row of wb.getRowsIterator('Sheet1')) {
  process(row);
}
~~~~

### New alternative: `openSheetReader()`

`openSheetReader()` returns a `SheetStreamReader` that reads rows in batches
directly from the ZIP entry without materializing the entire sheet. Memory
usage stays bounded by the batch size.

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = await Workbook.open('large.xlsx', { readMode: 'stream' });
const reader = await wb.openSheetReader('Sheet1', { batchSize: 500 });

for await (const batch of reader) {
  for (const row of batch) {
    process(row);
  }
}
~~~~

Key differences from `getRowsIterator()`:

 -  `openSheetReader()` is async and returns a `SheetStreamReader`.
 -  The reader implements the async iterator protocol (`for await...of`).
 -  Each iteration yields an array of rows (a batch) rather than a single row.
 -  Memory usage is bounded because only one batch of rows resides in memory at
    a time.
 -  Call `await reader.close()` to release resources early, or let the
    `for await` loop close the reader when finished.

### Manual batch control

Use `reader.next()` when you need to vary the batch size per read or exit early
outside a `for await` loop.

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = await Workbook.open('large.xlsx', { readMode: 'stream' });
const reader = await wb.openSheetReader('Sheet1');

while (true) {
  const batch = await reader.next(1000); // custom batch size per call
  if (batch === null) break;
  for (const row of batch) {
    process(row);
  }
}

await reader.close();
~~~~


Raw buffer V2
-------------

`getRowsBufferV2()` produces a v2 binary buffer that inlines string data
instead of using a separate global string table. This lets custom decoders read
rows incrementally without materializing all strings up front.

The v1 format (`getRowsBuffer()`) remains available and fully supported.

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = await Workbook.open('report.xlsx');

// V1 (unchanged)
const bufV1 = wb.getRowsBuffer('Sheet1');

// V2 (new): inline strings for incremental decoders
const bufV2 = wb.getRowsBufferV2('Sheet1');
~~~~

Use v2 when building custom streaming decoders or decoding rows incrementally.
For most workloads, higher-level APIs (`getRows()`, `getRowsRaw()`, and
`SheetData`) select the format automatically.


Copy-on-write save
------------------

Workbooks opened in `lazy` mode use a copy-on-write save pipeline. When you
save a lazy-opened workbook after editing only a subset of sheets, SheetKit
copies unchanged sheet XML directly from the original ZIP entry without parsing
or re-serializing it.

~~~~ typescript
import { Workbook } from '@sheetkit/node';

// Open a large workbook, modify one sheet, and save
const wb = await Workbook.open('100-sheets.xlsx');
wb.setCellValue('Sheet1', 'A1', 'Updated');
await wb.save('output.xlsx');
// Only Sheet1 is re-serialized; the other 99 sheets are copied as-is.
~~~~

Copy-on-write tracking runs automatically via per-sheet dirty flags and
requires no code changes.


Full migration checklist
------------------------

1.  Replace `parseMode: 'full'` with `readMode: 'eager'`, or remove it to use
    the default `'lazy'` mode.
2.  Replace `parseMode: 'readfast'` with `readMode: 'lazy'`.
3.  Switch from `getRowsIterator()` to `openSheetReader()` with async iteration
    where you want bounded-memory streaming.
4.  Add `auxParts: 'eager'` to your open options if your code expects all
    auxiliary parts to parse during open.
5.  Verify that cell-access methods still behave as expected, since lazy mode
    loads sheets automatically on demand.
6.  Use `readMode: 'stream'` with `openSheetReader()` for large files where
    random cell access is unnecessary.


Compatibility notes
-------------------

 -  `JsOpenOptions` fields (`sheetRows`, `sheets`, `maxUnzipSize`, and
    `maxZipEntries`) continue to work on all open methods. `parseMode` is
    deprecated, and when `readMode` is omitted it still falls back (`'full'` to
    `'eager'`, `'readfast'` to `'lazy'`).
 -  `getRowsIterator()` still exists and works. Prefer `openSheetReader()` for
    new streaming code because it reads forward with bounded memory.
 -  `getRowsBuffer()` (v1) is not deprecated; v1 and v2 formats coexist.
 -  All sync methods (`openSync`, `saveSync`, `openBufferSync`, and
    `writeBufferSync`) continue to work unchanged.
