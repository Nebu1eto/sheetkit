Performance
===========

SheetKit brings native Rust performance to both Rust and Node.js applications.
This page presents benchmark comparisons against SheetKit 1.0.1 and competing
libraries, explains the optimizations behind them, and covers practical
settings for large workbooks.


1.1 compared with 1.0.1                                         {#v1-1-vs-1-0-1}
--------------------------------------------------------------------------------

These figures compare release builds of 1.0.1 and 1.1 on one Apple Silicon Mac.
Runs of the two versions were interleaved, and the 1-minute load average stayed
below 3.0 during every run. They are one machine's measurements, not a
guarantee: other hardware and other data produce different numbers. The tables
further down this page come from separate measurements and are not comparable
with these.

### Rust: reading a large file and writing a generated workbook

Open, Hydrate, and Read rows use `large-data.xlsx` from the Node.js benchmark
fixtures. Build, Save to a buffer, and Save to a file use a workbook generated
in memory with 50,000 rows and 20 columns of numbers and short strings: Build
creates it with `set_cell_value`, and the two save phases write it. Each phase
was timed in 5 interleaved pairs of 15 iterations. The table shows the median
time in milliseconds; a ratio below 1 means 1.1 is faster.

| Phase                                        | Workload              | 1.0.1 (ms) | 1.1 (ms) | 1.1 / 1.0.1 |
| -------------------------------------------- | --------------------- | ---------- | -------- | ----------- |
| Open (read the package and shared strings)   | `large-data.xlsx`     | 70.94      | 41.14    | 0.58        |
| Hydrate (read the worksheets into the model) | `large-data.xlsx`     | 415.36     | 357.43   | 0.86        |
| Read rows (`get_rows` over the sheet)        | `large-data.xlsx`     | 16.05      | 16.21    | 1.01        |
| Build (create the workbook)                  | Generated 50,000 x 20 | 224.18     | 204.99   | 0.91        |
| Save to a buffer (`save_to_buffer`)          | Generated 50,000 x 20 | 770.42     | 653.39   | 0.85        |
| Save to a file                               | Generated 50,000 x 20 | 199.14     | 83.87    | 0.42        |

The Read rows difference is within the run-to-run range: 15.87 to 16.62 ms for
1.0.1 and 15.89 to 16.60 ms for 1.1.

The peak memory (resident set size) of a process that opens `large-data.xlsx`,
builds the generated workbook, and saves it to a file five times fell from 506
MB in 1.0.1 to 229 MB in 1.1. This is the peak of the whole process, not of the
save step alone.

Across the 42 scenarios of the Rust benchmark suite (3 interleaved runs, median
of medians), the median 1.1 / 1.0.1 time ratio is 0.86 and the lowest is 0.63.
Streaming write of 50,000 rows is the only scenario above 1.00, at 1.03.

### Node.js

Each operation ran on 12 fixtures with 30 samples, in 2 runs. For each fixture
and run, the change is the difference in median time from 1.0.1. Median is the
median of these changes, and Range gives the lowest and highest values.
Negative means 1.1 is faster.

| Operation                                         | Median | Range        |
| ------------------------------------------------- | ------ | ------------ |
| Open (`ordinary-open`)                            | -33%   | -46% to +11% |
| Open an encrypted file (`encrypted-open`)         | -64%   | -65% to -64% |
| Evaluate one formula (`scalar-calculation`)       | -8%    | -11% to -6%  |
| Dense traversal (`dense-traversal`)               | -3%    | -15% to +5%  |
| Streaming write with `StreamWriter` (`streaming`) | -7%    | -11% to -4%  |
| CSV output (`output-csv`)                         | -25%   | -48% to +3%  |
| JSON output (`output-json`)                       | -49%   | -70% to -2%  |
| HTML output (`output-html`)                       | -27%   | -43% to -12% |
| SVG output (`output-svg`)                         | -15%   | -22% to -5%  |

 -  **Open**: The largest increases come from small files such as
    `formulas.xlsx` at +11% (0.166 to 0.184 ms in the first run). See
    [Opening small files](#small-file-open).
 -  **Encrypted open**: Every fixture's measurement opens the same file, an
    encrypted copy of the first fixture.
 -  **Dense traversal**: The direction of the change varies between runs.
 -  **SVG output**: Two large fixtures exceed the 64 MiB SVG limit for
    untrusted workbooks in both versions and are excluded from comparison.

### Opening small files                                       {#small-file-open}

In Node.js, opening some very small files takes about 9 to 18 microseconds
longer than in 1.0.1, depending on the measurement. The revision comparison
above measured `formulas.xlsx` at 0.184 ms instead of 0.166 ms (+11%). A
focused measurement in separate processes gave 113.3 microseconds instead of
104.5 microseconds (+8%), while `merged-cells.xlsx`, also small, was nearly
unchanged at 130.8 microseconds instead of 130.3 microseconds.

The cost comes from `quick-xml` 0.42 checking UTF-8 on every XML event and from
the validation checks 1.1 adds while opening a package. It is a fixed cost per
file, spread across the small parts every package has: styles, relationships,
workbook, and theme. Files of about 1,000 rows and larger open faster than in
1.0.1. This validation cost was kept rather than removed by weakening the
checks.

### Repeating the comparison

The Node.js figures come from the revision comparison script;
[`benchmarks/COMPARISON.md`] documents its options and how to read its report.
Run it from a 1.1 checkout. Setting `SHEETKIT_COMPARE_PASSWORD` enables
`encrypted-open`, and `pnpm generate` creates the fixtures if
`benchmarks/node/fixtures` is empty:

~~~~ bash
cd benchmarks/node
SHEETKIT_COMPARE_BASE=v1.0.1 SHEETKIT_COMPARE_SAMPLES=30 \
SHEETKIT_COMPARE_PASSWORD=<password> pnpm bench:compare
~~~~

The Rust suite figures come from `cargo run --release` in `benchmarks/rust`,
run on a checkout of each version. The phase table above has no standalone
script in the repository.

[`benchmarks/COMPARISON.md`]: https://github.com/Nebu1eto/sheetkit/blob/main/benchmarks/COMPARISON.md#comparing-revisions


Benchmark results
-----------------

### Compared with ExcelJS and SheetJS (Node.js)

In the Node.js benchmark suite (`benchmarks/node/RESULTS.md`), SheetKit
finishes representative read and write workloads faster than ExcelJS and
SheetJS:

| Scenario                                        | SheetKit | ExcelJS | SheetJS |
| ----------------------------------------------- | -------- | ------- | ------- |
| Read Large Data (50k rows x 20 cols)            | 455 ms   | 2.80 s  | 1.82 s  |
| Write 50k rows x 20 cols                        | 474 ms   | 2.68 s  | 1.15 s  |
| Buffer round-trip (10k rows)                    | 122 ms   | 511 ms  | 196 ms  |
| Random-access read (1k cells from 50k-row file) | 415 ms   | 2.87 s  | 1.62 s  |

### Compared with Rust Excel libraries

Among the tested pure Rust libraries, SheetKit records the fastest write times
in these workloads. Calamine (read-only) is faster on comparable full-read
workloads, while `edit-xlsx` read numbers require comparability checks:

| Scenario                    | SheetKit | calamine | rust\_xlsxwriter | edit-xlsx |
| --------------------------- | -------- | -------- | ---------------- | --------- |
| Read Large Data (50k rows)  | 416 ms   | 236 ms   | N/A              | 333 ms\*  |
| Write 50k rows x 20 cols    | 472 ms   | N/A      | 491 ms           | 577 ms    |
| Streaming write (50k rows)  | 161 ms   | N/A      | 495 ms           | N/A       |
| Modify 1k cells in 50k file | 637 ms   | N/A      | N/A              | 439 ms    |

\* Results marked with `*` are excluded from the comparison because workload
counts or value probes did not match.

#### Why `edit-xlsx` can show anomalously fast read results

In SpreadsheetML, `fileVersion`, `workbookPr`, and `bookViews` under
`workbook.xml` are optional. However, `edit-xlsx` 0.4.x can treat them as
required during deserialization for some files. When that parse fails, read
flows can fall back to default workbook and worksheet structures, reporting
`rows=0` and `cells=0` with a very short runtime.

To keep comparisons fair, the Rust comparison benchmark requires:

 -  Matching row and cell workload counts across libraries
 -  Sampled value-probe matches at the same coordinates

Results that fail these checks are marked non-comparable and excluded from the
comparison.

### Rust vs Node.js overhead

SheetKit's Node.js bindings stay close to native Rust performance across
typical operations:

| Operation                 | Overhead                                 |
| ------------------------- | ---------------------------------------- |
| Read operations (sync)    | ~1.03x (~3% slower, typical)             |
| Read operations (async)   | ~1.01x (~1% slower, typical)             |
| Bulk value writes         | ~1.0x (0.95x to 1.05x)                   |
| Styled and formula writes | ~1.6x (5k styled rows, 10k formula rows) |
| Streaming write           | 1.93x (93% slower)                       |
| Buffer round-trip         | ~1.13x (13% slower)                      |

### Read performance comparison

The table below compares read times between native Rust and the Node.js binding
across five fixture shapes:

| Scenario                          | Rust   | Node.js | Overhead |
| --------------------------------- | ------ | ------- | -------- |
| Large Data (50k rows x 20 cols)   | 450 ms | 455 ms  | +1%      |
| Heavy Styles (5k rows, formatted) | 24 ms  | 24 ms   | 0%       |
| Multi-Sheet (10 sheets x 5k rows) | 262 ms | 263 ms  | 0%       |
| Formulas (10k rows)               | 27 ms  | 29 ms   | +7%      |
| Strings (20k rows text-heavy)     | 97 ms  | 102 ms  | +5%      |

### Write performance comparison

The table below compares write times between native Rust and the Node.js
binding:

| Scenario               | Rust   | Node.js | Overhead     |
| ---------------------- | ------ | ------- | ------------ |
| 50k rows x 20 cols     | 461 ms | 474 ms  | +3%          |
| 5k styled rows         | 24 ms  | 38 ms   | +58%         |
| 10k rows with formulas | 21 ms  | 34 ms   | +62%         |
| 20k text-heavy rows    | 92 ms  | 87 ms   | -5% (faster) |

Node.js is slightly faster than Rust in the text-heavy write scenario. Ratios
for small scenarios look large because times are rounded to 1 ms.

### Scaling performance

Read performance scales proportionally across file sizes:

| Rows | Rust   | Node.js | Overhead |
| ---- | ------ | ------- | -------- |
| 1k   | 4 ms   | 5 ms    | +25%     |
| 10k  | 45 ms  | 45 ms   | 0%       |
| 100k | 457 ms | 470 ms  | +3%      |

Write performance scales linearly with row count:

| Rows | Rust   | Node.js | Overhead |
| ---- | ------ | ------- | -------- |
| 1k   | 4 ms   | 5 ms    | +25%     |
| 10k  | 43 ms  | 45 ms   | +5%      |
| 50k  | 224 ms | 225 ms  | 0%       |
| 100k | 461 ms | 502 ms  | +9%      |


Optimization techniques
-----------------------

### Raw buffer FFI transfer

SheetKit transfers entire sheets across the Node.js–Rust FFI boundary as
compact binary buffers rather than creating a JavaScript object per cell.
Keeping the FFI boundary coarse-grained lowers object marshaling cost and
reduces allocation and GC pressure in read-heavy paths, while preserving full
TypeScript type safety.

This transfer model improves three areas:

 -  Fewer FFI boundary crossings on sheet reads
 -  Lower memory allocation and GC pressure from per-cell object creation
 -  Full TypeScript type safety through typed decoding

### Internal data structures

SheetKit's internal representation minimizes heap allocations:

 -  **CompactCellRef**: Stores cell references as inline `[u8; 10]` arrays
    instead of heap `String` values.
 -  **CellTypeTag**: Stores cell types as 1-byte enums instead of
    `Option<String>`.
 -  **Sparse-to-dense conversion**: Uses optimized row iteration to avoid
    intermediate allocations.

These data structures benefit both Rust and Node.js performance.

### Sparse and dense encoding

The buffer layout follows the traversal mode. The default sparse layout stores
only occupied cells, so its size tracks the actual data rather than the
bounding rectangle. The dense layout reserves a slot for every cell in the
rectangle and is used only when requested with `mode: 'dense'`.

### Reader paths

Worksheet rows and cells are read by a direct reader built on `quick-xml`'s
low-level event reader, bypassing serde. It handles XML 1.0 worksheets whose
elements follow schema order (the layout Excel and SheetKit write). Other
worksheet elements are parsed as small separate documents through serde. The
shared-strings part uses the same direct-reader approach, falling back to serde
for shapes it does not handle.

Two worksheet variants fall back completely to `quick-xml`'s serde
deserializer: XML 1.1 documents (which normalize line endings differently) and
worksheets that place `conditionalFormatting` before `sheetData`. In that path,
`sheetData` is spooled to a temporary file and parsed as its own document. Both
paths return the same values and parse errors, though the fallback path is
slower and returns an I/O error if the temporary directory is not writable. See
[Architecture](./architecture.md#how-worksheets-are-read) and
[Known Limitations](./guide/known-limitations.md#some-worksheets-use-the-slower-general-reader).

### Writer paths

Saving writes `sheetData` rows and cells directly and serializes other
worksheet elements with `quick-xml`'s serializer, handling XML escaping and
stripping characters invalid in XML 1.0 in one pass. Output is byte-identical
to using the serializer alone, and saving the same workbook in the same build
produces identical XML bytes (compressed bytes depend on the deflate backend
selected by the application's dependency graph). Rows and cells stream into the
ZIP entry as they are written without buffering the full worksheet XML in
memory first, and the per-part save byte limit is checked during writes.
`StreamWriter` uses its own separate streaming format.

### SVG rendering

SVG rendering visits only rows and cells with values or drawn styles (fills,
borders, or text), and stores row heights only for rows that differ from the
default height. Work scales with drawn cells and output size rather than range
area, so rendering `A1:XFD1048576` on a sparse trusted workbook stays fast.
Enabling headers or gridlines emits output for every row and column, scaling
cost with that output. Output SVG bytes remain unchanged.

### Encrypted workbooks

Trusted encrypted saves and opens stream the package in 4 KiB segments instead
of holding multiple full copies in memory. Packages larger than 256 MiB spool
to temporary files, keeping memory flat while using temporary disk space
(roughly twice the package size on save, and once the package size on open).
Untrusted encrypted workbooks stay in memory under their finite limits
(`128 MiB` defaults and `2 GiB` ceilings). See
[Large encrypted workbooks](./guide/trust-levels.md#large-encrypted-workbooks).


Benchmark environment
---------------------

The library comparison and overhead tables on this page were measured on the
following system:

| Component | Version                     |
| --------- | --------------------------- |
| CPU       | Apple M4 Pro                |
| RAM       | 24 GB                       |
| OS        | macOS arm64 (Apple Silicon) |
| Node.js   | v26.12.0                    |
| Rust      | rustc 1.99.1                |

Results are median values from 5 runs with 1 warmup run per scenario. The
latest run took place at a load average of 4 to 6 from background processes, so
absolute times can be slightly slower than on an idle machine. All libraries in
a suite ran in the same session so relative comparisons stay fair.


Benchmark scope and data
------------------------

The figures on this page come from SheetKit's Rust and Node.js benchmark suites
in this repository, except the phase table in
[1.1 compared with 1.0.1](#v1-1-vs-1-0-1), which has no standalone script in
the repository. Results vary with data shape, enabled features, and runtime
environment.

For benchmark methodology and raw results, see
[`benchmarks/COMPARISON.md`][`benchmarks/COMPARISON.md` 2] in the repository.

[`benchmarks/COMPARISON.md` 2]: https://github.com/Nebu1eto/sheetkit/blob/main/benchmarks/COMPARISON.md


Performance tips
----------------

### Choosing a read mode

SheetKit supports three read modes that control how much parsing runs during
`open()`:

| Read Mode        | Open Cost                        | Memory on Open          | Best For                                             |
| ---------------- | -------------------------------- | ----------------------- | ---------------------------------------------------- |
| `lazy` (default) | Low: ZIP index and metadata only | Minimal                 | Most workloads; parses sheets on first access        |
| `eager`          | High: all sheets parsed          | Full workbook in memory | Workloads needing every sheet immediately            |
| `stream`         | Same as `lazy` today             | Same as `lazy` today    | Forward-compatible mode; behaves like `lazy` in core |

Use `readMode` in `Workbook.open` to match how your code reads sheets:

~~~~ typescript
import { Workbook } from "@sheetkit/node";

// Lazy open (default): fastest open, parses sheets on demand
const wb = await Workbook.open("huge.xlsx");
const rows = wb.getRows("Sheet1"); // Sheet1 is parsed here

// Eager open: all sheets parsed during open
const wb2 = await Workbook.open("huge.xlsx", { readMode: "eager" });

// Stream mode: bounded-memory forward-only reading
const wb3 = await Workbook.open("huge.xlsx", { readMode: "stream" });
const reader = await wb3.openSheetReader("Sheet1", { batchSize: 500 });
for await (const batch of reader) {
  for (const row of batch) {
    // Process each row batch
  }
}
~~~~

### Deferred auxiliary parts

By default, auxiliary parts (comments, charts, images, pivot tables) are not
parsed during `open()`. They load on demand when you call a method that reads
them. Pass `auxParts: "eager"` if you need every part parsed upfront:

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = await Workbook.open("report.xlsx", { auxParts: "eager" });
~~~~

### Read-heavy workloads

Use `OpenOptions` to restrict which sheets and rows are parsed. The row limit
helps only while you read: the first change to a sheet loads all of its rows.

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = await Workbook.open("huge.xlsx", {
  readMode: "lazy",
  sheetRows: 1000, // Read only the first 1,000 rows per sheet
  sheets: ["Sheet1"], // Parse only Sheet1
  maxUnzipSize: 100_000_000, // Cap uncompressed archive size
});
~~~~

### Streaming reads with `SheetStreamReader`

For large workbooks where you do not need random cell access, use
`openSheetReader()` for forward-only, bounded-memory iteration. See
[Streaming and Performance](./guide/streaming-and-performance.md) and
[Streaming and Transfer API](./api-reference/streaming-and-transfer.md) for
full details:

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = await Workbook.open("huge.xlsx", { readMode: "stream" });
const reader = await wb.openSheetReader("Sheet1", { batchSize: 1000 });

for await (const batch of reader) {
  for (const row of batch) {
    // Only one batch is held in memory at a time
  }
}
~~~~

### Raw buffer V2 transfer

`getRowsBufferV2()` produces a v2 binary buffer with inline strings, allowing
incremental row-by-row decoding without building a global string table upfront:

~~~~ typescript
const bufV2 = wb.getRowsBufferV2("Sheet1");
~~~~

For sheets with many repeated strings, pass `stringReferences: true`. Each
repeated shared string is stored once, subsequent cells hold a 4-byte
reference, and the decoder decodes the string once. Any buffer containing
references sets version 3 in its header and requires a SheetKit 1.1 or newer
decoder. `getRows`, `getRowsIterator`, `toJSON`, `toCSV`, and `toHTML` use
references internally by default:

~~~~ typescript
const compact = wb.getRowsBufferV2("Sheet1", { stringReferences: true });
~~~~

### Copy-on-write save

When saving a workbook opened in `lazy` mode, unchanged sheets are copied
directly from the original ZIP entry without a parse–serialize round-trip. The
same applies to unchanged styles, shared strings, pivot tables, and slicers.
This cuts save latency when modifying only a few sheets in a large workbook.

### Save durability

`save()` replaces the destination atomically through a temporary file in the
same directory without flushing to storage, keeping small saves fast (about 1.6
ms for a 1k x 10 workbook on the benchmark machine). The temporary file and
rename add about 0.2 to 0.4 ms per save compared with an in-place overwrite.
Pass `durable: true` in Node.js or `SaveOptions { durable: true }` in Rust when
the file must survive a power loss; on the macOS benchmark machine this adds
about 7 ms per save. See [Workbook API](./api-reference/workbook.md) for what
each mode guarantees.

### Write-heavy workloads

Use `StreamWriter` for sequential row writes. `StreamWriter` spools completed
row XML to a temporary file instead of keeping all rows in memory, while
keeping only the active row and sheet metadata (column settings, merged ranges)
in memory:

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = new Workbook();
const sw = wb.newStreamWriter("LargeSheet");

for (let i = 1; i <= 100_000; i++) {
  sw.writeRow(i, [`Item_${i}`, i * 1.5]);
}

wb.applyStreamWriter(sw);
await wb.save("output.xlsx");
~~~~

### Large files

Combine `openSheetReader` with `StreamWriter` to transform a large workbook
without loading the entire input or output sheet into memory:

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = await Workbook.open("input.xlsx", { readMode: "stream" });
const reader = await wb.openSheetReader("Source", { batchSize: 1000 });
const sw = wb.newStreamWriter("ProcessedData");

let rowNum = 1;
for await (const batch of reader) {
  for (const row of batch) {
    sw.writeRow(
      rowNum++,
      row.cells.map((cell) => cell.numberValue ?? cell.boolValue ?? cell.value ?? null),
    );
  }
}

wb.applyStreamWriter(sw);
await wb.save("output.xlsx");
~~~~

> **Note:** Cell values in streamed sheets cannot be read directly after
> `applyStreamWriter`. Save the workbook and reopen it to read the written
> cells.

### Large files from trusted sources

Opened files default to untrusted limits, which can stop large legitimate
workbooks. Open trusted files with `trust: "trusted"` in Node.js or
`OpenOptions::new().trust(Trust::Trusted)` in Rust so size, count, and work
limits do not block them. See [Trust Levels](./guide/trust-levels.md).


Next steps
----------

 -  [Getting Started](./getting-started.md): Learn the basics of reading and
    writing workbooks.
 -  [Streaming and Performance](./guide/streaming-and-performance.md): Choose
    between eager, lazy, and streaming APIs.
 -  [Architecture](./architecture.md): Explore the internal XML, ZIP, and
    buffer design.
 -  [API Reference](./api-reference/): Browse all Rust and TypeScript methods.

For CI benchmark regression thresholds and baseline capture instructions, see
[`benchmarks/KPI.md`] in the repository and the
[Contributing Guide](./contributing.md).

[`benchmarks/KPI.md`]: https://github.com/Nebu1eto/sheetkit/blob/main/benchmarks/KPI.md
